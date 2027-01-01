#!/usr/bin/env python3
"""Calendar tools for an agent over MCP (stdio), backed by Exchange Web Services.

The agent can look people up, list meeting rooms, find time when everybody is free and
save a meeting draft. The draft lands in the owner's calendar; invitations are never sent
from here: the owner sends them from Outlook.

Settings come from the environment, see DOCS.md. `--check` tests the connection.
"""
import datetime as dt
import functools
import json
import os
import re
import sys
from zoneinfo import ZoneInfo

STEP = 30  # minutes behind each digit of Exchange's merged free/busy string
MAX_DAYS = 14
MAX_ATTENDEES = 30
DEFAULT_WORK = ((frozenset(range(5)), 9 * 60, 18 * 60),)  # Mon-Fri 09:00-18:00
DRAFT_CATEGORY = "Орион: черновик"
WEEKDAYS = ("понедельник", "вторник", "среда", "четверг", "пятница", "суббота", "воскресенье")
EMAIL = re.compile(r"^[^@\s<>,;\"']+@[^@\s<>,;\"']+\.[^@\s<>,;\"']+$")
PROTOCOLS = ("2025-11-25", "2025-06-18", "2025-03-26", "2024-11-05")
LOCKED = (
    "Exchange отклонил вход. Новых попыток не будет, чтобы не заблокировать учётную запись: "
    "обновите пароль в файле настроек календаря и перезапустите аддон."
)


class CalendarError(Exception):
    """An error whose text is meant for the agent and the owner."""


# ---------------------------------------------------------------- free time


def slot_time(grid_start, index):
    # Steps are counted in UTC, so the grid stays right on days when clocks change.
    utc = grid_start.astimezone(dt.timezone.utc) + dt.timedelta(minutes=STEP * index)
    return utc.astimezone(grid_start.tzinfo)


def slot_index(grid_start, moment, round_up=False):
    seconds = (moment.astimezone(dt.timezone.utc) - grid_start.astimezone(dt.timezone.utc)).total_seconds()
    return int(-(-seconds // (STEP * 60)) if round_up else seconds // (STEP * 60))


def _free(merged, first, steps):
    return first + steps <= len(merged) and set(merged[first : first + steps]) == {"0"}


def _at_work(work, local):
    minute = local.hour * 60 + local.minute
    return any(local.weekday() in days and start <= minute and minute + STEP <= end for days, start, end in work)


def find_options(grid_start, count, people, rooms, steps, now, skip_dates=(), day_from=0, day_to=24 * 60,
                 need_room=False, limit=3):
    """Find when every person is free and at work for `steps` slots in a row.

    people and rooms are dicts with "merged": Exchange's digit string, "0" is free; None means
    no data and does not block. People also carry "work": (weekdays, start minute, end minute).
    Neighbouring starts form one window and only its first start is offered, so the options
    differ from each other. Returns [{"start": slot, "until": slot, "rooms": [room, ...]}].
    """

    def usable(index):
        local = slot_time(grid_start, index)
        minute = local.hour * 60 + local.minute
        if local < now or local.date() in skip_dates or minute < day_from or minute + STEP > day_to:
            return False
        return all(
            p["merged"] is None or (_free(p["merged"], index, 1) and _at_work(p["work"], local)) for p in people
        )

    usable_slots = [usable(i) for i in range(count)]
    options = []
    previous = None
    for index in range(count - steps + 1):
        if not all(usable_slots[index : index + steps]):
            continue
        free_rooms = [r for r in rooms if r["merged"] is not None and _free(r["merged"], index, steps)]
        if need_room and not free_rooms:
            continue
        if previous == index - 1:
            options[-1]["until"] = index + steps
        elif len(options) == limit:
            break
        else:
            options.append({"start": index, "until": index + steps, "rooms": free_rooms})
        previous = index
    return options


# ---------------------------------------------------------------- Exchange


class Exchange:
    """The few EWS operations the tools need. exchangelib is imported here, on first use."""

    def __init__(self, url, username, password, mailbox, timezone, auth_type=None):
        import exchangelib
        from exchangelib.protocol import BaseProtocol
        from exchangelib.version import EXCHANGE_2016

        BaseProtocol.TIMEOUT = 20  # seconds; the default of 120 outlives a voice request
        self.x = exchangelib
        self.mailbox = mailbox
        self.tz = exchangelib.EWSTimeZone(timezone)
        self.locked = False
        config = exchangelib.Configuration(
            service_endpoint=url,
            credentials=exchangelib.Credentials(username, password),
            auth_type=auth_type or exchangelib.NTLM,
            # A fixed API level saves a probing request and works on 2016, 2019 and SE.
            version=exchangelib.Version(build=EXCHANGE_2016),
            retry_policy=exchangelib.FailFast(),  # no retries: a wrong password must not be repeated
        )
        self.account = exchangelib.Account(
            mailbox, config=config, autodiscover=False, access_type=exchangelib.DELEGATE, default_timezone=self.tz
        )

    def _call(self, operation):
        """Run one operation. After a refused login stop asking until the add-on restarts."""
        if self.locked:
            raise CalendarError(LOCKED)
        try:
            return operation()
        except self.x.errors.UnauthorizedError:
            self.locked = True
            raise CalendarError(LOCKED) from None
        except self.x.errors.EWSError as error:
            raise CalendarError(f"Exchange не выполнил запрос: {type(error).__name__}: {str(error)[:200]}") from None

    def _ews(self, moment):
        return self.x.EWSDateTime.from_datetime(moment.astimezone(dt.timezone.utc)).astimezone(self.tz)

    def people(self, query):
        found = self._call(
            lambda: self.account.protocol.resolve_names(
                [query], return_full_contact_data=True, search_scope="ActiveDirectory"
            )
        )
        result = []
        for entry in found:
            if isinstance(entry, Exception) or entry[0] is None or not entry[0].email_address:
                continue  # "no results" arrives as an error object
            mailbox, contact = entry
            person = {"name": mailbox.name or "", "email": mailbox.email_address}
            if mailbox.mailbox_type and mailbox.mailbox_type != "Mailbox":
                person["type"] = mailbox.mailbox_type
            for key, field in (("title", "job_title"), ("department", "department"), ("office", "office")):
                if getattr(contact, field, None):
                    person[key] = getattr(contact, field)
            result.append(person)
        return result

    # shortcut: rooms are remembered until the add-on restarts, add a lifetime if room lists change often
    @functools.cache
    def room_lists(self):
        return [(r.name or "", r.email_address) for r in self._call(lambda: list(self.account.protocol.get_roomlists()))]

    @functools.cache
    def rooms(self, list_email):
        return [(r.name or "", r.email_address) for r in self._call(lambda: list(self.account.protocol.get_rooms(list_email)))]

    def availability(self, emails, start, end):
        """Free/busy without details: [{"merged": digits or None, "work": hours, "error": text}], in order."""
        views = self._call(
            lambda: list(
                self.account.protocol.get_free_busy_info(
                    accounts=[(email, "Required", False) for email in emails],
                    start=self._ews(start),
                    end=self._ews(end),
                    merged_free_busy_interval=STEP,
                    # Never ask for details: rooms would answer with other people's meeting subjects.
                    requested_view="FreeBusyMerged",
                )
            )
        )
        offset = int(start.utcoffset().total_seconds() // 60)
        result = []
        for view in views:
            if isinstance(view, Exception) or not view.merged:
                error = type(view).__name__ if isinstance(view, Exception) else "нет данных"
                result.append({"merged": None, "work": DEFAULT_WORK, "error": error})
            else:
                result.append({"merged": view.merged, "work": self._work(view, offset), "error": None})
        return result

    def _work(self, view, offset):
        names = self.x.fields.WEEKDAY_NAMES
        zone = view.working_hours_timezone
        # shortcut: only the base offset of the person's zone is used, so hours are an hour off
        # in summer for zones with daylight saving; read the zone's transitions if that matters
        shift = offset + zone.bias if zone is not None and zone.bias is not None else 0
        work = []
        for period in view.working_hours or ():
            days = frozenset(names.index(d) if isinstance(d, str) else d - 1 for d in period.weekdays or ())
            start = period.start.hour * 60 + period.start.minute + shift
            end = period.end.hour * 60 + period.end.minute + shift
            if end <= start:
                end += 24 * 60  # Exchange writes the end of a day as minute 1440, which reads back as 00:00
            work.append((days, start, end))
        return tuple(work) or DEFAULT_WORK

    def create_draft(self, subject, start, end, attendees, room, body):
        """Save a meeting without sending anything. False if the same draft is already there."""
        x = self.x
        first, last = self._ews(start), self._ews(end)

        def operation():
            calendar = self.account.calendar
            for item in calendar.view(start=first, end=last).only("subject", "start"):
                if item.subject == subject and item.start == first:
                    return False
            x.CalendarItem(
                account=self.account,
                folder=calendar,
                subject=subject,
                start=first,
                end=last,
                body=body or None,
                categories=[DRAFT_CATEGORY],
                reminder_is_set=True,  # as Outlook does for a new meeting; the library default is no reminder
                reminder_minutes_before_start=15,
                location=room[0] if room else None,
                required_attendees=[_attendee(x, email) for email in attendees],
                resources=[_attendee(x, room[1])] if room else None,
            ).save(send_meeting_invitations=x.items.SEND_TO_NONE)
            return True

        return self._call(operation)

    def calendar_reachable(self):
        return self._call(lambda: self.account.calendar.total_count) is not None


def _attendee(x, email):
    return x.Attendee(mailbox=x.Mailbox(email_address=email), response_type="Unknown")


# ---------------------------------------------------------------- tools


def _text(value, name, limit, required=True):
    if value is None and not required:
        return ""
    if not isinstance(value, str):
        raise CalendarError(f"{name}: нужна строка")
    value = value.strip()
    if required and not value:
        raise CalendarError(f"{name}: пусто")
    if len(value) > limit:
        raise CalendarError(f"{name}: длиннее {limit} символов")
    return value


def _number(value, name, low, high, default=None):
    if value is None and default is not None:
        return default
    if isinstance(value, bool) or not isinstance(value, int) or not low <= value <= high:
        raise CalendarError(f"{name}: нужно целое число от {low} до {high}")
    return value


def _emails(value, name):
    if value is None:
        return []
    if not isinstance(value, list) or len(value) > MAX_ATTENDEES:
        raise CalendarError(f"{name}: нужен список адресов, не больше {MAX_ATTENDEES}")
    result = []
    for item in value:
        email = _text(item, name, 254).lower()
        if not EMAIL.match(email):
            raise CalendarError(f"{name}: «{email}» не адрес почты. Адрес находит find_people.")
        if email not in result:
            result.append(email)
    return result


def _date(value, name):
    try:
        return dt.date.fromisoformat(_text(value, name, 10))
    except ValueError:
        raise CalendarError(f"{name}: нужна дата вида 2027-01-31") from None


def _clock(value, name, default):
    if not value:
        return default
    match = re.fullmatch(r"(\d{1,2}):(\d{2})", _text(value, name, 5))
    if not match or int(match[1]) * 60 + int(match[2]) > 24 * 60 or int(match[2]) > 59:
        raise CalendarError(f"{name}: нужно время вида 14:30")
    return int(match[1]) * 60 + int(match[2])


def _stamp(moment):
    return moment.strftime("%Y-%m-%dT%H:%M")


class Tools:
    def __init__(self, backend_factory, timezone="Europe/Moscow", default_site="", skip_dates=()):
        self._factory = backend_factory
        self.tz = ZoneInfo(timezone)
        self.default_site = default_site
        self.skip_dates = frozenset(skip_dates)
        self.now = lambda: dt.datetime.now(self.tz)

    @functools.cached_property
    def backend(self):
        return self._factory()

    def _midnight(self, day):
        return dt.datetime.combine(day, dt.time(0), self.tz)

    def _site_rooms(self, site):
        lists = self.backend.room_lists()
        for name, email in lists:
            if site.casefold() in name.casefold():
                return self.backend.rooms(email)
        known = ", ".join(name for name, _ in lists) or "списков нет"
        raise CalendarError(f"Площадка «{site}» не найдена. Списки переговорных: {known}")

    def find_people(self, query=None):
        query = _text(query, "query", 100)
        if len(query) < 2:
            raise CalendarError("query: нужно хотя бы два символа")
        people = self.backend.people(query)
        return {"people": people[:10], "more": len(people) > 10}

    def list_rooms(self, site=None):
        site = _text(site, "site", 100, required=False)
        if not site:
            return {"sites": [name for name, _ in self.backend.room_lists()], "default_site": self.default_site}
        return {"rooms": [{"name": name, "email": email} for name, email in self._site_rooms(site)]}

    def find_meeting_slots(self, attendees=None, duration_minutes=None, date_from=None, date_to=None,
                           time_from=None, time_to=None, site=None, max_results=None):
        now = self.now()
        duration = _number(duration_minutes, "duration_minutes", 15, 480, default=60)
        limit = _number(max_results, "max_results", 1, 5, default=3)
        first = _date(date_from, "date_from") if date_from else now.date()
        last = _date(date_to, "date_to") if date_to else first + dt.timedelta(days=6)
        if last < first or last < now.date():
            raise CalendarError(f"Даты в прошлом или перепутаны. Сегодня {now.date().isoformat()}.")
        if (last - first).days >= MAX_DAYS:
            raise CalendarError(f"Слишком большой промежуток: не больше {MAX_DAYS} дней за один поиск")
        day_from, day_to = _clock(time_from, "time_from", 0), _clock(time_to, "time_to", 24 * 60)
        site = _text(site, "site", 100, required=False) or self.default_site
        owner = self.backend.mailbox.lower()
        emails = [owner] + [e for e in _emails(attendees, "attendees") if e != owner]
        rooms = self._site_rooms(site) if site else []

        grid_start, grid_end = self._midnight(first), self._midnight(last + dt.timedelta(days=1))
        data = self.backend.availability(emails + [email for _, email in rooms], grid_start, grid_end)
        people = data[: len(emails)]
        if people[0]["merged"] is None:
            raise CalendarError(f"Exchange не отдал занятость владельца календаря: {people[0]['error']}")
        room_data = [dict(item, name=name, email=email) for item, (name, email) in zip(data[len(emails) :], rooms)]
        steps = -(-duration // STEP)
        options = find_options(grid_start, slot_index(grid_start, grid_end), people, room_data, steps, now,
                               self.skip_dates, day_from, day_to, need_room=bool(site), limit=limit)
        result = {
            "today": f"{now.date().isoformat()}, {WEEKDAYS[now.weekday()]}",
            "timezone": self.tz.key,
            "duration_minutes": duration,
            "options": [],
        }
        for option in options:
            start = slot_time(grid_start, option["start"])
            entry = {
                "start": _stamp(start),
                "end": _stamp(start + dt.timedelta(minutes=duration)),
                "weekday": WEEKDAYS[start.weekday()],
                "everyone_free_until": slot_time(grid_start, option["until"]).strftime("%H:%M"),
            }
            if site:
                entry["free_rooms"] = [{"name": r["name"], "email": r["email"]} for r in option["rooms"][:5]]
            result["options"].append(entry)
        unknown = [email for email, item in zip(emails, people) if item["merged"] is None]
        if unknown:
            result["no_schedule_data"] = unknown
        if not options:
            result["note"] = "Общего свободного времени в рабочие часы нет. Попробуйте другие даты или меньшую длительность."
        return result

    def create_meeting_draft(self, subject=None, start=None, duration_minutes=None, attendees=None, room=None,
                             body=None):
        now = self.now()
        subject = _text(subject, "subject", 200)
        duration = _number(duration_minutes, "duration_minutes", 15, 480, default=60)
        body = _text(body, "body", 4000, required=False)
        try:
            begin = dt.datetime.fromisoformat(_text(start, "start", 32))
        except ValueError:
            raise CalendarError("start: нужно время вида 2027-01-31T14:30") from None
        begin = begin.astimezone(self.tz) if begin.tzinfo else begin.replace(tzinfo=self.tz)
        if begin <= now:
            raise CalendarError(f"start: время уже прошло. Сейчас {_stamp(now)}.")
        end = begin + dt.timedelta(minutes=duration)
        owner = self.backend.mailbox.lower()
        guests = [e for e in _emails(attendees, "attendees") if e != owner]
        room_email = (_emails([room], "room") if room else [""])[0]

        # Time has passed since the search, so the answer is checked again right before saving.
        grid_start = self._midnight(begin.date())
        grid_end = self._midnight(end.date() + dt.timedelta(days=1))
        checked = [owner] + guests + ([room_email] if room_email else [])
        data = self.backend.availability(checked, grid_start, grid_end)
        first = slot_index(grid_start, begin)
        steps = slot_index(grid_start, end, round_up=True) - first
        busy = [email for email, item in zip(checked, data) if item["merged"] is not None
                and not _free(item["merged"], first, steps)]
        if room_email and room_email in busy:
            raise CalendarError("Переговорная на это время уже занята. Черновик не создан, подберите другую.")
        if room_email and data[-1]["merged"] is None:
            raise CalendarError(f"Exchange не отдал занятость переговорной ({data[-1]['error']}). Черновик не создан.")

        room_pair = None
        if room_email:
            names = [p["name"] for p in self.backend.people(room_email) if p["email"].lower() == room_email]
            room_pair = (names[0] if names and names[0] else room_email, room_email)
        created = self.backend.create_draft(subject, begin, end, guests, room_pair, body)
        result = {
            "created": created,
            "subject": subject,
            "start": _stamp(begin),
            "end": _stamp(end),
            "attendees": guests,
            "invitations_sent": False,
            "next_step": "Владелец открывает встречу в Outlook и сам отправляет приглашения. "
                         "Переговорная будет занята только после отправки.",
        }
        if room_pair:
            result["room"] = room_pair[0]
        if not created:
            result["note"] = "Такой черновик уже есть в календаре, второй не создан."
        if busy:
            result["busy_at_this_time"] = busy
        return result


TOOLS = [
    {
        "name": "find_people",
        "description": "Найти сотрудника или переговорную в адресной книге компании по имени, фамилии или "
                       "адресу. Возвращает имя, адрес почты, должность и подразделение. Адреса участников "
                       "для остальных инструментов берите отсюда, не придумывайте их.",
        "inputSchema": {
            "type": "object",
            "properties": {"query": {"type": "string", "description": "Фамилия, имя или часть адреса"}},
            "required": ["query"],
        },
    },
    {
        "name": "list_rooms",
        "description": "Без параметров: список площадок, на которых есть переговорные. "
                       "С площадкой: переговорные на ней с адресами.",
        "inputSchema": {
            "type": "object",
            "properties": {"site": {"type": "string", "description": "Название площадки или его часть"}},
        },
    },
    {
        "name": "find_meeting_slots",
        "description": "Найти время, когда владелец календаря и все участники свободны в рабочие часы, и "
                       "свободные переговорные на это время. Возвращает до трёх вариантов; соседние получасовые "
                       "начала объединены, everyone_free_until показывает, до какого времени все свободны. "
                       "Владелец календаря учитывается всегда. Темы чужих встреч недоступны. "
                       "Праздники сервер не знает. Ответ содержит сегодняшнюю дату.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "attendees": {"type": "array", "items": {"type": "string"},
                              "description": "Адреса почты участников, кроме владельца календаря"},
                "duration_minutes": {"type": "integer", "description": "Длительность встречи, по умолчанию 60"},
                "date_from": {"type": "string", "description": "Первый день поиска, ГГГГ-ММ-ДД. По умолчанию сегодня"},
                "date_to": {"type": "string",
                            "description": "Последний день поиска, ГГГГ-ММ-ДД. По умолчанию через шесть дней"},
                "time_from": {"type": "string", "description": "Не раньше этого времени дня, ЧЧ:ММ"},
                "time_to": {"type": "string", "description": "Закончить не позже этого времени дня, ЧЧ:ММ"},
                "site": {"type": "string",
                         "description": "Площадка для переговорной. Если задана, варианты без свободной "
                                        "переговорной не предлагаются"},
                "max_results": {"type": "integer", "description": "Сколько вариантов вернуть, от 1 до 5"},
            },
        },
    },
    {
        "name": "create_meeting_draft",
        "description": "Сохранить встречу в календаре владельца как черновик. Приглашения НЕ рассылаются и "
                       "переговорная не бронируется: владелец сам открывает встречу в Outlook и отправляет её. "
                       "Вызывайте только после того, как владелец подтвердил время, участников и переговорную. "
                       "Перед сохранением занятость проверяется заново.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "subject": {"type": "string", "description": "Тема встречи"},
                "start": {"type": "string", "description": "Начало по времени владельца, ГГГГ-ММ-ДДTЧЧ:ММ"},
                "duration_minutes": {"type": "integer", "description": "Длительность, по умолчанию 60"},
                "attendees": {"type": "array", "items": {"type": "string"}, "description": "Адреса участников"},
                "room": {"type": "string", "description": "Адрес почты переговорной"},
                "body": {"type": "string", "description": "Текст приглашения, необязательно"},
            },
            "required": ["subject", "start"],
        },
    },
]


# ---------------------------------------------------------------- MCP over stdio


def handle(tools, message):
    """Answer one JSON-RPC message; None for notifications."""
    if not isinstance(message, dict) or "id" not in message:
        return None
    method, params = message.get("method"), message.get("params")
    params = params if isinstance(params, dict) else {}
    if method == "initialize":
        wanted = params.get("protocolVersion")
        result = {
            "protocolVersion": wanted if wanted in PROTOCOLS else PROTOCOLS[0],
            "capabilities": {"tools": {}},
            "serverInfo": {"name": "calendar", "version": "1.0.0"},
        }
    elif method == "ping":
        result = {}
    elif method == "tools/list":
        result = {"tools": TOOLS}
    elif method == "tools/call":
        result = call_tool(tools, params.get("name"), params.get("arguments"))
    else:
        return {"jsonrpc": "2.0", "id": message["id"], "error": {"code": -32601, "message": "Method not found"}}
    return {"jsonrpc": "2.0", "id": message["id"], "result": result}


def call_tool(tools, name, arguments):
    try:
        if name not in {tool["name"] for tool in TOOLS}:
            raise CalendarError(f"Нет инструмента «{name}»")
        arguments = arguments if isinstance(arguments, dict) else {}
        schema = next(tool["inputSchema"]["properties"] for tool in TOOLS if tool["name"] == name)
        unknown = sorted(set(arguments) - set(schema))
        if unknown:
            raise CalendarError("Лишние параметры: " + ", ".join(unknown))
        text, failed = json.dumps(getattr(tools, name)(**arguments), ensure_ascii=False), False
    except CalendarError as error:
        text, failed = str(error), True
    except Exception as error:  # the server must outlive any single call
        print(f"calendar: {name} failed: {error!r}", file=sys.stderr)
        text, failed = f"Внутренняя ошибка сервера календаря: {type(error).__name__}", True
    return {"content": [{"type": "text", "text": text}], "isError": failed}


def serve(tools, stdin, stdout):
    for line in stdin:
        if not line.strip():
            continue
        try:
            reply = handle(tools, json.loads(line))
        except ValueError:
            reply = {"jsonrpc": "2.0", "id": None, "error": {"code": -32700, "message": "Parse error"}}
        if reply is not None:
            stdout.write(json.dumps(reply, ensure_ascii=False) + "\n")
            stdout.flush()


# ---------------------------------------------------------------- start


def tools_from_env(env):
    timezone = env.get("CALENDAR_TIMEZONE") or "Europe/Moscow"

    def backend():
        missing = [key for key in ("EWS_URL", "EWS_USERNAME", "EWS_PASSWORD") if not env.get(key)]
        if missing:
            raise CalendarError("Календарь не настроен, не заданы: " + ", ".join(missing))
        if not env["EWS_URL"].lower().startswith("https://"):
            raise CalendarError("EWS_URL должен начинаться с https://")
        return Exchange(env["EWS_URL"], env["EWS_USERNAME"], env["EWS_PASSWORD"],
                        env.get("EWS_MAILBOX") or env["EWS_USERNAME"], timezone)

    skip = [dt.date.fromisoformat(day.strip()) for day in (env.get("CALENDAR_SKIP_DATES") or "").split(",") if day.strip()]
    return Tools(backend, timezone, (env.get("CALENDAR_DEFAULT_SITE") or "").strip(), skip)


def check(tools):
    """Read-only connection test for a person: prints what works. Creates nothing."""
    steps = (
        ("вход и адресная книга", lambda: f"найдено записей: {len(tools.backend.people(tools.backend.mailbox))}"),
        ("списки переговорных", lambda: ", ".join(tools.list_rooms()["sites"]) or "списков нет"),
        ("занятость на неделю", lambda: f"вариантов: {len(tools.find_meeting_slots()['options'])}"),
        ("свой календарь (нужен для черновиков)", lambda: f"доступен: {tools.backend.calendar_reachable()}"),
    )
    failed = False
    for title, step in steps:
        try:
            print(f"OK    {title}: {step()}")
        except Exception as error:
            failed = True
            print(f"FAIL  {title}: {error if isinstance(error, CalendarError) else repr(error)}")
    return 1 if failed else 0


def main():
    sys.stdin.reconfigure(encoding="utf-8")
    sys.stdout.reconfigure(encoding="utf-8")
    tools = tools_from_env(os.environ)
    if sys.argv[1:] == ["--check"]:
        sys.exit(check(tools))
    serve(tools, sys.stdin, sys.stdout)


if __name__ == "__main__":
    main()
