"""Slot search, tool checks and the MCP layer. Needs only the standard library."""
import datetime as dt
import io
import json
import os
import subprocess
import sys
import unittest
from zoneinfo import ZoneInfo

HERE = os.path.dirname(os.path.abspath(__file__))
SERVER = os.path.join(HERE, "..", "picoclaw", "calendar_mcp.py")
sys.path.insert(0, os.path.dirname(SERVER))
import calendar_mcp as cm  # noqa: E402

MSK = ZoneInfo("Europe/Moscow")
MONDAY = dt.datetime(2027, 1, 11, tzinfo=MSK)
WORK_8_17 = ((frozenset(range(5)), 8 * 60, 17 * 60),)
WORK_9_18 = ((frozenset(range(5)), 9 * 60, 18 * 60),)


def day(*busy, slots=48):
    """Merged free/busy digits for one day; busy is ("10:00", "11:00") pairs."""
    digits = ["0"] * slots
    for start, end in busy:
        first, last = (int(t[:2]) * 2 + int(t[3:]) // 30 for t in (start, end))
        digits[first:last] = "2" * (last - first)
    return "".join(digits)


def person(*busy, work=WORK_9_18):
    return {"merged": day(*busy), "work": work, "error": None}


def clock(index):
    return cm.slot_time(MONDAY, index).strftime("%H:%M")


class FindOptions(unittest.TestCase):
    def options(self, people, rooms=(), steps=2, **kwargs):
        kwargs.setdefault("now", MONDAY - dt.timedelta(days=1))
        return cm.find_options(MONDAY, 48, people, list(rooms), steps, **kwargs)

    def test_everyone_free_and_at_work(self):
        owner = person(("10:00", "11:00"), work=WORK_8_17)
        colleague = person(("09:00", "10:00"))
        found = self.options([owner, colleague])
        self.assertEqual([(clock(o["start"]), clock(o["until"])) for o in found], [("11:00", "17:00")])

    def test_busy_hour_splits_the_day_into_windows(self):
        found = self.options([person(("12:00", "13:00"))])
        self.assertEqual([(clock(o["start"]), clock(o["until"])) for o in found], [("09:00", "12:00"), ("13:00", "18:00")])

    def test_limit_counts_windows(self):
        owner = person(("10:00", "10:30"), ("12:00", "12:30"), ("14:00", "14:30"))
        self.assertEqual([clock(o["start"]) for o in self.options([owner], limit=2)], ["09:00", "10:30"])

    def test_tentative_and_out_of_office_are_not_free(self):
        owner = person()
        owner["merged"] = owner["merged"][:18] + "1133" + owner["merged"][22:]  # 09:00 tentative, 10:00 away
        self.assertEqual(clock(self.options([owner])[0]["start"]), "11:00")

    def test_rooms_at_the_first_start(self):
        a = {"merged": day(("09:00", "10:00")), "name": "A"}
        b = {"merged": day(), "name": "B"}
        found = self.options([person()], [a, b])
        self.assertEqual([r["name"] for r in found[0]["rooms"]], ["B"])

    def test_needed_room_moves_the_start(self):
        a = {"merged": day(("09:00", "10:00")), "name": "A"}
        found = self.options([person()], [a], need_room=True)
        self.assertEqual(clock(found[0]["start"]), "10:00")
        self.assertEqual(self.options([person()], [{"merged": day(("00:00", "24:00")), "name": "A"}], need_room=True), [])

    def test_room_without_data_is_not_offered(self):
        self.assertEqual(self.options([person()], [{"merged": None, "name": "A"}], need_room=True), [])

    def test_person_without_data_does_not_block(self):
        unknown = {"merged": None, "work": cm.DEFAULT_WORK, "error": "ErrorMailRecipientNotFound"}
        self.assertEqual(clock(self.options([person(), unknown])[0]["start"]), "09:00")

    def test_past_skipped_days_and_time_of_day(self):
        noon = MONDAY.replace(hour=12, minute=10)
        self.assertEqual(clock(self.options([person()], now=noon)[0]["start"]), "12:30")
        self.assertEqual(self.options([person()], skip_dates={MONDAY.date()}), [])
        found = self.options([person()], day_from=14 * 60, day_to=16 * 60)
        self.assertEqual([(clock(o["start"]), clock(o["until"])) for o in found], [("14:00", "16:00")])

    def test_weekend_is_not_working_time(self):
        saturday = MONDAY - dt.timedelta(days=2)
        self.assertEqual(cm.find_options(saturday, 48, [person()], [], 2, saturday - dt.timedelta(days=1)), [])

    def test_short_answer_from_exchange_counts_as_busy(self):
        owner = person()
        owner["merged"] = owner["merged"][:20]  # data ends at 10:00
        found = self.options([owner])
        self.assertEqual([(clock(o["start"]), clock(o["until"])) for o in found], [("09:00", "10:00")])

    def test_grid_follows_the_clock_change(self):
        berlin = ZoneInfo("Europe/Berlin")
        start = dt.datetime(2027, 3, 28, tzinfo=berlin)  # clocks jump from 02:00 to 03:00
        self.assertEqual(cm.slot_time(start, 6).strftime("%H:%M"), "04:00")
        self.assertEqual(cm.slot_index(start, dt.datetime(2027, 3, 29, tzinfo=berlin)), 46)

    def test_slot_index_rounds(self):
        self.assertEqual(cm.slot_index(MONDAY, MONDAY.replace(hour=10, minute=45)), 21)
        self.assertEqual(cm.slot_index(MONDAY, MONDAY.replace(hour=10, minute=45), round_up=True), 22)
        self.assertEqual(cm.slot_index(MONDAY, MONDAY.replace(hour=11), round_up=True), 22)


class FakeBackend:
    mailbox = "Owner@example.com"

    def __init__(self):
        self.schedule = {}
        self.asked = []
        self.drafts = []
        self.draft_exists = False

    def people(self, query):
        book = [{"name": "Пётр Иванов", "email": "ivanov@example.com", "title": "Инженер"},
                {"name": "Комната Север", "email": "room-n@example.com"}]
        return [p for p in book if query.lower() in (p["name"] + p["email"]).lower()]

    def room_lists(self):
        return [("Все места", "all@example.com"), ("Переговорные Север", "north@example.com")]

    def rooms(self, list_email):
        return {"north@example.com": [("Комната Север", "room-n@example.com"), ("Комната Юг", "room-s@example.com")]}[list_email]

    def availability(self, emails, start, end):
        self.asked.append((emails, start, end))
        days = cm.slot_index(start, end) // 48
        free = {"merged": day() * days, "work": WORK_9_18, "error": None}
        return [self.schedule.get(email, free) for email in emails]

    def create_draft(self, subject, start, end, attendees, room, body):
        if self.draft_exists:
            return False
        self.drafts.append((subject, start, end, attendees, room, body))
        return True


class ToolsTest(unittest.TestCase):
    def setUp(self):
        self.backend = FakeBackend()
        self.tools = cm.Tools(lambda: self.backend, "Europe/Moscow", skip_dates=[dt.date(2027, 1, 12)])
        self.tools.now = lambda: dt.datetime(2027, 1, 9, 15, 0, tzinfo=MSK)  # Saturday

    def test_find_slots_defaults(self):
        found = self.tools.find_meeting_slots(attendees=["Ivanov@Example.com", "owner@example.com"])
        emails, start, end = self.backend.asked[0]
        self.assertEqual(emails, ["owner@example.com", "ivanov@example.com"])
        self.assertEqual((start, end), (dt.datetime(2027, 1, 9, tzinfo=MSK), dt.datetime(2027, 1, 16, tzinfo=MSK)))
        self.assertEqual(found["today"], "2027-01-09, суббота")
        first = found["options"][0]
        self.assertEqual((first["start"], first["end"], first["weekday"], first["everyone_free_until"]),
                         ("2027-01-11T09:00", "2027-01-11T10:00", "понедельник", "18:00"))
        self.assertEqual(found["options"][1]["start"], "2027-01-13T09:00")  # the 12th is a skipped date
        self.assertNotIn("free_rooms", first)
        self.assertNotIn("no_schedule_data", found)

    def test_find_slots_with_site_and_unknown_person(self):
        self.backend.schedule["room-n@example.com"] = {"merged": day(("00:00", "24:00")) * 7, "work": (), "error": None}
        self.backend.schedule["ivanov@example.com"] = {"merged": None, "work": cm.DEFAULT_WORK, "error": "ErrorMailRecipientNotFound"}
        found = self.tools.find_meeting_slots(attendees=["ivanov@example.com"], site="север", duration_minutes=45,
                                              date_from="2027-01-11", date_to="2027-01-11", time_from="14:00")
        self.assertEqual(self.backend.asked[0][0][-2:], ["room-n@example.com", "room-s@example.com"])
        self.assertEqual(found["options"], [{"start": "2027-01-11T14:00", "end": "2027-01-11T14:45", "weekday": "понедельник",
                                             "everyone_free_until": "18:00",
                                             "free_rooms": [{"name": "Комната Юг", "email": "room-s@example.com"}]}])
        self.assertEqual(found["no_schedule_data"], ["ivanov@example.com"])

    def test_find_slots_refuses_bad_input(self):
        for kwargs in ({"attendees": ["Иванов"]}, {"attendees": "ivanov@example.com"},
                       {"date_from": "2027-01-11", "date_to": "2027-01-25"}, {"date_to": "2027-01-01"},
                       {"date_from": "завтра"}, {"duration_minutes": 5}, {"duration_minutes": "60"},
                       {"time_from": "25:00"}, {"site": "Марс"}, {"max_results": True}):
            with self.assertRaises(cm.CalendarError, msg=kwargs):
                self.tools.find_meeting_slots(**kwargs)

    def test_find_slots_needs_the_owner_schedule(self):
        self.backend.schedule["owner@example.com"] = {"merged": None, "work": cm.DEFAULT_WORK, "error": "ErrorNoFreeBusyAccess"}
        with self.assertRaisesRegex(cm.CalendarError, "ErrorNoFreeBusyAccess"):
            self.tools.find_meeting_slots()

    def test_default_site(self):
        self.tools.default_site = "Север"
        self.assertIn("free_rooms", self.tools.find_meeting_slots()["options"][0])
        self.assertEqual(self.tools.list_rooms()["default_site"], "Север")

    def test_people_and_rooms(self):
        self.assertEqual(self.tools.find_people("иванов")["people"][0]["email"], "ivanov@example.com")
        self.assertEqual(self.tools.list_rooms()["sites"], ["Все места", "Переговорные Север"])
        self.assertEqual(len(self.tools.list_rooms("север")["rooms"]), 2)
        with self.assertRaises(cm.CalendarError):
            self.tools.find_people("и")

    def test_draft_is_saved_and_never_sent(self):
        made = self.tools.create_meeting_draft(subject=" План ", start="2027-01-11T10:00", duration_minutes=90,
                                               attendees=["ivanov@example.com", "OWNER@example.com"],
                                               room="room-n@example.com", body="Обсудим план")
        self.assertEqual(self.backend.drafts, [("План", dt.datetime(2027, 1, 11, 10, tzinfo=MSK),
                                                dt.datetime(2027, 1, 11, 11, 30, tzinfo=MSK), ["ivanov@example.com"],
                                                ("Комната Север", "room-n@example.com"), "Обсудим план")])
        self.assertEqual((made["created"], made["invitations_sent"], made["room"]), (True, False, "Комната Север"))
        self.assertNotIn("busy_at_this_time", made)
        self.assertEqual(self.backend.asked[0][0], ["owner@example.com", "ivanov@example.com", "room-n@example.com"])

    def test_draft_refused_when_the_room_is_taken(self):
        self.backend.schedule["room-n@example.com"] = {"merged": day(("10:30", "11:00")), "work": (), "error": None}
        with self.assertRaisesRegex(cm.CalendarError, "занята"):
            self.tools.create_meeting_draft(subject="План", start="2027-01-11T10:00", room="room-n@example.com")
        self.backend.schedule["room-n@example.com"] = {"merged": None, "work": (), "error": "ErrorMailRecipientNotFound"}
        with self.assertRaisesRegex(cm.CalendarError, "не отдал"):
            self.tools.create_meeting_draft(subject="План", start="2027-01-11T10:00", room="room-n@example.com")
        self.assertEqual(self.backend.drafts, [])

    def test_draft_warns_about_busy_people(self):
        self.backend.schedule["ivanov@example.com"] = person(("10:30", "11:00"))
        made = self.tools.create_meeting_draft(subject="План", start="2027-01-11T10:15", duration_minutes=30,
                                               attendees=["ivanov@example.com"])
        self.assertEqual((made["created"], made["busy_at_this_time"]), (True, ["ivanov@example.com"]))
        free = self.tools.create_meeting_draft(subject="План 2", start="2027-01-11T10:00", duration_minutes=30,
                                               attendees=["ivanov@example.com"])
        self.assertNotIn("busy_at_this_time", free)

    def test_draft_is_not_duplicated(self):
        self.backend.draft_exists = True
        made = self.tools.create_meeting_draft(subject="План", start="2027-01-11T10:00")
        self.assertEqual((made["created"], "note" in made), (False, True))

    def test_draft_refuses_bad_input(self):
        for kwargs in ({"subject": "", "start": "2027-01-11T10:00"}, {"subject": "План", "start": "2027-01-08T10:00"},
                       {"subject": "План", "start": "в понедельник"}, {"subject": "План"},
                       {"subject": "План", "start": "2027-01-11T10:00", "room": "Комната Север"},
                       {"subject": "План", "start": "2027-01-11T10:00", "attendees": ["a@b.c"] * 31}):
            with self.assertRaises(cm.CalendarError, msg=kwargs):
                self.tools.create_meeting_draft(**kwargs)
        self.assertEqual(self.backend.drafts, [])

    def test_start_with_an_offset_is_converted(self):
        self.tools.create_meeting_draft(subject="План", start="2027-01-11T08:00+01:00")
        self.assertEqual(self.backend.drafts[0][1], dt.datetime(2027, 1, 11, 10, tzinfo=MSK))


class ProtocolTest(unittest.TestCase):
    def setUp(self):
        self.backend = FakeBackend()
        self.tools = cm.Tools(lambda: self.backend)

    def ask(self, method, params=None, **extra):
        return cm.handle(self.tools, {"jsonrpc": "2.0", "id": 7, "method": method, "params": params, **extra})

    def test_initialize_and_list(self):
        self.assertEqual(self.ask("initialize", {"protocolVersion": "2025-03-26"})["result"]["protocolVersion"], "2025-03-26")
        self.assertEqual(self.ask("initialize", {"protocolVersion": "1999-01-01"})["result"]["protocolVersion"], cm.PROTOCOLS[0])
        listed = self.ask("tools/list")["result"]["tools"]
        self.assertEqual([t["name"] for t in listed],
                         ["find_people", "list_rooms", "find_meeting_slots", "create_meeting_draft"])
        for tool in listed:
            self.assertEqual(tool["inputSchema"]["type"], "object")
            self.assertTrue(callable(getattr(self.tools, tool["name"])))
        self.assertEqual(self.ask("ping")["result"], {})

    def test_notifications_and_unknown_methods(self):
        self.assertIsNone(cm.handle(self.tools, {"jsonrpc": "2.0", "method": "notifications/initialized"}))
        self.assertEqual(self.ask("resources/list")["error"]["code"], -32601)

    def test_tool_call_results(self):
        good = self.ask("tools/call", {"name": "list_rooms", "arguments": {}})["result"]
        self.assertFalse(good["isError"])
        self.assertEqual(json.loads(good["content"][0]["text"])["sites"][0], "Все места")
        for params in ({"name": "delete_everything"}, {"name": "list_rooms", "arguments": {"floor": 3}},
                       {"name": "find_people", "arguments": {"query": 5}}, {"name": "now"}, {"name": "backend"}):
            self.assertTrue(self.ask("tools/call", params)["result"]["isError"], params)

    def test_a_crash_in_a_tool_is_reported_not_raised(self):
        self.backend.people = lambda query: 1 / 0
        result = self.ask("tools/call", {"name": "find_people", "arguments": {"query": "иванов"}})["result"]
        self.assertTrue(result["isError"])
        self.assertIn("ZeroDivisionError", result["content"][0]["text"])

    def test_serve_reads_lines(self):
        out = io.StringIO()
        cm.serve(self.tools, io.StringIO('\n{broken\n{"jsonrpc":"2.0","id":1,"method":"ping"}\n[1]\n'), out)
        replies = [json.loads(line) for line in out.getvalue().splitlines()]
        self.assertEqual([r.get("error", {}).get("code") for r in replies], [-32700, None])

    def test_real_process_without_settings(self):
        requests = [{"jsonrpc": "2.0", "id": 1, "method": "initialize", "params": {"protocolVersion": "2025-06-18"}},
                    {"jsonrpc": "2.0", "method": "notifications/initialized"},
                    {"jsonrpc": "2.0", "id": 2, "method": "tools/call", "params": {"name": "list_rooms", "arguments": {}}}]
        done = subprocess.run([sys.executable, SERVER], input="".join(json.dumps(r) + "\n" for r in requests),
                              capture_output=True, text=True, encoding="utf-8", timeout=30, env={"PATH": os.environ["PATH"]})
        replies = [json.loads(line) for line in done.stdout.splitlines()]
        self.assertEqual([r["id"] for r in replies], [1, 2])
        self.assertTrue(replies[1]["result"]["isError"])
        self.assertIn("EWS_URL", replies[1]["result"]["content"][0]["text"])


if __name__ == "__main__":
    unittest.main()
