"""The Exchange side, with the real exchangelib talking to a stand-in EWS server.

The stand-in answers with hand-written responses, so these tests show what the server
sends to Exchange and how it reads the answers, not how a real Exchange behaves.
"""
import base64
import contextlib
import datetime as dt
import http.server
import io
import os
import sys
import tempfile
import threading
import unittest
import unittest.mock
import xml.etree.ElementTree as ET
from zoneinfo import ZoneInfo

sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "picoclaw"))
import calendar_mcp as cm  # noqa: E402

try:
    import spnego
    from exchangelib.transport import NOAUTH
except ImportError:  # pragma: no cover
    NOAUTH = None

M = "http://schemas.microsoft.com/exchange/services/2006/messages"
T = "http://schemas.microsoft.com/exchange/services/2006/types"
NS = f'xmlns:m="{M}" xmlns:t="{T}"'
MSK = ZoneInfo("Europe/Moscow")
OK = '<m:ResponseCode>NoError</m:ResponseCode>'


def mailbox(name, email, kind="Mailbox"):
    return (f"<t:Name>{name}</t:Name><t:EmailAddress>{email}</t:EmailAddress>"
            f"<t:RoutingType>SMTP</t:RoutingType><t:MailboxType>{kind}</t:MailboxType>")


def free_busy(merged, start=540, end=1080, bias=-180):
    return f"""<m:FreeBusyResponse>
  <m:ResponseMessage ResponseClass="Success">{OK}</m:ResponseMessage>
  <m:FreeBusyView>
    <t:FreeBusyViewType>FreeBusyMerged</t:FreeBusyViewType>
    <t:MergedFreeBusy>{merged}</t:MergedFreeBusy>
    <t:WorkingHours>
      <t:TimeZone><t:Bias>{bias}</t:Bias>
        <t:StandardTime><t:Bias>0</t:Bias><t:Time>00:00:00</t:Time><t:DayOrder>1</t:DayOrder><t:Month>1</t:Month><t:DayOfWeek>Monday</t:DayOfWeek></t:StandardTime>
        <t:DaylightTime><t:Bias>0</t:Bias><t:Time>00:00:00</t:Time><t:DayOrder>5</t:DayOrder><t:Month>12</t:Month><t:DayOfWeek>Sunday</t:DayOfWeek></t:DaylightTime>
      </t:TimeZone>
      <t:WorkingPeriodArray><t:WorkingPeriod>
        <t:DayOfWeek>Monday Tuesday Wednesday Thursday Friday</t:DayOfWeek>
        <t:StartTimeInMinutes>{start}</t:StartTimeInMinutes><t:EndTimeInMinutes>{end}</t:EndTimeInMinutes>
      </t:WorkingPeriod></t:WorkingPeriodArray>
    </t:WorkingHours>
  </m:FreeBusyView>
</m:FreeBusyResponse>"""


NO_FREE_BUSY = """<m:FreeBusyResponse>
  <m:ResponseMessage ResponseClass="Error"><m:MessageText>Unable to resolve e-mail address.</m:MessageText>
    <m:ResponseCode>ErrorMailRecipientNotFound</m:ResponseCode><m:DescriptiveLinkKey>0</m:DescriptiveLinkKey></m:ResponseMessage>
  <m:FreeBusyView><t:FreeBusyViewType>None</t:FreeBusyViewType></m:FreeBusyView>
</m:FreeBusyResponse>"""

TIME_ZONES = f"""<m:GetServerTimeZonesResponse {NS}><m:ResponseMessages>
  <m:GetServerTimeZonesResponseMessage ResponseClass="Success">{OK}
    <m:TimeZoneDefinitions>
      <t:TimeZoneDefinition Id="Russian Standard Time" Name="(UTC+03:00) Moscow, St. Petersburg">
        <t:Periods><t:Period Bias="-PT3H" Name="Standard" Id="std"/></t:Periods>
        <t:TransitionsGroups><t:TransitionsGroup Id="0">
          <t:Transition><t:To Kind="Period">std</t:To></t:Transition>
        </t:TransitionsGroup></t:TransitionsGroups>
        <t:Transitions><t:Transition><t:To Kind="Group">0</t:To></t:Transition></t:Transitions>
      </t:TimeZoneDefinition>
    </m:TimeZoneDefinitions>
  </m:GetServerTimeZonesResponseMessage>
</m:ResponseMessages></m:GetServerTimeZonesResponse>"""

ROOM_LISTS = f"""<m:GetRoomListsResponse ResponseClass="Success" {NS}>{OK}
  <m:RoomLists>
    <t:Address>{mailbox("Все места", "all@example.com", "PublicDL")}</t:Address>
    <t:Address>{mailbox("Переговорные Север", "north@example.com", "PublicDL")}</t:Address>
  </m:RoomLists></m:GetRoomListsResponse>"""

ROOMS = f"""<m:GetRoomsResponse ResponseClass="Success" {NS}>{OK}
  <m:Rooms>
    <t:Room><t:Id>{mailbox("Комната Север", "MTR-north@example.com")}</t:Id></t:Room>
    <t:Room><t:Id>{mailbox("Комната Юг", "MTR-south@example.com")}</t:Id></t:Room>
  </m:Rooms></m:GetRoomsResponse>"""

PEOPLE = f"""<m:ResolveNamesResponse {NS}><m:ResponseMessages>
  <m:ResolveNamesResponseMessage ResponseClass="Warning">
    <m:MessageText>Multiple results were found.</m:MessageText>
    <m:ResponseCode>ErrorNameResolutionMultipleResults</m:ResponseCode><m:DescriptiveLinkKey>0</m:DescriptiveLinkKey>
    <m:ResolutionSet TotalItemsInView="2" IncludesLastItemInRange="true">
      <t:Resolution><t:Mailbox>{mailbox("Пётр Иванов", "ivanov@example.com")}</t:Mailbox>
        <t:Contact><t:DisplayName>Пётр Иванов</t:DisplayName><t:Department>Разработка</t:Department>
          <t:JobTitle>Инженер</t:JobTitle><t:OfficeLocation>Север, 3 этаж</t:OfficeLocation></t:Contact></t:Resolution>
      <t:Resolution><t:Mailbox>{mailbox("Ивановы, рассылка", "ivanovs@example.com", "PublicDL")}</t:Mailbox>
        <t:Contact><t:DisplayName>Ивановы, рассылка</t:DisplayName></t:Contact></t:Resolution>
    </m:ResolutionSet>
  </m:ResolveNamesResponseMessage>
</m:ResponseMessages></m:ResolveNamesResponse>"""

NOBODY = f"""<m:ResolveNamesResponse {NS}><m:ResponseMessages>
  <m:ResolveNamesResponseMessage ResponseClass="Error"><m:MessageText>No results were found.</m:MessageText>
    <m:ResponseCode>ErrorNameResolutionNoResults</m:ResponseCode><m:DescriptiveLinkKey>0</m:DescriptiveLinkKey>
  </m:ResolveNamesResponseMessage>
</m:ResponseMessages></m:ResolveNamesResponse>"""

FOLDER = f"""<m:GetFolderResponse {NS}><m:ResponseMessages>
  <m:GetFolderResponseMessage ResponseClass="Success">{OK}
    <m:Folders><t:CalendarFolder><t:FolderId Id="calendar-id" ChangeKey="AQ=="/>
      <t:FolderClass>IPF.Appointment</t:FolderClass><t:DisplayName>Календарь</t:DisplayName>
      <t:TotalCount>3</t:TotalCount><t:ChildFolderCount>0</t:ChildFolderCount></t:CalendarFolder></m:Folders>
  </m:GetFolderResponseMessage>
</m:ResponseMessages></m:GetFolderResponse>"""

CREATED = f"""<m:CreateItemResponse {NS}><m:ResponseMessages>
  <m:CreateItemResponseMessage ResponseClass="Success">{OK}
    <m:Items><t:CalendarItem><t:ItemId Id="new-item" ChangeKey="AQ=="/></t:CalendarItem></m:Items>
  </m:CreateItemResponseMessage>
</m:ResponseMessages></m:CreateItemResponse>"""


def found_items(*items):
    inner = "".join(
        f'<t:CalendarItem><t:ItemId Id="i{n}" ChangeKey="AQ=="/><t:Subject>{subject}</t:Subject>'
        f"<t:Start>{start}</t:Start></t:CalendarItem>" for n, (subject, start) in enumerate(items))
    return f"""<m:FindItemResponse {NS}><m:ResponseMessages>
  <m:FindItemResponseMessage ResponseClass="Success">{OK}
    <m:RootFolder TotalItemsInView="{len(items)}" IncludesLastItemInRange="true"><t:Items>{inner}</t:Items></m:RootFolder>
  </m:FindItemResponseMessage>
</m:ResponseMessages></m:FindItemResponse>"""


class FakeEws(http.server.BaseHTTPRequestHandler):
    def do_POST(self):
        body = self.rfile.read(int(self.headers["Content-Length"])).decode("utf-8")
        operation = ET.fromstring(body).find("{http://schemas.xmlsoap.org/soap/envelope/}Body")[0]
        name = operation.tag.split("}")[1]
        self.server.seen.append((name, body))
        answer = self.server.answers.get(name)
        if self.server.refuse_login or answer is None:
            self.send_response(401 if self.server.refuse_login else 500)
            self.send_header("Content-Length", "0")
            self.end_headers()
            return
        text = answer(operation) if callable(answer) else answer
        payload = (
            '<?xml version="1.0" encoding="utf-8"?><s:Envelope xmlns:s="http://schemas.xmlsoap.org/soap/envelope/">'
            f'<s:Header><h:ServerVersionInfo xmlns:h="{T}" MajorVersion="15" MinorVersion="1" MajorBuildNumber="2507" '
            f'MinorBuildNumber="61" Version="V2017_07_11"/></s:Header><s:Body>{text}</s:Body></s:Envelope>'
        ).encode("utf-8")
        self.send_response(200)
        self.send_header("Content-Type", "text/xml; charset=utf-8")
        self.send_header("Content-Length", str(len(payload)))
        self.end_headers()
        self.wfile.write(payload)

    def log_message(self, *args):
        pass


@unittest.skipIf(NOAUTH is None, "exchangelib is not installed")
class ExchangeTest(unittest.TestCase):
    def setUp(self):
        self.server = http.server.ThreadingHTTPServer(("127.0.0.1", 0), FakeEws)
        self.server.seen, self.server.refuse_login = [], False
        self.schedule = {}
        self.server.answers = {
            "GetServerTimeZones": TIME_ZONES, "GetRoomLists": ROOM_LISTS, "GetRooms": ROOMS, "ResolveNames": PEOPLE,
            "GetFolder": FOLDER, "FindItem": found_items(), "CreateItem": CREATED,
            "GetUserAvailabilityRequest": self.availability,
        }
        threading.Thread(target=self.server.serve_forever, daemon=True).start()
        self.addCleanup(self.server.server_close)
        self.addCleanup(self.server.shutdown)
        url = f"http://127.0.0.1:{self.server.server_address[1]}/EWS/Exchange.asmx"
        self.exchange = cm.Exchange(url, "owner@example.com", "not-a-real-password", "owner@example.com",
                                    "Europe/Moscow", auth_type=NOAUTH)
        self.tools = cm.Tools(lambda: self.exchange)
        self.tools.now = lambda: dt.datetime(2027, 1, 9, 15, 0, tzinfo=MSK)

    def availability(self, operation):
        emails = [e.text for e in operation.iter(f"{{{T}}}Address")]
        window = [e.text for e in operation.iter(f"{{{T}}}StartTime")] + [e.text for e in operation.iter(f"{{{T}}}EndTime")]
        days = (dt.datetime.fromisoformat(window[1]) - dt.datetime.fromisoformat(window[0])).days
        answers = "".join(self.schedule.get(email.lower(), lambda d: free_busy("0" * 48 * d))(days) for email in emails)
        return f"<m:GetUserAvailabilityResponse {NS}><m:FreeBusyResponseArray>{answers}</m:FreeBusyResponseArray></m:GetUserAvailabilityResponse>"

    def sent(self, name):
        return [body for seen, body in self.server.seen if seen == name]

    def test_people(self):
        people = self.exchange.people("иванов")
        self.assertEqual(people[0], {"name": "Пётр Иванов", "email": "ivanov@example.com", "title": "Инженер",
                                     "department": "Разработка", "office": "Север, 3 этаж"})
        self.assertEqual(people[1], {"name": "Ивановы, рассылка", "email": "ivanovs@example.com", "type": "PublicDL"})
        request = self.sent("ResolveNames")[0]
        self.assertIn('ReturnFullContactData="true"', request)
        self.assertIn("иванов", request)
        self.server.answers["ResolveNames"] = NOBODY
        self.assertEqual(self.exchange.people("никто"), [])

    def test_rooms_are_asked_once(self):
        self.assertEqual(self.exchange.room_lists()[1], ("Переговорные Север", "north@example.com"))
        self.assertEqual(self.exchange.rooms("north@example.com")[0], ("Комната Север", "MTR-north@example.com"))
        self.exchange.room_lists(), self.exchange.rooms("north@example.com")
        self.assertEqual((len(self.sent("GetRoomLists")), len(self.sent("GetRooms"))), (1, 1))
        self.assertIn("north@example.com", self.sent("GetRooms")[0])

    def test_find_slots_end_to_end(self):
        busy_morning = "0" * 18 + "2" * 6 + "0" * 24  # 09:00-12:00
        self.schedule["ivanov@example.com"] = lambda days: free_busy(busy_morning * days, start=600, end=1080)
        self.schedule["ghost@example.com"] = lambda days: NO_FREE_BUSY
        self.schedule["mtr-north@example.com"] = lambda days: free_busy("2" * 48 * days, start=0, end=1440)
        found = self.tools.find_meeting_slots(attendees=["ivanov@example.com", "ghost@example.com"], site="север",
                                              date_from="2027-01-11", date_to="2027-01-12")
        self.assertEqual([(o["start"], o["everyone_free_until"]) for o in found["options"]],
                         [("2027-01-11T12:00", "18:00"), ("2027-01-12T12:00", "18:00")])
        self.assertEqual(found["options"][0]["free_rooms"], [{"name": "Комната Юг", "email": "MTR-south@example.com"}])
        self.assertEqual(found["no_schedule_data"], ["ghost@example.com"])
        request = self.sent("GetUserAvailabilityRequest")[0]
        # Details would bring the subjects of other people's meetings in rooms: they must not be asked for.
        self.assertIn("<t:RequestedView>FreeBusyMerged</t:RequestedView>", request)
        self.assertIn("<t:StartTime>2027-01-11T00:00:00+03:00</t:StartTime>", request)
        self.assertIn("<t:EndTime>2027-01-13T00:00:00+03:00</t:EndTime>", request)
        self.assertIn("<t:MergedFreeBusyIntervalInMinutes>30</t:MergedFreeBusyIntervalInMinutes>", request)
        self.assertIn("<t:Bias>-180</t:Bias>", request)

    def test_working_hours_follow_the_person_zone(self):
        # A colleague two hours east works 09:00-18:00 there, which is 07:00-16:00 here.
        self.schedule["ivanov@example.com"] = lambda days: free_busy("0" * 48 * days, bias=-300)
        found = self.tools.find_meeting_slots(attendees=["ivanov@example.com"], date_from="2027-01-11", date_to="2027-01-11")
        self.assertEqual([(o["start"], o["everyone_free_until"]) for o in found["options"]], [("2027-01-11T09:00", "16:00")])

    def test_end_of_day_written_as_1440(self):
        self.schedule["owner@example.com"] = lambda days: free_busy("0" * 48 * days, start=1320, end=1440)
        found = self.tools.find_meeting_slots(date_from="2027-01-11", date_to="2027-01-11")
        self.assertEqual([(o["start"], o["everyone_free_until"]) for o in found["options"]], [("2027-01-11T22:00", "00:00")])

    def test_draft_is_saved_without_sending(self):
        made = self.tools.create_meeting_draft(subject="План", start="2027-01-11T10:00", duration_minutes=90,
                                               attendees=["ivanov@example.com"], room="MTR-north@example.com",
                                               body="Обсудим план")
        self.assertTrue(made["created"])
        request = self.sent("CreateItem")[0]
        self.assertIn('SendMeetingInvitations="SendToNone"', request)
        self.assertNotIn("SendOnlyToAll", request)
        self.assertNotIn("SendToAllAndSaveCopy", request)
        item = ET.fromstring(request).find(f".//{{{T}}}CalendarItem")
        text = lambda path: [e.text for e in item.iterfind(path.replace("t:", f"{{{T}}}"))]
        self.assertEqual(text("t:Subject"), ["План"])
        self.assertEqual(text("t:Categories/t:String"), [cm.DRAFT_CATEGORY])
        self.assertEqual(text("t:RequiredAttendees/t:Attendee/t:Mailbox/t:EmailAddress"), ["ivanov@example.com"])
        self.assertEqual(text("t:Resources/t:Attendee/t:Mailbox/t:EmailAddress"), ["mtr-north@example.com"])
        self.assertEqual(text("t:Start"), ["2027-01-11T10:00:00+03:00"])
        self.assertEqual(text("t:End"), ["2027-01-11T11:30:00+03:00"])
        self.assertEqual(text("t:ReminderIsSet") + text("t:ReminderMinutesBeforeStart"), ["1", "15"])
        self.assertEqual(len(self.sent("CreateItem")), 1)
        self.assertEqual(self.sent("SendItem") + self.sent("UpdateItem"), [])

    def test_existing_draft_is_not_repeated(self):
        self.server.answers["FindItem"] = found_items(("Другая встреча", "2027-01-11T07:00:00Z"), ("План", "2027-01-11T07:00:00Z"))
        made = self.tools.create_meeting_draft(subject="План", start="2027-01-11T10:00")
        self.assertFalse(made["created"])
        self.assertEqual(self.sent("CreateItem"), [])
        self.assertIn("CalendarView", self.sent("FindItem")[0])

    def test_refused_login_is_tried_once(self):
        self.server.refuse_login = True
        for _ in range(3):
            with self.assertRaisesRegex(cm.CalendarError, "отклонил вход"):
                self.exchange.people("иванов")
        self.assertEqual(len(self.server.seen), 1)
        self.server.refuse_login = False
        with self.assertRaisesRegex(cm.CalendarError, "отклонил вход"):
            self.tools.find_meeting_slots()
        self.assertEqual(len(self.server.seen), 1)

    def test_server_trouble_is_reported(self):
        del self.server.answers["GetRoomLists"]
        with self.assertRaisesRegex(cm.CalendarError, "не выполнил запрос"):
            self.exchange.room_lists()
        self.assertFalse(self.exchange.locked)

    def test_check_command(self):
        out = io.StringIO()
        with contextlib.redirect_stdout(out):
            code = cm.check(self.tools)
        self.assertEqual((code, out.getvalue().count("OK  ")), (0, 4), out.getvalue())
        self.assertEqual(self.sent("CreateItem"), [])
        self.server.refuse_login = True
        self.exchange.room_lists.cache_clear()
        with contextlib.redirect_stdout(out):
            self.assertEqual(cm.check(self.tools), 1)
        self.assertIn("FAIL", out.getvalue())


class NtlmEws(FakeEws):
    """The same stand-in behind a real NTLM login, checked by pyspnego's own server side."""

    protocol_version = "HTTP/1.1"  # NTLM signs in a connection, so it has to stay open

    def setup(self):
        super().setup()
        self.context, self.logged_in = None, False

    def challenge(self, token=b""):
        self.rfile.read(int(self.headers.get("Content-Length") or 0))
        self.send_response(401)
        self.send_header("WWW-Authenticate", ("NTLM " + base64.b64encode(token).decode()).strip())
        self.send_header("Content-Length", "0")
        self.end_headers()

    def do_POST(self):
        header = self.headers.get("Authorization", "")
        if not self.logged_in:
            if not header.startswith("NTLM "):
                return self.challenge()
            token = base64.b64decode(header[5:])
            if token[8] == 1:  # the first client message
                self.context = spnego.server(protocol="ntlm", options=spnego.NegotiateOptions.use_ntlm)
                return self.challenge(self.context.step(token))
            try:
                self.context.step(token)
            except spnego.exceptions.SpnegoError:
                self.server.failed_logins += 1
                return self.challenge()
            self.server.good_logins += 1
            self.logged_in = True
        super().do_POST()


@unittest.skipIf(NOAUTH is None, "exchangelib is not installed")
class NtlmTest(unittest.TestCase):
    def setUp(self):
        accounts = tempfile.NamedTemporaryFile("w", suffix=".ntlm", delete=False)
        accounts.write(":owner@example.com:Correct-Horse-1\n")
        accounts.close()
        self.addCleanup(os.unlink, accounts.name)
        patched = unittest.mock.patch.dict(os.environ, {"NTLM_USER_FILE": accounts.name})
        patched.start()
        self.addCleanup(patched.stop)
        self.server = http.server.ThreadingHTTPServer(("127.0.0.1", 0), NtlmEws)
        self.server.seen, self.server.refuse_login = [], False
        self.server.good_logins = self.server.failed_logins = 0
        self.server.answers = {"GetRoomLists": ROOM_LISTS}
        threading.Thread(target=self.server.serve_forever, daemon=True).start()
        self.addCleanup(self.server.server_close)
        self.addCleanup(self.server.shutdown)
        self.url = f"http://127.0.0.1:{self.server.server_address[1]}/EWS/Exchange.asmx"

    def exchange(self, password):
        return cm.Exchange(self.url, "owner@example.com", password, "owner@example.com", "Europe/Moscow")

    def test_right_password_signs_in_with_ntlm(self):
        self.assertEqual(len(self.exchange("Correct-Horse-1").room_lists()), 2)
        self.assertEqual((self.server.good_logins, self.server.failed_logins), (1, 0))

    def test_wrong_password_costs_one_failed_login(self):
        exchange = self.exchange("an-old-password")
        for _ in range(3):
            with self.assertRaisesRegex(cm.CalendarError, "отклонил вход"):
                exchange.room_lists()
        self.assertEqual((self.server.good_logins, self.server.failed_logins), (0, 1))


if __name__ == "__main__":
    unittest.main()
