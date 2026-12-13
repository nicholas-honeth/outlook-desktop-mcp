"""
Outlook Desktop MCP - Event Attendees and Unsent-Meeting Deletion MCP Test
===========================================================================
Drives the server over MCP stdio (sending disabled) and checks in Outlook:

* update_event adds required/optional attendees to a personal appointment
  (it becomes a meeting; nothing is sent) and removes attendees
* removing an unknown attendee gives a clear error
* attendees of a meeting you were invited to cannot be changed
* create_meeting honours reminder_minutes
* delete_event deletes a meeting whose invitation was never sent
* tool descriptions say that nothing is sent while sending is disabled

Placeholder addresses only (@example.invalid). Everything created is
deleted at the end (also from Deleted Items).

Run: python tests/event_attendees_mcp_test.py
"""
import asyncio
import json
import logging
import os
import sys
from datetime import datetime, timedelta

ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))
sys.path.insert(0, os.path.join(ROOT, "src"))
logging.basicConfig(level=logging.WARNING, stream=sys.stderr)

TAG = "MCP-TEST " + datetime.now().strftime("%H%M%S")
A1, A2 = "attendee.one@example.invalid", "attendee.two@example.invalid"


def log(msg):
    print(msg, file=sys.stderr, flush=True)


def com():
    import pythoncom
    import win32com.client
    pythoncom.CoInitialize()
    o = win32com.client.Dispatch("Outlook.Application")
    return o, o.GetNamespace("MAPI")


def exists(ns, eid):
    try:
        ns.GetItemFromID(eid)
        return True
    except Exception:
        return False


def purge(ns, ids, tag):
    for eid in ids:
        try:
            ns.GetItemFromID(eid).Delete()
        except Exception:
            pass
    for folder in (3, 9):
        items = ns.GetDefaultFolder(folder).Items.Restrict(
            f"@SQL=\"urn:schemas:httpmail:subject\" LIKE '%{tag}%'")
        for i in range(items.Count, 0, -1):
            try:
                items.Item(i).Delete()
            except Exception:
                pass
    items = ns.GetDefaultFolder(3).Items.Restrict(
        f"@SQL=\"urn:schemas:httpmail:subject\" LIKE '%{tag}%'")
    for i in range(items.Count, 0, -1):
        try:
            items.Item(i).Delete()
        except Exception:
            pass


async def run():
    from mcp.client.session import ClientSession
    from mcp.client.stdio import StdioServerParameters, stdio_client

    outlook, ns = com()
    created, results = [], []

    def check(name, cond, detail=""):
        results.append((name, bool(cond)))
        log(f"  {'PASS' if cond else 'FAIL'}: {name}"
            + (f" — {detail}" if detail and not cond else ""))

    env = {k: v for k, v in os.environ.items() if k != "OUTLOOK_MCP_ALLOW_SEND"}
    params = StdioServerParameters(
        command=sys.executable,
        args=[os.path.join(ROOT, "src", "outlook_desktop_mcp", "server.py")],
        cwd=ROOT, env=env,
    )
    day = (datetime.now() + timedelta(days=45)).replace(hour=13, minute=0, second=0, microsecond=0)
    start = day.strftime("%Y-%m-%d %H:%M")
    end = (day + timedelta(hours=1)).strftime("%Y-%m-%d %H:%M")

    async with stdio_client(params) as (r, w):
        async with ClientSession(r, w) as s:
            await s.initialize()

            async def call(tool, **kw):
                res = await s.call_tool(tool, kw)
                text = res.content[0].text
                try:
                    return json.loads(text)
                except ValueError:
                    return text

            log("--- tool descriptions ---")
            tools = {t.name: t.description for t in (await s.list_tools()).tools}
            check("create_meeting says nothing is sent when disabled",
                  "NO invitations" in tools["create_meeting"])
            check("delete_event explains unsent / sent cases",
                  "never sent" in tools["delete_event"] and "refused" in tools["delete_event"])
            check("respond_to_meeting says it is refused when disabled",
                  "refused" in tools["respond_to_meeting"])

            log("--- add attendees to a personal appointment ---")
            ev = await call("create_event", subject=f"{TAG} appt", start=start,
                            end=end, reminder_minutes=0)
            created.append(ev["entry_id"])
            eid = ev["entry_id"]
            up = await call("update_event", entry_id=eid,
                            add_required_attendees=A1, add_optional_attendees=A2)
            item = ns.GetItemFromID(eid)
            check("became a meeting", item.MeetingStatus == 1, str(up)[:300])
            check("required + optional attendees set",
                  A1 in (item.RequiredAttendees or "") and A2 in (item.OptionalAttendees or ""),
                  f"{item.RequiredAttendees} | {item.OptionalAttendees}")
            check("result notes nothing was sent",
                  isinstance(up, dict) and "nothing was sent" in up.get("note", ""), str(up)[:300])

            up = await call("update_event", entry_id=eid, remove_attendees=A2)
            item = ns.GetItemFromID(eid)
            check("attendee removed",
                  A2 not in (item.OptionalAttendees or "") and A1 in (item.RequiredAttendees or ""),
                  str(up)[:300])
            bad = await call("update_event", entry_id=eid, remove_attendees="nobody@example.invalid")
            check("unknown attendee gives clear error",
                  isinstance(bad, str) and "No attendee matching" in bad, str(bad))

            log("--- delete unsent meeting ---")
            de = await call("delete_event", entry_id=eid)
            check("unsent meeting deleted", "never been sent" in str(de) and not exists(ns, eid), str(de))

            log("--- create_meeting reminder ---")
            mt = await call("create_meeting", subject=f"{TAG} meeting", start=start,
                            end=end, required_attendees=A1, reminder_minutes=0)
            meid = str(mt).rsplit("entry_id: ", 1)[-1].strip()
            if exists(ns, meid):
                created.append(meid)
                m = ns.GetItemFromID(meid)
                check("reminder off when 0", not m.ReminderSet)
                de = await call("delete_event", entry_id=meid)
                check("create_meeting result deletable while unsent",
                      "never been sent" in str(de) and not exists(ns, meid), str(de))
            else:
                check("create_meeting returned entry_id", False, str(mt))

            log("--- check_meeting_notifications ---")
            mt = await call("create_meeting", subject=f"{TAG} notify", start=start,
                            end=end, required_attendees=A1, reminder_minutes=0)
            nid = str(mt).rsplit("entry_id: ", 1)[-1].strip()
            created.append(nid)
            cm = await call("check_meeting_notifications")
            check("unsent invitation reported",
                  isinstance(cm, dict) and any(m["entry_id"] == nid for m in cm["unsent_invitations"]),
                  str(cm)[:300])
            # Simulate "invitation was sent, then deleted without cancelling":
            # mark it invited (test-only property write), then delete locally.
            m = ns.GetItemFromID(nid)
            m.PropertyAccessor.SetProperty(
                "http://schemas.microsoft.com/mapi/id/{00062002-0000-0000-C000-000000000046}/8229000B", True)
            m.Save()
            m = ns.GetItemFromID(nid)
            subj = m.Subject
            m.Delete()
            cm = await call("check_meeting_notifications")
            check("deleted-without-cancellation reported",
                  any(x["subject"] == subj for x in cm["deleted_without_cancellation"])
                  and not any(x["subject"] == subj for x in cm["unsent_invitations"]),
                  str(cm)[:300])

            log("--- received meeting is protected ---")
            cal = ns.GetDefaultFolder(9).Items.Restrict("[MeetingStatus] = 3")
            if cal.Count:
                rec = cal.Item(1)
                before = (rec.RequiredAttendees, rec.OptionalAttendees)
                r = await call("update_event", entry_id=rec.EntryID, add_optional_attendees=A2)
                rec2 = ns.GetItemFromID(rec.EntryID)
                check("refused on invited meeting, unchanged",
                      isinstance(r, str) and "only the organizer" in r
                      and (rec2.RequiredAttendees, rec2.OptionalAttendees) == before, str(r))
            else:
                log("  SKIP: no received meeting in calendar")

    purge(ns, created, TAG)
    passed = sum(1 for _, ok in results if ok)
    log("=" * 60)
    log(f"Results: {passed}/{len(results)} passed")
    log("=" * 60)
    return passed == len(results)


if __name__ == "__main__":
    sys.exit(0 if asyncio.run(run()) else 1)
