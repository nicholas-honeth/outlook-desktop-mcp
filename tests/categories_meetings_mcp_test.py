"""
Outlook Desktop MCP - Private Events, Categories and Meeting Items MCP Test
============================================================================
Drives the server over MCP stdio and checks results in Outlook via COM:

* create_event / update_event / create_task: `private` and `categories`
* unknown category names are refused before anything is created
* list_events / search_events `category` filter; set_category modes
* read_email works on meeting requests, cancellations and responses
  (MeetingItem has no To/CC, which used to make the read fail)
* read_email returns JSON for every recent inbox item (sweep)
* mark_as_unread / mark_as_read accept meeting items (state restored)

Test events/tasks are deleted at the end (also from Deleted Items). Inbox
items are only read, apart from an unread/read toggle that is put back.
Uses the first two categories in the user's Outlook category list.

Run: python tests/categories_meetings_mcp_test.py [sweep_count]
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
SWEEP = int(sys.argv[1]) if len(sys.argv) > 1 else 150


def log(msg):
    print(msg, file=sys.stderr, flush=True)


def com():
    import pythoncom
    import win32com.client
    pythoncom.CoInitialize()
    o = win32com.client.Dispatch("Outlook.Application")
    return o, o.GetNamespace("MAPI")


def purge(namespace, entry_ids, tag):
    for eid in entry_ids:
        try:
            namespace.GetItemFromID(eid).Delete()
        except Exception:
            pass
    items = namespace.GetDefaultFolder(3).Items.Restrict(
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
    cats = [ns.Categories.Item(i).Name for i in range(1, ns.Categories.Count + 1)]
    if len(cats) < 2:
        log("Need at least two Outlook categories for this test.")
        return False
    cat_a, cat_b = cats[0], cats[1]
    log(f"Using categories: {cat_a!r}, {cat_b!r}")

    created, results = [], []

    def check(name, cond, detail=""):
        results.append((name, bool(cond)))
        log(f"  {'PASS' if cond else 'FAIL'}: {name}"
            + (f" — {detail}" if detail and not cond else ""))

    params = StdioServerParameters(
        command=sys.executable,
        args=[os.path.join(ROOT, "src", "outlook_desktop_mcp", "server.py")],
        cwd=ROOT,
    )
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

            log("--- list_categories ---")
            lc = await call("list_categories")
            check("categories have colour names",
                  isinstance(lc, list) and all(isinstance(c["color"], str) for c in lc), str(lc)[:200])

            log("--- private event with categories ---")
            day = (datetime.now() + timedelta(days=40)).replace(hour=9, minute=0, second=0, microsecond=0)
            ev = await call("create_event", subject=f"{TAG} private",
                            start=day.strftime("%Y-%m-%d %H:%M"),
                            end=(day + timedelta(hours=1)).strftime("%Y-%m-%d %H:%M"),
                            reminder_minutes=0, private=True,
                            categories=[cat_a.lower(), cat_b.upper()])
            ok = isinstance(ev, dict)
            check("create_event ok", ok, str(ev))
            if ok:
                created.append(ev["entry_id"])
                item = ns.GetItemFromID(ev["entry_id"])
                check("Sensitivity = private", item.Sensitivity == 2)
                names = [c.strip() for c in item.Categories.replace(";", ",").split(",")]
                check("categories canonical", names == [cat_a, cat_b], item.Categories)
                ge = await call("get_event", entry_id=ev["entry_id"])
                check("get_event reports private + categories",
                      ge.get("private") is True and ge.get("sensitivity") == "private"
                      and cat_a in ge.get("categories", ""), str(ge)[:300])

                win = dict(start_date=day.strftime("%Y-%m-%d"),
                           end_date=(day + timedelta(days=1)).strftime("%Y-%m-%d"), count=50)
                le = await call("list_events", category=cat_a, **win)
                check("list_events category filter includes it",
                      any(e["entry_id"] == ev["entry_id"] for e in le), str(le)[:200])

                up = await call("update_event", entry_id=ev["entry_id"],
                                private=False, categories=cat_b)
                item = ns.GetItemFromID(ev["entry_id"])
                check("update_event: private off, categories replaced",
                      item.Sensitivity == 0 and item.Categories == cat_b, f"{up}")
                le = await call("list_events", category=cat_a, **win)
                check("list_events category filter excludes it now",
                      not any(e["entry_id"] == ev["entry_id"] for e in le))
                se = await call("search_events", query="", category=cat_b, **win)
                check("search_events by category only",
                      any(e["entry_id"] == ev["entry_id"] for e in se), str(se)[:200])

                sc = await call("set_category", entry_id=ev["entry_id"],
                                categories=cat_a, mode="add")
                item = ns.GetItemFromID(ev["entry_id"])
                check("set_category add", cat_a in item.Categories and cat_b in item.Categories, str(sc))
                sc = await call("set_category", entry_id=ev["entry_id"],
                                categories=cat_b, mode="remove")
                item = ns.GetItemFromID(ev["entry_id"])
                check("set_category remove", item.Categories == cat_a, item.Categories)
                up = await call("update_event", entry_id=ev["entry_id"], categories="")
                check("categories='' clears", ns.GetItemFromID(ev["entry_id"]).Categories in ("", None))

            log("--- unknown category refused ---")
            bad = await call("create_event", subject=f"{TAG} badcat",
                             start=day.strftime("%Y-%m-%d %H:%M"),
                             end=(day + timedelta(hours=1)).strftime("%Y-%m-%d %H:%M"),
                             categories="No Such Category XYZ")
            check("clear error listing categories",
                  isinstance(bad, str) and "Unknown category" in bad and cat_a in bad, str(bad))
            leftover = ns.GetDefaultFolder(9).Items.Restrict(
                f"@SQL=\"urn:schemas:httpmail:subject\" LIKE '%{TAG} badcat%'")
            check("nothing created on error", leftover.Count == 0)

            log("--- private task with category ---")
            tk = await call("create_task", subject=f"{TAG} task", private=True,
                            categories=cat_a)
            if isinstance(tk, dict):
                created.append(tk["entry_id"])
                t = ns.GetItemFromID(tk["entry_id"])
                check("task private + category", t.Sensitivity == 2 and t.Categories == cat_a)
            else:
                check("create_task ok", False, str(tk))

            log("--- meeting items in the inbox ---")
            inbox = ns.GetDefaultFolder(6).Items
            inbox.Sort("[ReceivedTime]", True)
            by_class = {}
            for i in range(1, min(inbox.Count, 1500) + 1):
                it = inbox.Item(i)
                c = it.Class
                if c in (53, 54, 55, 56, 57) and c not in by_class:
                    by_class[c] = it
                if len(by_class) == 5:
                    break
            names = {53: "meeting_request", 54: "meeting_cancellation",
                     55: "meeting_declined", 56: "meeting_accepted",
                     57: "meeting_tentative"}
            for c, it in sorted(by_class.items()):
                d = await call("read_email", entry_id=it.EntryID)
                check(f"read_email on {names[c]}",
                      isinstance(d, dict) and d.get("item_type") == names[c]
                      and "body" in d and d.get("meeting", {}).get("start"),
                      str(d)[:200])
            if 53 in by_class:
                it = by_class[53]
                was_unread = it.UnRead
                r1 = await call("mark_as_unread", entry_id=it.EntryID)
                r2 = await call("mark_as_read", entry_id=it.EntryID)
                it2 = ns.GetItemFromID(it.EntryID)
                it2.UnRead = was_unread
                it2.Save()
                check("mark_as_unread/read accept meeting request",
                      "Error" not in str(r1) and "Error" not in str(r2), f"{r1} | {r2}")

            log(f"--- read_email sweep over {SWEEP} recent inbox items ---")
            failures = []
            kinds = {}
            for i in range(1, min(inbox.Count, SWEEP) + 1):
                it = inbox.Item(i)
                d = await call("read_email", entry_id=it.EntryID)
                if not isinstance(d, dict) or "error" in d:
                    failures.append((it.Class, str(d)[:120]))
                else:
                    kinds[d["item_type"]] = kinds.get(d["item_type"], 0) + 1
            log(f"  item types: {kinds}")
            check(f"all {SWEEP} items read as JSON", not failures, str(failures[:5]))

    purge(ns, created, TAG)
    passed = sum(1 for _, ok in results if ok)
    log("=" * 60)
    log(f"Results: {passed}/{len(results)} passed")
    log("=" * 60)
    return passed == len(results)


if __name__ == "__main__":
    sys.exit(0 if asyncio.run(run()) else 1)
