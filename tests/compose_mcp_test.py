"""
Outlook Desktop MCP - Drafts, Signature and Attachments MCP Test
=================================================================
Drives the server over MCP stdio and checks the results in Outlook via COM:

* create_draft uses the user's compose font and adds the default signature
* update_draft edits text/recipients/attachments in place, keeping signature
* reply_draft keeps the quoted (HTML) thread and takes attachments
* create_event / update_event / create_task attachments, list/save/remove
* list_attachments hides recurrence-exception "Untitled.msg" entries

Nothing is sent. Every item created is deleted at the end (also from
Deleted Items). Requires Classic Outlook running and the server's
dependencies in the Python running this script.

Run: python tests/compose_mcp_test.py
"""
import asyncio
import json
import logging
import os
import re
import sys
import tempfile
from datetime import datetime, timedelta

ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))
sys.path.insert(0, os.path.join(ROOT, "src"))
logging.basicConfig(level=logging.WARNING, stream=sys.stderr)

TAG = "MCP-TEST " + datetime.now().strftime("%H%M%S")


def log(msg):
    print(msg, file=sys.stderr, flush=True)


# ---------------------------------------------------------------- COM side

def com():
    import pythoncom
    import win32com.client
    pythoncom.CoInitialize()
    o = win32com.client.Dispatch("Outlook.Application")
    return o, o.GetNamespace("MAPI")


def native_compose_font(outlook):
    """Font Outlook itself uses for the first line of a new message."""
    m = outlook.CreateItem(0)
    insp = m.GetInspector
    rng = insp.WordEditor.Paragraphs(1).Range
    font = (rng.Font.Name, rng.Font.Size)
    m.Close(1)  # olDiscard
    return font


def para_fonts(item, needle):
    """(font, size) of every Word paragraph containing needle."""
    insp = item.GetInspector
    doc = insp.WordEditor
    out = []
    for i in range(1, doc.Paragraphs.Count + 1):
        rng = doc.Paragraphs(i).Range
        if needle in rng.Text:
            out.append((rng.Font.Name, rng.Font.Size))
    insp.Close(1)
    return out


def purge(namespace, entry_ids, tag):
    for eid in entry_ids:
        try:
            namespace.GetItemFromID(eid).Delete()
        except Exception:
            pass
    deleted = namespace.GetDefaultFolder(3)
    items = deleted.Items.Restrict(
        f"@SQL=\"urn:schemas:httpmail:subject\" LIKE '%{tag}%'")
    for i in range(items.Count, 0, -1):
        try:
            items.Item(i).Delete()
        except Exception:
            pass


def find_recurring_with_exceptions(namespace):
    from outlook_desktop_mcp.utils.attachments import attachment_info
    cal = namespace.GetDefaultFolder(9)
    items = cal.Items.Restrict("[IsRecurring] = True")
    for i in range(1, min(items.Count, 400) + 1):
        it = items.Item(i)
        try:
            n = it.Attachments.Count
        except Exception:
            continue
        for k in range(1, n + 1):
            if attachment_info(it.Attachments.Item(k), k)["_recurrence_exception"]:
                return it.EntryID, n
    return None, 0


# ---------------------------------------------------------------- test run

async def run():
    from mcp.client.session import ClientSession
    from mcp.client.stdio import StdioServerParameters, stdio_client

    outlook, ns = com()
    want_font = native_compose_font(outlook)
    log(f"Native compose font: {want_font}")

    tmp = tempfile.mkdtemp(prefix="odmcp_")
    files = {}
    for name, text in (("notes.txt", "hello"), ("data.csv", "a,b\n1,2"),
                       ("extra.md", "# x")):
        files[name] = os.path.join(tmp, name)
        with open(files[name], "w") as f:
            f.write(text)
    wsl_style = "/mnt/" + files["data.csv"][0].lower() + \
        files["data.csv"][2:].replace("\\", "/")

    created = []
    results = []

    def check(name, cond, detail=""):
        results.append((name, bool(cond)))
        log(f"  {'PASS' if cond else 'FAIL'}: {name}" + (f" — {detail}" if detail and not cond else ""))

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

            log("--- tools ---")
            names = [t.name for t in (await s.list_tools()).tools]
            for t in ("create_draft", "update_draft", "reply_draft",
                      "add_attachments", "remove_attachment",
                      "list_attachments", "save_attachment"):
                check(f"tool {t} registered", t in names)
            check("send_email not registered", "send_email" not in names)

            log("--- create_draft (text, signature, attachments) ---")
            d = await call("create_draft", to="nobody@example.invalid",
                           subject=f"{TAG} draft",
                           body="Hi there,\n\nFirst paragraph.\nSecond line.",
                           attachments=[files["notes.txt"], wsl_style])
            ok = isinstance(d, dict)
            check("create_draft returns JSON with entry_id", ok and d.get("entry_id"), str(d))
            if ok:
                created.append(d["entry_id"])
                check("signature included", d["signature_included"])
                check("two attachments (Windows + /mnt path)",
                      sorted(a["filename"] for a in d["attachments"]) == ["data.csv", "notes.txt"],
                      str(d["attachments"]))
                item = ns.GetItemFromID(d["entry_id"])
                html = item.HTMLBody
                check("text above signature",
                      0 < html.find("First paragraph.") < html.find("_MailAutoSig"))
                fonts = para_fonts(item, "First paragraph.")
                check("text in native compose font", fonts and fonts[0] == want_font,
                      f"{fonts} vs {want_font}")
                check("signature image still attached",
                      item.Attachments.Count >= 3 and re.search(r'cid:image\d+', html) is not None
                      or "cid:" not in html)

                log("--- update_draft ---")
                u = await call("update_draft", entry_id=d["entry_id"],
                               subject=f"{TAG} draft v2", cc="cc@example.invalid",
                               body="Replaced text.",
                               remove_attachments="notes.txt",
                               add_attachments=files["extra.md"])
                check("update_draft ok", isinstance(u, dict) and u["status"] == "draft_updated", str(u))
                item = ns.GetItemFromID(d["entry_id"])
                html = item.HTMLBody
                check("subject/cc changed", item.Subject.endswith("v2") and "cc@" in (item.CC or ""))
                check("old text gone, new text present",
                      "First paragraph." not in html and "Replaced text." in html)
                check("signature kept once",
                      html.count("_MailAutoSig") >= 1 and html.find("Replaced text.") < html.find("_MailAutoSig"))
                check("attachments swapped",
                      sorted(a["filename"] for a in u["attachments"]) == ["data.csv", "extra.md"],
                      str(u["attachments"]))
                fonts = para_fonts(item, "Replaced text.")
                check("replaced text in compose font", fonts and fonts[0] == want_font, f"{fonts}")

                a = await call("update_draft", entry_id=d["entry_id"],
                               body="Appended line.", body_mode="append")
                html = ns.GetItemFromID(d["entry_id"]).HTMLBody
                check("append keeps order",
                      html.find("Replaced text.") < html.find("Appended line.") < html.find("_MailAutoSig"))

                bad = await call("update_draft", entry_id=d["entry_id"],
                                 add_attachments="C:\\no\\such\\file.pdf")
                check("missing file gives clear error",
                      isinstance(bad, str) and "File not found" in bad, str(bad))

            log("--- create_draft (html_body, no signature) ---")
            h = await call("create_draft", to="nobody@example.invalid",
                           subject=f"{TAG} html",
                           html_body="<p>Hello <b>bold</b></p><ul><li>Item one</li></ul>",
                           signature=False)
            if isinstance(h, dict):
                created.append(h["entry_id"])
                item = ns.GetItemFromID(h["entry_id"])
                check("no signature when signature=False",
                      not h["signature_included"] and "_MailAutoSig" not in item.HTMLBody)
                fonts = para_fonts(item, "Item one")
                check("list item in compose font", fonts and fonts[0] == want_font, f"{fonts}")
            else:
                check("html draft created", False, str(h))

            log("--- reply_draft ---")
            inbox = ns.GetDefaultFolder(6).Items
            inbox.Sort("[ReceivedTime]", True)
            orig = None
            for i in range(1, min(inbox.Count, 30) + 1):
                it = inbox.Item(i)
                if it.Class == 43 and it.BodyFormat == 2:
                    orig = it
                    break
            if orig is None:
                log("  SKIP: no HTML email in Inbox")
            else:
                rp = await call("reply_draft", entry_id=orig.EntryID,
                                body="Reply text here.", attachments=[files["notes.txt"]])
                if isinstance(rp, dict):
                    created.append(rp["entry_id"])
                    item = ns.GetItemFromID(rp["entry_id"])
                    item.Subject = f"{TAG} " + item.Subject
                    item.Save()
                    html = item.HTMLBody
                    check("reply draft is HTML", item.BodyFormat == 2)
                    check("reply text above quoted thread",
                          0 < html.find("Reply text here.") <
                          min([x for x in (html.find("divRplyFwdMsg"), html.find("border-top:solid #E1E1E1")) if x > 0] or [10**9]))
                    check("reply attachment added",
                          [a["filename"] for a in rp["attachments"]] == ["notes.txt"], str(rp["attachments"]))
                    fonts = para_fonts(item, "Reply text here.")
                    check("reply text in compose font", fonts and fonts[0][0] == want_font[0], f"{fonts}")
                else:
                    check("reply_draft ok", False, str(rp))

            log("--- received mail is protected ---")
            if orig is not None:
                e = await call("add_attachments", entry_id=orig.EntryID,
                               file_paths=files["notes.txt"])
                check("add_attachments refuses received email",
                      isinstance(e, str) and "drafts" in e, str(e))

            log("--- calendar event attachments ---")
            start = (datetime.now() + timedelta(days=30)).replace(hour=10, minute=0, second=0)
            ev = await call("create_event", subject=f"{TAG} event",
                            start=start.strftime("%Y-%m-%d %H:%M"),
                            end=(start + timedelta(hours=1)).strftime("%Y-%m-%d %H:%M"),
                            reminder_minutes=0, attachments=[files["notes.txt"]])
            if isinstance(ev, dict):
                created.append(ev["entry_id"])
                check("event created with attachment",
                      [a["filename"] for a in ev["attachments"]] == ["notes.txt"], str(ev))
                up = await call("update_event", entry_id=ev["entry_id"],
                                add_attachments=[files["data.csv"]])
                check("update_event adds attachment",
                      len(up["attachments"]) == 2, str(up))
                la = await call("list_attachments", entry_id=ev["entry_id"])
                check("list_attachments on event", [a["filename"] for a in la] == ["notes.txt", "data.csv"], str(la))
                ge = await call("get_event", entry_id=ev["entry_id"])
                check("get_event lists attachments", len(ge.get("attachments", [])) == 2, str(ge.get("attachments")))
                outdir = os.path.join(tmp, "out")
                s1 = await call("save_attachment", entry_id=ev["entry_id"],
                                filename="data.csv", save_directory=outdir)
                s2 = await call("save_attachment", entry_id=ev["entry_id"],
                                filename="data.csv", save_directory=outdir)
                check("save_attachment by filename, no overwrite",
                      isinstance(s2, dict) and s1["filename"] == "data.csv"
                      and s2["filename"] == "data (2).csv" and os.path.exists(s2["path"]),
                      f"{s1} {s2}")
                rm = await call("remove_attachment", entry_id=ev["entry_id"], attachment="1")
                check("remove_attachment by index",
                      rm["removed"] == ["notes.txt"] and len(rm["attachments"]) == 1, str(rm))
            else:
                check("create_event ok", False, str(ev))

            log("--- task attachment ---")
            tk = await call("create_task", subject=f"{TAG} task",
                            attachments=files["extra.md"])
            if isinstance(tk, dict):
                created.append(tk["entry_id"])
                check("task created with attachment",
                      [a["filename"] for a in tk["attachments"]] == ["extra.md"], str(tk))

            log("--- recurring meeting exceptions hidden ---")
            rid, raw = find_recurring_with_exceptions(ns)
            if rid:
                la = await call("list_attachments", entry_id=rid)
                check("no recurrence-exception entries listed",
                      all(a["filename"] != "Untitled.msg" or a["type"] != "outlook_item" for a in la)
                      and len(la) < raw, f"{len(la)} listed of {raw} raw")
            else:
                log("  SKIP: no recurring event with exceptions found")

    purge(ns, created, TAG)
    passed = sum(1 for _, ok in results if ok)
    log("=" * 60)
    log(f"Results: {passed}/{len(results)} passed")
    log("=" * 60)
    return passed == len(results)


if __name__ == "__main__":
    sys.exit(0 if asyncio.run(run()) else 1)
