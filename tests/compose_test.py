"""
Outlook Desktop MCP - Compose / Attachment Helper Unit Tests
=============================================================
Pure-Python tests for utils/compose.py and utils/attachments.py. No COM or
running Outlook needed. The HTML fixtures mimic what Outlook's Word editor
produces for a new message (empty paragraphs + signature table) and for a
reply (empty paragraph + quoted thread header).
"""
import os
import sys
import tempfile

sys.path.insert(0, "src")

from outlook_desktop_mcp.utils.compose import (  # noqa: E402
    EMPTY_PARA,
    append_user_content,
    content_to_fragment,
    insert_user_content,
    prepare_html_fragment,
    remove_signature,
    replace_user_content,
    split_body,
    text_to_html,
    user_text_preview,
)
from outlook_desktop_mcp.utils.attachments import (  # noqa: E402
    candidate_paths,
    split_paths,
    to_wsl_path,
    unique_path,
)


def log(msg):
    print(msg, file=sys.stderr, flush=True)


HEAD = (
    "<html><head><style>p.MsoNormal{font-size:12.0pt;font-family:\"Aptos\";}"
    "</style></head><body lang=en-SE><div class=WordSection1>"
)
SIG = (
    "<table class=MsoNormalTable><tr><td><p class=MsoNormal>"
    "<a name=\"_MailAutoSig\"><img src=\"cid:image001.png@01\"></a></p></td>"
    "<td><p class=MsoNormal><span style='mso-bookmark:_MailAutoSig'><b>A. Person"
    "</b></span></p></td></tr></table>"
    "<p class=MsoNormal><span style='mso-bookmark:_MailAutoSig'>Dept</span></p>"
)
NEW_MSG = HEAD + EMPTY_PARA + EMPTY_PARA + SIG + EMPTY_PARA + "</div></body></html>"
REPLY = (
    HEAD + EMPTY_PARA
    + "<div style='border:none;border-top:solid #E1E1E1 1.0pt;padding:3.0pt 0cm 0cm 0cm'>"
    "<p class=MsoNormal><b>From:</b> Bob<br><b>Sent:</b> Monday</p></div>"
    + EMPTY_PARA + "<p class=MsoNormal>Original <b>text</b></p>"
    + "</div></body></html>"
)


def test_text_to_html_paragraph_per_line():
    out = text_to_html("Hi Ana,\n\nLine <1> & 2\nBye")
    assert out == (
        "<p class=MsoNormal>Hi Ana,</p>" + EMPTY_PARA
        + "<p class=MsoNormal>Line &lt;1&gt; &amp; 2</p>"
        + "<p class=MsoNormal>Bye</p>"
    ), out


def test_prepare_fragment_adds_class_and_strips_wrapper():
    out = prepare_html_fragment(
        "<html><body><p>One</p><p class=x>Two</p><ul><li>a</li></ul></body></html>")
    assert out == ("<p class=MsoNormal>One</p><p class=x>Two</p>"
                   "<ul><li class=MsoNormal>a</li></ul>"), out


def test_prepare_fragment_wraps_bare_text():
    assert prepare_html_fragment("Just <b>text</b>") == \
        "<p class=MsoNormal>Just <b>text</b></p>"


def test_insert_new_message_keeps_signature_below():
    out = insert_user_content(NEW_MSG, text_to_html("Hello"))
    head, content, tail = split_body(out)
    assert "Hello" in content, content
    assert tail.startswith("<table"), tail[:40]
    # exactly one blank line between text and signature
    assert out.index("Hello") < out.index("_MailAutoSig")
    assert content.endswith(EMPTY_PARA), content


def test_insert_reply_keeps_thread():
    out = insert_user_content(REPLY, content_to_fragment("Thanks!"))
    assert out.index("Thanks!") < out.index("From:</b> Bob")
    assert "Original <b>text</b>" in out


def test_replace_user_content_is_idempotent():
    once = insert_user_content(NEW_MSG, text_to_html("First"))
    twice = replace_user_content(once, text_to_html("Second"))
    assert "First" not in twice and "Second" in twice
    assert twice.count("_MailAutoSig") == NEW_MSG.count("_MailAutoSig")
    assert twice == insert_user_content(NEW_MSG, text_to_html("Second"))


def test_append_user_content():
    once = insert_user_content(NEW_MSG, text_to_html("First"))
    out = append_user_content(once, text_to_html("Second"))
    assert out.index("First") < out.index("Second") < out.index("_MailAutoSig")


def test_remove_signature_drops_all_signature_blocks():
    out = remove_signature(NEW_MSG)
    assert "_MailAutoSig" not in out and "A. Person" not in out
    assert out.startswith(HEAD) and out.endswith("</div></body></html>")


def test_split_without_wordsection_uses_body():
    html = "<html><body><p>Plain draft</p></body></html>"
    head, content, tail = split_body(html)
    assert content == "<p>Plain draft</p>" and tail == "</body></html>"


def test_user_text_preview():
    out = insert_user_content(NEW_MSG, text_to_html("Hello &amp; welcome"))
    assert user_text_preview(out) == "Hello &amp; welcome", user_text_preview(out)


def test_split_paths():
    assert split_paths("a.pdf; b.txt") == ["a.pdf", "b.txt"]
    assert split_paths(["a.pdf", " 'b c.txt' "]) == ["a.pdf", "b c.txt"]
    assert split_paths(None) == [] and split_paths("") == []


def test_candidate_paths_wsl():
    assert candidate_paths("/mnt/c/Users/x/f.pdf") == ["C:\\Users\\x\\f.pdf"]
    assert candidate_paths("/home/u/f.pdf", wsl_roots=[r"\\wsl.localhost\Ubuntu"]) == \
        [r"\\wsl.localhost\Ubuntu\home\u\f.pdf"]
    assert candidate_paths(r"C:\x\y.txt") == [r"C:\x\y.txt"]


def test_to_wsl_path():
    assert to_wsl_path(r"C:\Users\x\f.pdf") == "/mnt/c/Users/x/f.pdf"
    assert to_wsl_path(r"\\wsl.localhost\Ubuntu\home\u\f") == "/home/u/f"


def test_unique_path():
    with tempfile.TemporaryDirectory() as d:
        first = unique_path(d, "a.txt")
        open(first, "w").close()
        second = unique_path(d, "a.txt")
        assert os.path.basename(second) == "a (2).txt", second


def main():
    tests = [(n, f) for n, f in globals().items() if n.startswith("test_")]
    passed = 0
    for name, fn in tests:
        log(f"--- {name} ---")
        try:
            fn()
            passed += 1
            log("  PASS")
        except Exception as e:
            log(f"  FAIL: {type(e).__name__}: {e}")
    log("")
    log("=" * 60)
    log(f"Results: {passed}/{len(tests)} passed")
    log("=" * 60)
    sys.exit(0 if passed == len(tests) else 1)


if __name__ == "__main__":
    main()
