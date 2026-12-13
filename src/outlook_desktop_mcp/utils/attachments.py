"""Attachment helpers: file-path resolution and attachment metadata.

The server runs on Windows, but the calling agent often lives in WSL and
hands over POSIX paths. ``resolve_windows_path`` maps those onto paths the
Windows process can open:

* ``/mnt/c/Users/x/file.pdf``  -> ``C:\\Users\\x\\file.pdf``
* ``/home/x/file.pdf``          -> ``\\\\wsl.localhost\\<distro>\\home\\x\\file.pdf``
  (the first installed distro where the file exists)
* ``~`` is expanded on the Windows side.

``attachment_info`` describes an Outlook Attachment and flags the entries
Outlook keeps for its own use: calendar recurrence exceptions are stored as
hidden embedded "Untitled.msg" attachments on the series master, and inline
(signature/pasted) images are hidden or carry a Content-ID.
"""
from __future__ import annotations

import os
import re
from collections.abc import Iterable

# Attachment.Type (OlAttachmentType)
OL_BY_VALUE = 1
OL_BY_REFERENCE = 4
OL_EMBEDDED_ITEM = 5
OL_OLE = 6
ATTACHMENT_TYPE_NAMES = {
    OL_BY_VALUE: "file",
    OL_BY_REFERENCE: "link",
    OL_EMBEDDED_ITEM: "outlook_item",
    OL_OLE: "ole",
    7: "cloud_link",
}

_PT = "http://schemas.microsoft.com/mapi/proptag/"
PR_ATTACHMENT_HIDDEN = _PT + "0x7FFE000B"
PR_ATTACHMENT_FLAGS = _PT + "0x7FFD0003"
PR_ATTACH_CONTENT_ID = _PT + "0x3712001F"
PR_ATTACH_MIME_TAG = _PT + "0x370E001F"
AF_EXCEPTION = 0x2  # attachment is a recurrence exception

_WSL_ROOTS = (r"\\wsl.localhost", r"\\wsl$")


def split_paths(value) -> list[str]:
    """Accept a list or a ';'/newline separated string of paths."""
    if not value:
        return []
    if isinstance(value, str):
        parts = re.split(r"[;\n]", value)
    elif isinstance(value, Iterable):
        parts = []
        for v in value:
            parts.extend(split_paths(v) if isinstance(v, str) and (";" in v or "\n" in v) else [v])
    else:
        parts = [str(value)]
    out = []
    for p in parts:
        p = str(p).strip().strip('"').strip("'")
        if p:
            out.append(p)
    return out


def _registered_distros() -> list[str]:
    """WSL distro names from the registry, the default distro first."""
    try:
        import winreg
    except ImportError:
        return []
    names: list[str] = []
    try:
        key = winreg.OpenKey(winreg.HKEY_CURRENT_USER,
                             r"Software\Microsoft\Windows\CurrentVersion\Lxss")
    except OSError:
        return []
    try:
        default = winreg.QueryValueEx(key, "DefaultDistribution")[0]
    except OSError:
        default = ""
    i = 0
    while True:
        try:
            guid = winreg.EnumKey(key, i)
        except OSError:
            break
        i += 1
        try:
            with winreg.OpenKey(key, guid) as sub:
                name = winreg.QueryValueEx(sub, "DistributionName")[0]
        except OSError:
            continue
        if name.lower().startswith("docker-desktop"):
            continue  # never holds user files
        if guid == default:
            names.insert(0, name)
        else:
            names.append(name)
    return names


def _wsl_distros() -> list[str]:
    """UNC roots of the installed WSL distros (wsl.localhost/<name>)."""
    return [_WSL_ROOTS[0] + "\\" + n for n in _registered_distros()]


def candidate_paths(path: str, wsl_roots: list[str] | None = None) -> list[str]:
    """All Windows paths a caller-supplied path might mean, best first."""
    p = path.strip()
    if p.startswith("~"):
        p = os.path.expanduser(p)
    m = re.match(r"^/mnt/([a-zA-Z])(/.*)?$", p)
    if m:
        rest = (m.group(2) or "/").replace("/", "\\")
        return [f"{m.group(1).upper()}:{rest}"]
    if p.startswith("/"):
        roots = _wsl_distros() if wsl_roots is None else wsl_roots
        return [root + p.replace("/", "\\") for root in roots] or [p]
    return [p]


def resolve_windows_path(path: str, must_exist: bool = True,
                         want_dir: bool = False) -> str:
    """Map a caller path to a Windows path; raise FileNotFoundError if absent."""
    cands = candidate_paths(path)
    for c in cands:
        if want_dir and os.path.isdir(c):
            return c
        if not want_dir and os.path.isfile(c):
            return c
    if not must_exist:
        return cands[0]
    kind = "Directory" if want_dir else "File"
    tried = ", ".join(cands)
    raise FileNotFoundError(
        f"{kind} not found: '{path}' (tried: {tried}). Give an absolute path "
        "on the Windows machine running Outlook (e.g. C:\\Users\\me\\file.pdf) "
        "or a WSL path (/mnt/c/... or /home/...)."
    )


def to_wsl_path(win_path: str) -> str | None:
    """C:\\a\\b -> /mnt/c/a/b ; \\\\wsl.localhost\\Distro\\x -> /x."""
    m = re.match(r"^([a-zA-Z]):\\(.*)$", win_path)
    if m:
        return f"/mnt/{m.group(1).lower()}/" + m.group(2).replace("\\", "/")
    m = re.match(r"^\\\\wsl(?:\.localhost|\$)\\[^\\]+(\\.*)$", win_path, re.I)
    if m:
        return m.group(1).replace("\\", "/")
    return None


def _prop(att, tag, default=None):
    try:
        return att.PropertyAccessor.GetProperty(tag)
    except Exception:
        return default


def attachment_info(att, index: int) -> dict:
    """Describe one COM Attachment (index is its 1-based COM index)."""
    att_type = getattr(att, "Type", OL_BY_VALUE)
    hidden = bool(_prop(att, PR_ATTACHMENT_HIDDEN, False))
    flags = _prop(att, PR_ATTACHMENT_FLAGS, 0) or 0
    content_id = _prop(att, PR_ATTACH_CONTENT_ID, "") or ""
    try:
        size = att.Size
    except Exception:
        size = None
    info = {
        "index": index,
        "filename": att.FileName if att_type != OL_BY_REFERENCE else att.DisplayName,
        "display_name": att.DisplayName,
        "size": size,
        "type": ATTACHMENT_TYPE_NAMES.get(att_type, str(att_type)),
        "inline": bool(content_id) or hidden,
    }
    if att_type == OL_BY_REFERENCE:
        try:
            info["link"] = att.PathName
        except Exception:
            pass
    info["_recurrence_exception"] = bool(att_type == OL_EMBEDDED_ITEM and hidden
                                         and (flags & AF_EXCEPTION))
    info["_hidden"] = hidden
    return info


def list_attachment_infos(item, include_inline: bool = True) -> list[dict]:
    """Visible attachments of an item; Outlook-internal entries skipped."""
    out = []
    for i in range(1, item.Attachments.Count + 1):
        info = attachment_info(item.Attachments.Item(i), i)
        if info.pop("_recurrence_exception"):
            continue
        info.pop("_hidden")
        if info["inline"] and not include_inline:
            continue
        out.append(info)
    return out


def find_attachment(item, index: int = 0, filename: str = ""):
    """Return (COM index, info) for an attachment chosen by index or name."""
    infos = list_attachment_infos(item, include_inline=True)
    if filename:
        fl = filename.lower()
        exact = [i for i in infos if i["filename"].lower() == fl]
        partial = [i for i in infos if fl in i["filename"].lower()]
        hits = exact or partial
        if not hits:
            names = ", ".join(i["filename"] for i in infos) or "none"
            raise LookupError(f"No attachment matching '{filename}' (have: {names})")
        if len(hits) > 1 and not exact:
            names = ", ".join(i["filename"] for i in hits)
            raise LookupError(f"'{filename}' matches several attachments: {names}")
        return hits[0]["index"], hits[0]
    for i in infos:
        if i["index"] == index:
            return index, i
    valid = ", ".join(f"{i['index']}={i['filename']}" for i in infos) or "none"
    raise LookupError(f"No attachment with index {index} (valid: {valid})")


def unique_path(directory: str, name: str) -> str:
    """directory\\name, or name (2).ext etc. if that file exists."""
    base, ext = os.path.splitext(name)
    candidate = os.path.join(directory, name)
    n = 2
    while os.path.exists(candidate):
        candidate = os.path.join(directory, f"{base} ({n}){ext}")
        n += 1
    return candidate


def add_files(item, paths) -> list[dict]:
    """Attach files to an item; resolves every path before attaching any."""
    resolved = [resolve_windows_path(p) for p in split_paths(paths)]
    added = []
    for p in resolved:
        att = item.Attachments.Add(p, OL_BY_VALUE)
        added.append({"filename": att.FileName, "size": os.path.getsize(p), "source": p})
    return added


def remove_attachments(item, specs) -> list[str]:
    """Remove attachments by 1-based index (int/str digits) or filename."""
    if not specs:
        return []
    if isinstance(specs, (str, int)):
        specs = split_paths(str(specs))
    targets = []
    for s in specs:
        s = str(s).strip()
        if s.isdigit():
            idx, info = find_attachment(item, index=int(s))
        else:
            idx, info = find_attachment(item, filename=s)
        targets.append((idx, info["filename"]))
    removed = []
    # delete highest index first so remaining indices stay valid
    for idx, name in sorted(set(targets), reverse=True):
        item.Attachments.Remove(idx)
        removed.append(name)
    return removed
