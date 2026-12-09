#!/usr/bin/env python3
"""maildigest - turn exported Outlook mail into a short digest and action list.

Reads .mbox files, .eml files, or a folder of them. Groups by sender, marks
the messages that need an answer, and writes text, Markdown or JSON.
No account, no network, no API key.
"""

from __future__ import annotations

import argparse
import email
import email.policy
import glob
import html
import json
import mailbox
import os
import re
import sys
from dataclasses import dataclass
from datetime import datetime, timedelta, timezone
from email.header import decode_header, make_header
from email.utils import parseaddr, parsedate_to_datetime
from html.parser import HTMLParser
from typing import Dict, List, Optional, Sequence, Tuple

SUMMARY_CHARS = 300
DISPLAY_CHARS = 120

ACTION_WORDS = re.compile(
    r"\b(due|deadline|please|action|rsvp|submit|urgent|asap|"
    r"by (mon|tue|tues|wed|weds|thu|thur|thurs|fri|sat|sun)"
    r"(day|sday|nesday|rsday|urday)?)\b",
    re.IGNORECASE,
)


class UsageError(Exception):
    """A problem with the input, not a bug."""


@dataclass
class Message:
    date: Optional[datetime]
    sender: str
    address: str
    subject: str
    summary: str
    action: bool
    source: str


# --------------------------------------------------------------------------
# Text helpers
# --------------------------------------------------------------------------

def collapse(text: str) -> str:
    """Turn any text into one line with single spaces."""
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    lines = [re.sub(r"[ \t]+", " ", line).strip() for line in text.split("\n")]
    return " ".join(line for line in lines if line)


def shorten(text: str, limit: int = DISPLAY_CHARS) -> str:
    """Cut a line at a word boundary and add three dots."""
    text = collapse(text)
    if len(text) <= limit:
        return text
    cut = text[:limit].rsplit(" ", 1)[0] or text[:limit]
    return cut.rstrip(",.;:") + "..."


class _TextExtractor(HTMLParser):
    """Collect the visible text of an HTML mail body."""

    BLOCK = {
        "p", "div", "br", "li", "tr", "h1", "h2", "h3", "h4", "h5", "h6",
        "blockquote", "table", "section", "article", "header", "footer",
    }

    def __init__(self) -> None:
        super().__init__(convert_charrefs=True)
        self.parts: List[str] = []
        self.skip = 0

    def handle_starttag(self, tag: str, attrs) -> None:
        if tag in ("script", "style", "head"):
            self.skip += 1
        elif tag in self.BLOCK:
            self.parts.append("\n")

    def handle_endtag(self, tag: str) -> None:
        if tag in ("script", "style", "head"):
            if self.skip:
                self.skip -= 1
        elif tag in self.BLOCK:
            self.parts.append("\n")

    def handle_data(self, data: str) -> None:
        if not self.skip:
            self.parts.append(data)


def html_to_text(markup: str) -> str:
    """Strip tags, scripts and styles from an HTML body."""
    if not markup:
        return ""
    parser = _TextExtractor()
    try:
        parser.feed(markup)
        parser.close()
    except Exception:  # a broken tag must not stop the digest
        pass
    return collapse(html.unescape("".join(parser.parts)))


def decode_subject(raw: Optional[str]) -> str:
    """Decode an RFC 2047 subject such as =?utf-8?q?Caf=C3=A9?=."""
    if not raw:
        return "(no subject)"
    try:
        return collapse(str(make_header(decode_header(str(raw)))))
    except (UnicodeDecodeError, LookupError, ValueError):
        return collapse(str(raw))


# --------------------------------------------------------------------------
# Reading
# --------------------------------------------------------------------------

def _part_text(part) -> str:
    payload = part.get_payload(decode=True)
    if payload is None:
        raw = part.get_payload()
        return raw if isinstance(raw, str) else ""
    charset = part.get_content_charset() or "utf-8"
    try:
        return payload.decode(charset, errors="replace")
    except (LookupError, UnicodeDecodeError):
        return payload.decode("utf-8", errors="replace")


def body_text(msg) -> str:
    """Return the readable body: text/plain first, then stripped HTML."""
    plain: Optional[str] = None
    markup: Optional[str] = None
    if msg.is_multipart():
        for part in msg.walk():
            if part.is_multipart():
                continue
            disposition = str(part.get("Content-Disposition") or "").lower()
            if "attachment" in disposition:
                continue
            ctype = part.get_content_type()
            if ctype == "text/plain" and plain is None:
                plain = _part_text(part)
            elif ctype == "text/html" and markup is None:
                markup = _part_text(part)
    else:
        if msg.get_content_type() == "text/html":
            markup = _part_text(msg)
        else:
            plain = _part_text(msg)
    if plain and plain.strip():
        return collapse(plain)
    if markup:
        return html_to_text(markup)
    return ""


def message_date(msg, fallback: Optional[datetime] = None) -> Optional[datetime]:
    raw = msg.get("Date")
    if raw:
        try:
            dt = parsedate_to_datetime(str(raw))
        except (TypeError, ValueError, IndexError):
            dt = None
        if dt is not None:
            if dt.tzinfo is None:
                dt = dt.astimezone()
            return dt
    return fallback


def is_action(subject: str, body: str) -> bool:
    """True when a message asks for something."""
    text = (subject or "") + " " + (body or "")[:SUMMARY_CHARS]
    if "?" in text:
        return True
    return bool(ACTION_WORDS.search(text))


def _to_message(msg, source: str) -> Message:
    name, address = parseaddr(str(msg.get("From") or ""))
    name = collapse(str(make_header(decode_header(name)))) if name else ""
    address = address.strip()
    sender = "%s <%s>" % (name, address) if name and address else (address or name or "(unknown)")
    subject = decode_subject(msg.get("Subject"))
    body = body_text(msg)
    return Message(
        date=message_date(msg),
        sender=sender,
        address=(address or name or "unknown").lower(),
        subject=subject,
        summary=body[:SUMMARY_CHARS],
        action=is_action(subject, body),
        source=source,
    )


def _mbox_factory(fh):
    return email.message_from_binary_file(fh, policy=email.policy.default)


def read_messages(path: str) -> List[Message]:
    """Read a .mbox file, a .eml file, or a folder of them."""
    if not os.path.exists(path):
        raise UsageError("file or folder not found: %s" % path)
    messages: List[Message] = []
    if os.path.isdir(path):
        names = sorted(os.listdir(path))
        for name in names:
            full = os.path.join(path, name)
            if not os.path.isfile(full):
                continue
            ext = os.path.splitext(name)[1].lower()
            if ext in (".eml", ".mbox"):
                messages.extend(read_messages(full))
        return messages

    ext = os.path.splitext(path)[1].lower()
    if ext == ".eml":
        try:
            with open(path, "rb") as fh:
                msg = email.message_from_binary_file(fh, policy=email.policy.default)
        except OSError as exc:
            raise UsageError("cannot read %s: %s" % (path, exc))
        return [_to_message(msg, path)]

    try:
        box = mailbox.mbox(path, factory=_mbox_factory, create=False)
        try:
            for key in box.iterkeys():
                msg = box.get_message(key)
                if msg is not None:
                    messages.append(_to_message(msg, path))
        finally:
            box.close()
    except (OSError, mailbox.Error) as exc:
        raise UsageError("cannot read %s: %s" % (path, exc))
    return messages


# --------------------------------------------------------------------------
# Filtering and grouping
# --------------------------------------------------------------------------

def filter_messages(messages: Sequence[Message], days: int,
                    now: Optional[datetime] = None) -> List[Message]:
    """Keep the newest messages, and only those inside the day window."""
    now = now or datetime.now(timezone.utc)
    if days > 0:
        cutoff = now - timedelta(days=days)
        kept = []
        for msg in messages:
            if msg.date is None:
                kept.append(msg)
            elif msg.date >= cutoff:
                kept.append(msg)
        messages = kept
    return sorted(
        messages,
        key=lambda m: m.date or datetime.min.replace(tzinfo=timezone.utc),
        reverse=True,
    )


def group_by_sender(messages: Sequence[Message]) -> List[Tuple[str, List[Message]]]:
    """Group messages by address, newest group first."""
    groups: Dict[str, List[Message]] = {}
    for msg in messages:
        groups.setdefault(msg.address, []).append(msg)
    out = []
    for items in groups.values():
        items.sort(
            key=lambda m: m.date or datetime.min.replace(tzinfo=timezone.utc),
            reverse=True,
        )
        out.append((items[0].sender, items))
    out.sort(
        key=lambda pair: pair[1][0].date or datetime.min.replace(tzinfo=timezone.utc),
        reverse=True,
    )
    return out


# --------------------------------------------------------------------------
# Output
# --------------------------------------------------------------------------

def _window_label(days: int) -> str:
    if days <= 0:
        return "all mail"
    if days == 1:
        return "last 24 hours"
    return "last %d days" % days


def render_text(messages: Sequence[Message], days: int) -> str:
    total = len(messages)
    actions = sum(1 for m in messages if m.action)
    lines = [
        "MailDigest - %s - %d message%s, %d need%s action"
        % (_window_label(days), total, "" if total == 1 else "s",
           actions, "s" if actions == 1 else ""),
        "",
    ]
    if not messages:
        lines.append("No messages in this window.")
        return "\n".join(lines)

    for sender, items in group_by_sender(messages):
        lines.append("%s - %d message%s" % (sender, len(items), "" if len(items) == 1 else "s"))
        for msg in items:
            stamp = msg.date.strftime("%Y-%m-%d %H:%M") if msg.date else "no date"
            mark = "  [ACTION]" if msg.action else ""
            lines.append("  %s  %s%s" % (stamp, shorten(msg.subject, 70), mark))
            if msg.summary:
                lines.append("      %s" % shorten(msg.summary))
        lines.append("")
    return "\n".join(lines).rstrip() + "\n"


def render_md(messages: Sequence[Message], days: int) -> str:
    total = len(messages)
    actions = sum(1 for m in messages if m.action)
    out = [
        "# Mail digest",
        "",
        "%s. %d message%s, %d need%s action."
        % (_window_label(days).capitalize(), total, "" if total == 1 else "s",
           actions, "s" if actions == 1 else ""),
        "",
    ]
    if not messages:
        out.append("No messages in this window.")
        return "\n".join(out) + "\n"

    for sender, items in group_by_sender(messages):
        out.append("## %s" % sender)
        out.append("")
        out.append("| Date | Subject | Action | Summary |")
        out.append("|---|---|---|---|")
        for msg in items:
            stamp = msg.date.strftime("%Y-%m-%d %H:%M") if msg.date else "no date"
            subject = msg.subject.replace("|", "\\|")
            summary = shorten(msg.summary, 160).replace("|", "\\|")
            out.append("| %s | %s | %s | %s |"
                       % (stamp, subject, "yes" if msg.action else "", summary))
        out.append("")
    return "\n".join(out).rstrip() + "\n"


def as_json(messages: Sequence[Message]) -> str:
    rows = []
    for msg in messages:
        rows.append({
            "date": msg.date.isoformat() if msg.date else None,
            "sender": msg.sender,
            "address": msg.address,
            "subject": msg.subject,
            "summary": msg.summary,
            "action": msg.action,
            "source": msg.source,
        })
    return json.dumps(rows, indent=2, ensure_ascii=False)


# --------------------------------------------------------------------------
# CLI
# --------------------------------------------------------------------------

GETTING_STARTED = """MailDigest - exported Outlook mail into a short digest.

No mail file found in this folder. To make one:
  1. In Outlook, select the messages and drag them to a folder.
     Each message becomes a .eml file.
  2. Or use File > Export and choose .mbox.
  3. Then run: python3 maildigest.py inbox.mbox --days 7

Run python3 maildigest.py --help for all options."""


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(
        prog="maildigest",
        description="Turn exported Outlook mail into a short digest and action list.",
    )
    p.add_argument("path", nargs="?", help=".mbox file, .eml file, or a folder of them")
    p.add_argument("--days", type=int, default=7,
                   help="only mail from the last N days; 0 means all (default: 7)")
    p.add_argument("--limit", type=int, default=50,
                   help="maximum messages to show (default: 50)")
    p.add_argument("--md", metavar="PATH", help="also write a Markdown digest")
    p.add_argument("--json", action="store_true", help="print JSON instead of text")
    return p


def _default_path() -> Optional[str]:
    found = sorted(glob.glob("*.mbox") + glob.glob("*.eml"))
    if len(found) == 1:
        return found[0]
    if found:
        return "."
    return None


def _run(args: argparse.Namespace) -> int:
    if args.days < 0:
        raise UsageError("--days must be 0 or more")
    if args.limit < 1:
        raise UsageError("--limit must be 1 or more")

    path = args.path or _default_path()
    if path is None:
        print(GETTING_STARTED)
        return 0

    messages = read_messages(path)
    messages = filter_messages(messages, args.days)[: args.limit]

    if args.json:
        print(as_json(messages))
    else:
        sys.stdout.write(render_text(messages, args.days))

    if args.md:
        with open(args.md, "w", encoding="utf-8") as fh:
            fh.write(render_md(messages, args.days))
        print("wrote %s" % args.md)
    return 0


def main(argv: Optional[Sequence[str]] = None) -> int:
    args = build_parser().parse_args(argv)
    try:
        return _run(args)
    except UsageError as exc:
        print("error: %s" % exc, file=sys.stderr)
        return 2
    except OSError as exc:
        print("error: %s" % exc, file=sys.stderr)
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
