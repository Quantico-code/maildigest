# maildigest

Turn exported Outlook mail into a short digest and action list. One file, no
account, no API key.

Outlook is good at showing one message. It is bad at showing the week. If you
want to read your mail without signing in to another service, you export it.
Then you have a folder of `.eml` files or one `.mbox` file, and no easy way to
see what needs an answer. This tool reads the export, groups it by sender,
marks the messages that ask for something, and prints a page you can read in a
minute.

## Contents

- [The problem](#the-problem)
- [Requirements](#requirements)
- [Install](#install)
- [The macOS app](#the-macos-app)
- [Quick start](#quick-start)
- [Examples](#examples)
- [Options](#options)
- [How it works](#how-it-works)
- [Limits](#limits)
- [Troubleshooting](#troubleshooting)
- [Tests](#tests)
- [Project layout](#project-layout)
- [Licence](#licence)
- [Credits](#credits)

## The problem

A university mailbox holds three kinds of mail: work you must do, work someone
else must do, and noise. The first kind is the one you miss. Search helps only
when you already know what you are looking for.

An export is the one copy of your mail that no service can change or read. The
cost is that an export is hard to read: one file per message, long headers,
HTML bodies, and no order. This tool turns the export back into a list you can
scan. It runs on the file, so nothing leaves the machine.

## Requirements

- Python 3.9 or newer. No packages to install.
- An export from Outlook: one `.mbox` file, or a folder of `.eml` files.
- macOS for the `.app` bundle. The tool itself also runs on Linux and Windows.

## Install

**1. Clone and run:**

```bash
git clone https://github.com/Quantico-code/maildigest
cd maildigest
python3 maildigest.py examples/inbox.mbox --days 0
```

**2. One file, no install:**

```bash
curl -fsSL https://raw.githubusercontent.com/Quantico-code/maildigest/main/maildigest.py -o maildigest.py
python3 maildigest.py inbox.mbox
```

**3. Install as a command:**

```bash
pipx install git+https://github.com/Quantico-code/maildigest
maildigest inbox.mbox
```

## The macOS app

```bash
./make-app.sh
open MailDigest.app
```

`make-app.sh` builds `MailDigest.app` in this folder. It uses
`assets/icon.png` for the icon and writes a small `run.command` that runs the
tool in this folder. Double-click the app and Terminal opens with the digest.
Drag the app to `/Applications` to keep it. If you move the folder, run
`./make-app.sh` again so the app points at the new path.

The app runs `maildigest` with no arguments. With no arguments the tool looks
for `*.mbox` or `*.eml` in the folder. If it finds none, it prints how to
export from Outlook.

## Quick start

```bash
python3 maildigest.py examples/inbox.mbox --days 0
```

That prints the digest for the sample mailbox. For your own mail:

```bash
python3 maildigest.py ~/Desktop/inbox.mbox --days 7
```

## Examples

**The sample mailbox:**

```
$ python3 maildigest.py examples/inbox.mbox --days 0
MailDigest - all mail - 3 messages, 1 needs action

Alice Smith <alice@uni.example> - 2 messages
  2026-12-09 08:05  Re: Lab report question
      Thanks, that works for me. See you in the lab.
  2026-12-08 09:10  Lab report question  [ACTION]
      Hi Lucas, Can you send the draft of the lab report by Friday? I want to check the method section before we submit...

Bob Jones <bob@uni.example> - 1 message
  2026-12-08 16:40  Reading list for week 10
      Here are the two papers we talked about. No rush, read them before the seminar on Monday.
```

**Last seven days only:**

```bash
python3 maildigest.py inbox.mbox --days 7
```

**A folder of .eml files:**

```bash
python3 maildigest.py ~/Desktop/Outlook-export
```

**Write a Markdown digest:**

```bash
python3 maildigest.py inbox.mbox --md digest.md
```

The file starts like this:

```markdown
# Mail digest

All mail. 3 messages, 1 needs action.

## Alice Smith <alice@uni.example>

| Date | Subject | Action | Summary |
|---|---|---|---|
| 2026-12-09 08:05 | Re: Lab report question |  | Thanks, that works for me. See you in the lab. |
| 2026-12-08 09:10 | Lab report question | yes | Hi Lucas, Can you send the draft of the lab report by Friday? I want to check the method section before we submit. Thanks, Alice |
```

**JSON, for a script:**

```bash
python3 maildigest.py inbox.mbox --json
```

```json
[
  {
    "date": "2026-12-09T08:05:00+00:00",
    "sender": "Alice Smith <alice@uni.example>",
    "address": "alice@uni.example",
    "subject": "Re: Lab report question",
    "summary": "Thanks, that works for me. See you in the lab.",
    "action": false,
    "source": "examples/inbox.mbox"
  }
]
```

## Options

| Flag | Default | Meaning |
|---|---|---|
| `path` | `*.mbox` or `*.eml` here | `.mbox` file, `.eml` file, or a folder |
| `--days N` | `7` | only mail from the last N days; `0` means all |
| `--limit N` | `50` | maximum messages to show |
| `--md PATH` | off | also write a Markdown digest |
| `--json` | off | print JSON instead of text |

## How it works

1. The path is read as a folder, an `.mbox` file, or one `.eml` file. A folder
   is read in name order.
2. Each message is parsed with the standard `email` package and the modern
   header policy, so encoded subjects and names arrive as text.
3. The body is the first `text/plain` part. If there is none, the first
   `text/html` part is stripped with `html.parser`, and script and style
   blocks are dropped.
4. The body is collapsed to one line and the first 300 characters are kept.
5. A message is an action when the subject or the body has a question mark, or
   a word from a short list: `due`, `deadline`, `please`, `action`, `rsvp`,
   `submit`, `urgent`, `asap`, or `by <weekday>`.
6. Messages are filtered by date, sorted newest first, and grouped by sender
   address. Groups are sorted by their newest message.
7. The text, Markdown or JSON writer prints the result.

## Limits

- It does not connect to Outlook, Exchange or IMAP. It reads an export.
- It does not open attachments, and it groups by sender, not by
  conversation. A reply and its parent are two rows.
- The action test is a word list plus a question mark. A newsletter that asks
  "Ready for summer?" is marked as an action.
- It reads `.mbox` and `.eml`. Outlook for Mac can also export `.olm`, which
  is a different format. This tool does not read `.olm`.

## Troubleshooting

**The digest is empty.** The default window is seven days. Use `--days 0` to
see the whole file. A message with no `Date` header is always kept.

**`error: cannot read ...`** The path is wrong, or the file is not an mbox
file. An `.olm` export is a folder of databases, not an mbox. Export again and
choose `.mbox`, or drag single messages out as `.eml`.

**Every message is an action.** Question marks in footers and signatures count.
That is the cost of a simple rule. Read the `[ACTION]` marks as hints, not
orders.

**The app opens the wrong folder.** The app stores the full path at build time.
Run `./make-app.sh` again after you move the folder.

## Tests

```bash
python3 -m unittest discover -s tests -v
```

37 tests. No network needed. The fixtures are built in the test file, so there
is nothing to download.

## Project layout

```
maildigest/
  maildigest.py              the whole tool
  examples/inbox.mbox        three sample messages
  tests/test_maildigest.py   37 tests
  assets/icon.png            app icon
  make-app.sh                builds MailDigest.app
  README.md
  LICENSE
  pyproject.toml
```

## Licence

The No-Selling Licence v1.0. Copyright (c) 2026 Quanti. Founded by Lucas Owen.
Free to use, not free to sell. See `LICENSE`.
Commercial use needs a written licence and the credit terms in section 4.

## Credits

- Python standard library only. No runtime dependencies.
- Microsoft Outlook and Microsoft Teams are trademarks of Microsoft
  Corporation. This tool is not affiliated with Microsoft.
- The mbox format is described in RFC 4155. Encoded mail headers are described
  in RFC 2047.
