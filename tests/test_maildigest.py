"""Tests for maildigest. Run: python3 -m unittest discover -s tests -v"""

import contextlib
import io
import json
import os
import sys
import tempfile
import unittest
from datetime import datetime, timedelta, timezone

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import maildigest  # noqa: E402


def eml(subject="Hello", body="Body text",
        sender="Alice Smith <alice@example.com>",
        date="Tue, 08 Dec 2026 09:10:00 +0000", html=False):
    ctype = "text/html" if html else "text/plain"
    return (
        "From: %s\n"
        "To: me@example.com\n"
        "Subject: %s\n"
        "Date: %s\n"
        "Content-Type: %s; charset=utf-8\n"
        "\n"
        "%s\n" % (sender, subject, date, ctype, body)
    )


def mbox(*messages):
    out = []
    for index, msg in enumerate(messages):
        out.append("From sender%d@example.com Mon Dec 07 09:00:00 2026\n" % index)
        out.append(msg)
        out.append("\n")
    return "".join(out)


class TestTextHelpers(unittest.TestCase):
    def test_decode_subject_encoded(self):
        raw = "=?utf-8?q?Caf=C3=A9_meeting?="
        self.assertEqual(maildigest.decode_subject(raw), "Caf\u00e9 meeting")

    def test_decode_subject_plain(self):
        self.assertEqual(maildigest.decode_subject("Lab report"), "Lab report")

    def test_decode_subject_missing(self):
        self.assertEqual(maildigest.decode_subject(None), "(no subject)")

    def test_html_to_text(self):
        markup = "<html><body><p>Hello <b>world</b></p><p>Second line</p></body></html>"
        self.assertEqual(maildigest.html_to_text(markup), "Hello world Second line")

    def test_html_skips_script_and_style(self):
        markup = "<style>p{color:red}</style><p>Keep</p><script>alert(1)</script>"
        self.assertEqual(maildigest.html_to_text(markup), "Keep")

    def test_html_unescapes_entities(self):
        self.assertEqual(maildigest.html_to_text("<p>Tom &amp; Jerry</p>"), "Tom & Jerry")

    def test_collapse(self):
        self.assertEqual(maildigest.collapse("a  b\n\n c\t d "), "a b c d")

    def test_shorten_keeps_short_text(self):
        self.assertEqual(maildigest.shorten("short line"), "short line")

    def test_shorten_cuts_at_word(self):
        out = maildigest.shorten("one two three four five", limit=10)
        self.assertTrue(out.endswith("..."))
        self.assertLessEqual(len(out), 13)


class TestAction(unittest.TestCase):
    def test_question_mark_is_action(self):
        self.assertTrue(maildigest.is_action("Can you review this?", ""))

    def test_due_word_is_action(self):
        self.assertTrue(maildigest.is_action("Report", "The deadline is Friday."))

    def test_please_is_action(self):
        self.assertTrue(maildigest.is_action("Notes", "Please send the file."))

    def test_by_weekday_is_action(self):
        self.assertTrue(maildigest.is_action("Plan", "Can we meet by Friday"))

    def test_plain_news_is_not_action(self):
        self.assertFalse(maildigest.is_action("Weekly newsletter", "Here is the news."))


class TestReading(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)

    def write(self, name, text):
        path = os.path.join(self.tmp.name, name)
        with open(path, "w", encoding="utf-8") as fh:
            fh.write(text)
        return path

    def test_read_eml(self):
        path = self.write("one.eml", eml(subject="Lab report question",
                                         body="Can you send the draft by Friday?"))
        messages = maildigest.read_messages(path)
        self.assertEqual(len(messages), 1)
        self.assertEqual(messages[0].subject, "Lab report question")
        self.assertEqual(messages[0].address, "alice@example.com")
        self.assertTrue(messages[0].action)

    def test_read_eml_html_body(self):
        path = self.write("two.eml", eml(body="<p>Hello <b>there</b></p>", html=True))
        messages = maildigest.read_messages(path)
        self.assertEqual(messages[0].summary, "Hello there")

    def test_read_mbox(self):
        path = self.write("inbox.mbox", mbox(
            eml(subject="First", body="One"),
            eml(subject="Second", body="Two"),
        ))
        messages = maildigest.read_messages(path)
        self.assertEqual(len(messages), 2)
        self.assertEqual({m.subject for m in messages}, {"First", "Second"})

    def test_read_folder(self):
        folder = os.path.join(self.tmp.name, "mail")
        os.makedirs(folder)
        for index in range(2):
            with open(os.path.join(folder, "m%d.eml" % index), "w", encoding="utf-8") as fh:
                fh.write(eml(subject="Message %d" % index))
        messages = maildigest.read_messages(folder)
        self.assertEqual(len(messages), 2)

    def test_read_missing_file(self):
        with self.assertRaises(maildigest.UsageError):
            maildigest.read_messages(os.path.join(self.tmp.name, "nope.mbox"))

    def test_summary_is_capped(self):
        path = self.write("long.eml", eml(body="word " * 200))
        messages = maildigest.read_messages(path)
        self.assertLessEqual(len(messages[0].summary), maildigest.SUMMARY_CHARS)


class TestFilterAndGroup(unittest.TestCase):
    def make(self, subject, days_ago, address="alice@example.com"):
        return maildigest.Message(
            date=datetime.now(timezone.utc) - timedelta(days=days_ago),
            sender="Alice <%s>" % address,
            address=address,
            subject=subject,
            summary="",
            action=False,
            source="test",
        )

    def test_filter_days(self):
        messages = [self.make("new", 1), self.make("old", 30)]
        kept = maildigest.filter_messages(messages, 7)
        self.assertEqual([m.subject for m in kept], ["new"])

    def test_filter_zero_keeps_all(self):
        messages = [self.make("new", 1), self.make("old", 300)]
        self.assertEqual(len(maildigest.filter_messages(messages, 0)), 2)

    def test_filter_sorts_newest_first(self):
        messages = [self.make("older", 3), self.make("newer", 1)]
        kept = maildigest.filter_messages(messages, 7)
        self.assertEqual([m.subject for m in kept], ["newer", "older"])

    def test_group_by_sender(self):
        messages = [
            self.make("a1", 1, "a@x.com"),
            self.make("b1", 2, "b@x.com"),
            self.make("a2", 3, "a@x.com"),
        ]
        groups = maildigest.group_by_sender(messages)
        self.assertEqual(len(groups), 2)
        self.assertEqual(len(groups[0][1]), 2)
        self.assertEqual(groups[0][1][0].subject, "a1")


class TestOutput(unittest.TestCase):
    def setUp(self):
        self.messages = [
            maildigest.Message(
                date=datetime(2026, 12, 8, 9, 10, tzinfo=timezone.utc),
                sender="Alice Smith <alice@example.com>",
                address="alice@example.com",
                subject="Lab report question",
                summary="Can you send the draft by Friday?",
                action=True,
                source="test",
            ),
            maildigest.Message(
                date=datetime(2026, 12, 7, 8, 0, tzinfo=timezone.utc),
                sender="Bob <bob@example.com>",
                address="bob@example.com",
                subject="Weekly notes",
                summary="Nothing to do this week.",
                action=False,
                source="test",
            ),
        ]

    def test_render_text_marks_action(self):
        out = maildigest.render_text(self.messages, 7)
        self.assertIn("2 messages, 1 needs action", out)
        self.assertIn("[ACTION]", out)
        self.assertIn("Lab report question", out)

    def test_render_text_empty(self):
        self.assertIn("No messages", maildigest.render_text([], 7))

    def test_render_md(self):
        out = maildigest.render_md(self.messages, 7)
        self.assertTrue(out.startswith("# Mail digest"))
        self.assertIn("| Date | Subject | Action | Summary |", out)
        self.assertIn("| yes |", out)

    def test_json(self):
        rows = json.loads(maildigest.as_json(self.messages))
        self.assertEqual(len(rows), 2)
        self.assertEqual(rows[0]["subject"], "Lab report question")
        self.assertTrue(rows[0]["action"])


class TestCli(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.old = os.getcwd()
        os.chdir(self.tmp.name)
        self.addCleanup(os.chdir, self.old)

    def write(self, name, text):
        with open(name, "w", encoding="utf-8") as fh:
            fh.write(text)
        return name

    def run_main(self, argv):
        out = io.StringIO()
        err = io.StringIO()
        with contextlib.redirect_stdout(out), contextlib.redirect_stderr(err):
            code = maildigest.main(argv)
        return code, out.getvalue(), err.getvalue()

    def test_cli_json(self):
        self.write("inbox.mbox", mbox(eml(subject="Hi", body="Hello")))
        code, out, _ = self.run_main(["inbox.mbox", "--days", "0", "--json"])
        self.assertEqual(code, 0)
        rows = json.loads(out)
        self.assertEqual(rows[0]["subject"], "Hi")

    def test_cli_text(self):
        self.write("inbox.mbox", mbox(eml(subject="Hi", body="Hello")))
        code, out, _ = self.run_main(["inbox.mbox", "--days", "0"])
        self.assertEqual(code, 0)
        self.assertIn("MailDigest", out)

    def test_cli_md_writes_file(self):
        self.write("inbox.mbox", mbox(eml(subject="Hi", body="Hello")))
        code, _, _ = self.run_main(["inbox.mbox", "--days", "0", "--md", "digest.md"])
        self.assertEqual(code, 0)
        with open("digest.md", encoding="utf-8") as fh:
            self.assertIn("# Mail digest", fh.read())

    def test_cli_limit(self):
        self.write("inbox.mbox", mbox(
            eml(subject="One"), eml(subject="Two"), eml(subject="Three")))
        code, out, _ = self.run_main(["inbox.mbox", "--days", "0", "--limit", "2", "--json"])
        self.assertEqual(code, 0)
        self.assertEqual(len(json.loads(out)), 2)

    def test_cli_missing_file_exits_2(self):
        code, _, err = self.run_main(["nope.mbox"])
        self.assertEqual(code, 2)
        self.assertIn("error:", err)

    def test_cli_bad_days_exits_2(self):
        self.write("inbox.mbox", mbox(eml()))
        code, _, err = self.run_main(["inbox.mbox", "--days", "-1"])
        self.assertEqual(code, 2)
        self.assertIn("--days", err)

    def test_no_args_prints_help_text(self):
        code, out, _ = self.run_main([])
        self.assertEqual(code, 0)
        self.assertIn("MailDigest", out)
        self.assertIn("Outlook", out)

    def test_no_args_uses_local_mbox(self):
        self.write("inbox.mbox", mbox(eml(subject="Local")))
        code, out, _ = self.run_main(["--days", "0"])
        self.assertEqual(code, 0)
        self.assertIn("Local", out)

    def test_help_exits_zero(self):
        with self.assertRaises(SystemExit) as cm:
            maildigest.main(["--help"])
        self.assertEqual(cm.exception.code, 0)


if __name__ == "__main__":
    unittest.main()
