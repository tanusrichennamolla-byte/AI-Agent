"""
AI Email Organizer
------------------
Organizes and interprets email messages so users can quickly see what is
important and which tasks need attention.

Pipeline:  fetch -> clean -> classify -> prioritize -> extract tasks -> summarize -> dashboard

Modes
  python email_organizer.py --demo                 # built-in sample emails (no setup)
  python email_organizer.py --imap imap.gmail.com  # real inbox (see README notes below)
  Add --ai to use an LLM (Claude) for deeper analysis; falls back to the
  built-in rules automatically if no API key is set or a call fails.

Real inbox setup (Gmail example):
  1. Enable 2-step verification and create an "App password".
  2. export EMAIL_USER="you@gmail.com"  EMAIL_PASS="your-app-password"
  3. python email_organizer.py --imap imap.gmail.com --limit 30

Optional AI mode:
  pip install anthropic ; export ANTHROPIC_API_KEY="..."
"""

import argparse
import email
import html
import imaplib
import json
import os
import re
from collections import Counter
from dataclasses import dataclass, field
from email.header import decode_header, make_header
from email.utils import parseaddr

try:  # optional: load EMAIL_USER, EMAIL_PASS, ANTHROPIC_API_KEY from a .env file
    from dotenv import load_dotenv
    load_dotenv()
except ImportError:
    pass

# --------------------------------------------------------------------------
# Configuration (edit these to personalize the organizer)
# --------------------------------------------------------------------------
CATEGORIES = {
    "Work":       ["meeting", "project", "report", "deadline", "client", "review",
                   "agenda", "presentation", "team", "proposal", "approval"],
    "Finance":    ["invoice", "payment", "receipt", "bill", "bank", "transaction",
                   "statement", "refund", "salary"],
    "Promotions": ["sale", "discount", "offer", "% off", "deal", "coupon",
                   "limited time", "unsubscribe", "newsletter", "subscribe"],
    "Social":     ["liked", "commented", "followed", "tagged", "friend request",
                   "connection", "birthday"],
    "Security":   ["password", "verify", "login", "security alert", "two-factor",
                   "suspicious"],
}

URGENT_WORDS = ["urgent", "asap", "immediately", "important", "action required",
                "due today", "due tomorrow", "deadline", "final reminder", "overdue"]
VIP_SENDERS = ["boss@", "manager@", "ceo@", "hr@"]  # sender fragments you care about

ACTION_PATTERN = re.compile(
    r"\b(please|kindly|submit|send|review|approve|confirm|reply|respond|complete|"
    r"finish|attend|join|schedule|pay|update|prepare|upload|sign|call|share)\b",
    re.I,
)
DATE_PATTERN = re.compile(
    r"\b(today|tomorrow|tonight|monday|tuesday|wednesday|thursday|friday|saturday|"
    r"sunday|next week|end of (?:the )?(?:day|week|month)|eod|"
    r"\d{1,2}[/-]\d{1,2}(?:[/-]\d{2,4})?|"
    r"(?:jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*\.? \d{1,2})\b",
    re.I,
)
STOPWORDS = set("""a an the and or but if of to in on for with at by from is are was were be
been it this that these those as we you i they he she our your their will would can could
should please thanks thank hi hello dear regards""".split())


@dataclass
class Email:
    sender: str
    subject: str
    body: str
    category: str = "Other"
    priority: str = "Low"
    score: int = 0
    summary: str = ""
    tasks: list = field(default_factory=list)


# --------------------------------------------------------------------------
# 1. Fetching emails
# --------------------------------------------------------------------------
def _decode(value):
    return str(make_header(decode_header(value or "")))


def _html_to_text(raw):
    raw = re.sub(r"(?is)<(script|style).*?>.*?</\1>", " ", raw)
    raw = re.sub(r"(?s)<[^>]+>", " ", raw)
    return html.unescape(raw)


def _get_body(msg):
    plain, markup = "", ""
    parts = msg.walk() if msg.is_multipart() else [msg]
    for part in parts:
        ctype = part.get_content_type()
        if part.get_content_disposition() == "attachment":
            continue
        payload = part.get_payload(decode=True)
        if not payload:
            continue
        text = payload.decode(part.get_content_charset() or "utf-8", errors="replace")
        if ctype == "text/plain":
            plain += text
        elif ctype == "text/html":
            markup += text
    return plain or _html_to_text(markup)


def fetch_imap(host, user, password, limit=30):
    """Fetch the most recent `limit` emails from the inbox over IMAP (read-only)."""
    emails = []
    with imaplib.IMAP4_SSL(host) as imap:
        imap.login(user, password)
        imap.select("INBOX", readonly=True)
        _, data = imap.search(None, "ALL")
        for num in data[0].split()[-limit:][::-1]:
            _, msg_data = imap.fetch(num, "(RFC822)")
            msg = email.message_from_bytes(msg_data[0][1])
            sender = parseaddr(msg.get("From", ""))
            emails.append(Email(
                sender=f"{sender[0] or sender[1]} <{sender[1]}>",
                subject=_decode(msg.get("Subject", "(no subject)")),
                body=_get_body(msg),
            ))
    return emails


DEMO_EMAILS = [
    Email("Manager <manager@company.com>", "URGENT: Q3 report due tomorrow",
          "Hi team,\nPlease submit the Q3 sales report by tomorrow 5 PM. "
          "Also confirm if you can attend the review meeting on Friday.\n"
          "> previous quoted text that should be ignored\n-- \nRegards, Manager"),
    Email("ShopNow <deals@shopnow.com>", "Mega Sale: 50% off everything!",
          "Limited time offer! Get 50% off all items this weekend. Click to shop. "
          "Unsubscribe anytime."),
    Email("HDFC Bank <alerts@bank.com>", "Your credit card statement is ready",
          "Your statement for October is available. Please pay the minimum amount "
          "due by 15 Nov to avoid late fees."),
    Email("LinkedIn <notify@linkedin.com>", "Riya liked your post",
          "Riya and 3 others liked your post. You have a new connection request."),
    Email("Security <no-reply@accounts.com>", "Suspicious login attempt",
          "We noticed a login from a new device. Please verify it was you and "
          "update your password if not."),
]


# --------------------------------------------------------------------------
# 2. Cleaning
# --------------------------------------------------------------------------
def clean_text(text):
    lines = []
    for line in text.splitlines():
        if line.strip() == "--":          # signature delimiter: drop the rest
            break
        if line.lstrip().startswith(">"):  # quoted reply text
            continue
        lines.append(line)
    return re.sub(r"\s+", " ", " ".join(lines)).strip()


# --------------------------------------------------------------------------
# 3-6. Rule-based analysis
# --------------------------------------------------------------------------
def split_sentences(text):
    return [s.strip() for s in re.split(r"(?<=[.!?])\s+", text) if len(s.strip()) > 3]


def classify(mail):
    text = f"{mail.subject} {mail.body}".lower()
    scores = {cat: sum(text.count(k) for k in kws) for cat, kws in CATEGORIES.items()}
    best, hits = max(scores.items(), key=lambda kv: kv[1])
    return best if hits > 0 else "Other"


def prioritize(mail):
    text = f"{mail.subject} {mail.body}".lower()
    score = 0
    score += 3 * sum(w in text for w in URGENT_WORDS)
    score += 2 if DATE_PATTERN.search(text) else 0
    score += 2 if any(v in mail.sender.lower() for v in VIP_SENDERS) else 0
    score += 1 if ACTION_PATTERN.search(text) else 0
    score += 1 if "?" in text else 0
    if mail.category in ("Promotions", "Social"):
        score -= 3
    if mail.category == "Security":
        score += 3
    label = "High" if score >= 5 else "Medium" if score >= 2 else "Low"
    return label, score


def extract_tasks(mail):
    if mail.category in ("Promotions", "Social"):
        return []
    tasks = []
    for sentence in split_sentences(mail.body):
        if ACTION_PATTERN.search(sentence):
            due = DATE_PATTERN.search(sentence)
            tasks.append({"task": sentence, "due": due.group(0) if due else None})
    return tasks[:5]


def summarize(mail, max_sentences=2):
    sentences = split_sentences(mail.body)
    if len(sentences) <= max_sentences:
        return " ".join(sentences) or mail.subject
    words = [w for w in re.findall(r"[a-z']+", mail.body.lower()) if w not in STOPWORDS]
    freq = Counter(words)
    ranked = sorted(
        range(len(sentences)),
        key=lambda i: sum(freq[w] for w in re.findall(r"[a-z']+", sentences[i].lower()))
        / (len(sentences[i].split()) or 1),
        reverse=True,
    )[:max_sentences]
    return " ".join(sentences[i] for i in sorted(ranked))


# --------------------------------------------------------------------------
# Optional AI analysis (Claude)
# --------------------------------------------------------------------------
def analyze_with_llm(mail):
    """Returns dict with category, priority, summary, tasks - or None on failure."""
    try:
        import anthropic
        client = anthropic.Anthropic()  # reads ANTHROPIC_API_KEY
        prompt = (
            "Analyze this email. Reply with ONLY JSON, no markdown, using keys: "
            '"category" (Work|Finance|Promotions|Social|Security|Other), '
            '"priority" (High|Medium|Low), "summary" (max 2 sentences), '
            '"tasks" (list of {"task": str, "due": str|null}).\n\n'
            f"From: {mail.sender}\nSubject: {mail.subject}\n\n{mail.body[:4000]}"
        )
        resp = client.messages.create(
            model=os.getenv("CLAUDE_MODEL", "claude-sonnet-4-5"),
            max_tokens=600,
            messages=[{"role": "user", "content": prompt}],
        )
        raw = resp.content[0].text.strip()
        raw = re.sub(r"^```(?:json)?|```$", "", raw, flags=re.M).strip()
        return json.loads(raw)
    except Exception as err:  # missing package/key, network, bad JSON...
        print(f"  [AI fallback: {err.__class__.__name__}]")
        return None


def process(mail, use_ai=False):
    mail.body = clean_text(mail.body)
    mail.category = classify(mail)
    mail.priority, mail.score = prioritize(mail)
    mail.tasks = extract_tasks(mail)
    mail.summary = summarize(mail)
    if use_ai:
        result = analyze_with_llm(mail)
        if result:
            mail.category = result.get("category", mail.category)
            mail.priority = result.get("priority", mail.priority)
            mail.summary = result.get("summary", mail.summary)
            mail.tasks = result.get("tasks", mail.tasks)
    return mail


# --------------------------------------------------------------------------
# 7. Output: console + HTML dashboard
# --------------------------------------------------------------------------
PRIORITY_ORDER = {"High": 0, "Medium": 1, "Low": 2}


def print_report(emails):
    print("\n" + "=" * 72 + "\n  EMAIL DASHBOARD\n" + "=" * 72)
    for m in emails:
        print(f"\n[{m.priority.upper():6}] [{m.category}] {m.subject}")
        print(f"   From   : {m.sender}")
        print(f"   Summary: {m.summary}")
        for t in m.tasks:
            due = f" (due: {t['due']})" if t.get("due") else ""
            print(f"   TODO   : {t['task']}{due}")
    todo = sum(len(m.tasks) for m in emails)
    high = sum(m.priority == "High" for m in emails)
    print(f"\n{len(emails)} emails | {high} high priority | {todo} tasks found\n")


def write_dashboard(emails, path="dashboard.html"):
    colors = {"High": "#d93025", "Medium": "#f29900", "Low": "#5f6368"}
    cards = []
    for m in emails:
        tasks = "".join(
            f"<li>{html.escape(t['task'])}"
            + (f" <b>(due: {html.escape(t['due'])})</b>" if t.get("due") else "")
            + "</li>" for t in m.tasks
        )
        cards.append(f"""
        <div class="card" style="border-left-color:{colors.get(m.priority, '#999')}">
          <span class="tag" style="background:{colors.get(m.priority, '#999')}">{m.priority}</span>
          <span class="tag cat">{html.escape(m.category)}</span>
          <h3>{html.escape(m.subject)}</h3>
          <small>{html.escape(m.sender)}</small>
          <p>{html.escape(m.summary)}</p>
          {"<b>Tasks</b><ul>" + tasks + "</ul>" if tasks else ""}
        </div>""")
    page = f"""<!DOCTYPE html><html><head><meta charset="utf-8">
<title>Email Dashboard</title><style>
body{{font-family:system-ui,sans-serif;background:#f1f3f4;max-width:760px;margin:30px auto;padding:0 16px}}
.card{{background:#fff;border-left:6px solid;border-radius:8px;padding:14px 18px;margin:12px 0;box-shadow:0 1px 3px #0002}}
.tag{{color:#fff;font-size:12px;padding:2px 8px;border-radius:10px;margin-right:6px}}
.cat{{background:#1a73e8}} h3{{margin:8px 0 2px}} small{{color:#5f6368}}
</style></head><body><h1>Email Dashboard</h1>{''.join(cards)}</body></html>"""
    with open(path, "w", encoding="utf-8") as f:
        f.write(page)
    print(f"Dashboard saved to {path}")


# --------------------------------------------------------------------------
# Main
# --------------------------------------------------------------------------
def main():
    ap = argparse.ArgumentParser(description="AI Email Organizer")
    ap.add_argument("--demo", action="store_true", help="use built-in sample emails")
    ap.add_argument("--imap", metavar="HOST", help="IMAP host, e.g. imap.gmail.com")
    ap.add_argument("--limit", type=int, default=30, help="number of emails to fetch")
    ap.add_argument("--ai", action="store_true", help="use Claude for deeper analysis")
    ap.add_argument("--out", default="dashboard.html", help="HTML dashboard path")
    args = ap.parse_args()

    if args.imap:
        user, pwd = os.getenv("EMAIL_USER"), os.getenv("EMAIL_PASS")
        if not (user and pwd):
            ap.error("Set EMAIL_USER and EMAIL_PASS environment variables first.")
        emails = fetch_imap(args.imap, user, pwd, args.limit)
    else:
        emails = DEMO_EMAILS
        print("Running in demo mode (use --imap HOST for a real inbox).")

    emails = [process(m, use_ai=args.ai) for m in emails]
    emails.sort(key=lambda m: (PRIORITY_ORDER.get(m.priority, 3), -m.score))
    print_report(emails)
    write_dashboard(emails, args.out)


if __name__ == "__main__":
    main()