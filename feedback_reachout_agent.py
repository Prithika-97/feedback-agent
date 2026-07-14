#!/usr/bin/env python3

from __future__ import annotations
import argparse, csv, json, re, time
from datetime import datetime, timedelta
from email.message import EmailMessage
from pathlib import Path

import pandas as pd
from playwright.sync_api import sync_playwright

VERSION = "v5-match-mode-2026-07"

try:
    from dotenv import load_dotenv
    load_dotenv()
except ImportError:
    pass

CONFIG = {
    "metabase_base": "https://metabase.interviewkickstart.com",
    "metabase_card_id": 600,
    "uplevel_base": "https://uplevel.interviewkickstart.com",

    "sheet_path": "Agentic AI 2.0 ratings.xlsx",
    "session_file": "ik_session.json",
    "out_dir": "reachout_out",

    "rating_threshold": 4.0,

    "mb_date_param": "date",
    "mb_instructor_param": "instructor",
    "instructor_id_mode": "first_token",   # "first_token" | "full"

    "col_rating": "overall_average",
    "col_student_url": "student_url",
    "col_student": "Name",

    "uplevel_contact_label": "CONTACT INFORMATION",
    "uplevel_email_regex": r"[\w.\-+]+@[\w.\-]+\.\w+",

    "sender_email": os.environ.get("IK_SENDER_EMAIL", ""),
    "smtp_host": "smtp.gmail.com",
    "smtp_port": 587,
    "smtp_user": os.environ.get("IK_SMTP_USER", ""),
    "smtp_pass": os.environ.get("IK_SMTP_PASS", ""),

    "browser_channel": "chrome",   # "" for Playwright's own Chromium, "msedge" for Edge
    "headless": False,
}

SUBJECT_TMPL = "How Was Your {class_name}? Help Us Improve Your Learning Experience! Interview Kickstart"
BODY_TMPL = """Hey learner,

We noticed that your experience in the recent live class on {class_name} on {date}, didn't quite meet your expectations. We truly value your feedback and want to ensure that you have the best possible learning experience with us.

To help us improve, we'd appreciate it if you could share more details about what didn't work well for you. Specifically, we're interested in understanding:

- Was the session easy to follow, with clear explanations and a logical flow?
- Were real-world examples and hands-on demos used effectively to connect theory to practice and keep the session engaging?
- Did the instructor handle questions well, and were there any technical issues that affected the learning experience?

Feel free to share your feedback in your own words. Your insights will go a long way in helping us refine and enhance the learning experience for everyone.

Your input will help our teaching team make necessary improvements to upcoming sessions and enhance the overall experience for everyone.
"""

SECTION_HEADERS = {"IND", "US", "SWEs", "EMs", "PMs/TPMs", "Agentic 2.0", "Agentic AI",
                   "Agentic 2.0 - IND", "Agentic AI - IND"}


def parse_instructor_name(title):
    if not isinstance(title, str):
        return None
    m = re.search(r"\b(?:with|by)\s+([A-Za-z][A-Za-z .'\-]+)", title)
    if not m:
        return None
    name = re.split(r"[-:(]| Part | Reclass| Follow", m.group(1).strip())[0].strip()
    return name or None


def instructor_id_from_cell(val):
    if not isinstance(val, str) or "v1:" not in val:
        return None
    toks = [t for t in val.split() if t.startswith("v1:")]
    if not toks:
        return None
    return val.strip() if CONFIG["instructor_id_mode"] == "full" else toks[0]


def classes_for_date(sheet_path, tab):
    df = pd.read_excel(sheet_path, sheet_name=tab)
    cols = {str(c).strip().lower(): c for c in df.columns}
    title_col = cols.get("class") or cols.get("class name") or df.columns[0]
    instr_col = cols.get("instructor")
    out = []
    for _, row in df.iterrows():
        title = row.get(title_col)
        if not isinstance(title, str) or not title.strip() or title.strip() in SECTION_HEADERS:
            continue
        iid = instructor_id_from_cell(row.get(instr_col)) if instr_col is not None else None
        name = parse_instructor_name(title)
        if not (iid or name):
            continue
        out.append({"class": title.strip(), "instructor": name or "", "instructor_id": iid})
    return out


def list_tabs(sheet_path):
    return pd.ExcelFile(sheet_path).sheet_names


def date_candidates(sunday_str):
    d = datetime.strptime(sunday_str, "%Y-%m-%d").date()
    return [d.isoformat(), (d - timedelta(days=1)).isoformat()]


def _launch(pw, headless):
    kw = {"headless": headless}
    if CONFIG["browser_channel"]:
        kw["channel"] = CONFIG["browser_channel"]
    return pw.chromium.launch(**kw)


def new_context(pw):
    browser = _launch(pw, CONFIG["headless"])
    kw = {"storage_state": CONFIG["session_file"]} if Path(CONFIG["session_file"]).exists() else {}
    return browser, browser.new_context(**kw)


def do_login():
    with sync_playwright() as pw:
        browser = _launch(pw, False)
        ctx = browser.new_context()
        page = ctx.new_page()
        page.goto(CONFIG["metabase_base"])
        input(">>> Log in to METABASE, wait until you see its home page, then press Enter... ")
        page.goto(CONFIG["uplevel_base"])
        input(">>> Log in to UPLEVEL, wait until it loads, then press Enter... ")
        ctx.storage_state(path=CONFIG["session_file"])
        print(f"Saved session -> {CONFIG['session_file']}")
        browser.close()


_CARD = {}


def mb_session_token(ctx):
    for c in ctx.cookies():
        if "session" in c["name"].lower() and "metabase" in (c.get("domain") or "").lower():
            return c["value"]
    return None


def mb_api(ctx, page, path, method="GET", body=None):
    token = mb_session_token(ctx)
    headers = {"Content-Type": "application/json"}
    if token:
        headers["X-Metabase-Session"] = token
    url = CONFIG["metabase_base"] + path
    try:
        r = (ctx.request.get(url, headers=headers) if method == "GET"
             else ctx.request.post(url, headers=headers, data=body))
        if r.status in (200, 202):
            return r.status, r.text()
    except Exception:
        pass
    if not page.url.startswith(CONFIG["metabase_base"]):
        page.goto(CONFIG["metabase_base"] + "/", wait_until="domcontentloaded")
    res = page.evaluate(
        """async ({path, method, body}) => {
            const r = await fetch(path, {method, headers: {'Content-Type': 'application/json'},
                body: body ? JSON.stringify(body) : undefined, credentials: 'include'});
            return {status: r.status, text: await r.text()};
        }""",
        {"path": path, "method": method, "body": body},
    )
    return res["status"], res["text"]


def mb_card(ctx, page):
    if "card" in _CARD:
        return _CARD["card"]
    status, text = mb_api(ctx, page, f"/api/card/{CONFIG['metabase_card_id']}")
    _CARD["card"] = json.loads(text) if status == 200 else None
    return _CARD["card"]


def _find_tag(tags, want):
    for name, t in tags.items():
        if name.lower() == want:
            return name, t
    return None, None


def norm_class(s):
    if not isinstance(s, str):
        return ""
    return " ".join(re.sub(r"[^a-z0-9]+", " ", s.lower()).split())


def match_classes(sheet_classes, mb_by_class):
    mb_norm = {norm_class(name): name for name in mb_by_class}
    matched, unmatched = [], []
    for sc in sheet_classes:
        key = norm_class(sc["class"])
        if key in mb_norm:
            mbname = mb_norm[key]
            matched.append((sc["class"], mbname, mb_by_class[mbname]))
        else:
            unmatched.append(sc["class"])
    return matched, unmatched


_LAST = {}


def metabase_rows(ctx, page, date_str, instructor_name):
    card = mb_card(ctx, page)
    if card is None:
        _LAST.update(status="no-card", body=""); return []
    dq = card["dataset_query"]
    tags = dq.get("native", {}).get("template-tags", {})
    params = []
    dn, _ = _find_tag(tags, CONFIG["mb_date_param"].lower())
    if dn:
        params.append({"type": "date/single",
                       "target": ["variable", ["template-tag", dn]], "value": date_str})
    inn, _ = _find_tag(tags, CONFIG["mb_instructor_param"].lower())
    if inn and instructor_name:
        params.append({"type": "category",
                       "target": ["variable", ["template-tag", inn]], "value": instructor_name})
    status, text = mb_api(ctx, page, f"/api/card/{CONFIG['metabase_card_id']}/query",
                          "POST", {"parameters": params})
    _LAST.update(status=status, body=(text[:400] if isinstance(text, str) else ""))
    if status not in (200, 202):
        return []
    data = json.loads(text).get("data", {})
    cols = [c.get("name") for c in data.get("cols", [])]
    rows = []
    for arr in data.get("rows", []):
        rows.append({cols[i]: arr[i] for i in range(min(len(cols), len(arr)))})
    return rows


def low_raters(rows):
    thr = CONFIG["rating_threshold"]
    out = []
    for r in rows:
        try:
            if float(str(r.get(CONFIG["col_rating"])).strip()) <= thr:
                out.append(r)
        except (TypeError, ValueError):
            continue
    return out


def unlock_email(page, student_url):
    url = student_url if student_url.startswith("http") else CONFIG["uplevel_base"] + student_url
    page.goto(url, wait_until="domcontentloaded")

    def read_email():
        m = re.search(CONFIG["uplevel_email_regex"], page.inner_text("body"))
        return m.group(0) if m else None

    try:
        page.wait_for_selector(f"text={CONFIG['uplevel_contact_label']}", timeout=15000)
    except Exception:
        page.wait_for_timeout(2000)
    if (email := read_email()):
        return email
    try:
        label = page.get_by_text(CONFIG["uplevel_contact_label"], exact=False).first
        label.scroll_into_view_if_needed(timeout=5000)
        panel = label.locator("xpath=ancestor::*[.//*[contains(text(),'@')]][1]")
        icons = panel.locator("button, [role='button'], svg, i")
        for i in range(min(icons.count(), 8)):
            try:
                icons.nth(i).click(timeout=1200)
                page.wait_for_timeout(500)
                if (email := read_email()):
                    return email
            except Exception:
                continue
    except Exception:
        pass
    return read_email()


def render(class_name, date_str):
    return (SUBJECT_TMPL.format(class_name=class_name),
            BODY_TMPL.format(class_name=class_name, date=date_str))


def write_eml(out_dir, class_name, date_str, bcc_list):
    subject, body = render(class_name, date_str)
    msg = EmailMessage()
    msg["From"] = CONFIG["sender_email"]
    msg["Bcc"] = ", ".join(bcc_list)
    msg["Subject"] = subject
    msg.set_content(body)
    safe = re.sub(r"[^A-Za-z0-9]+", "_", class_name)[:60]
    path = Path(out_dir) / f"{date_str}__{safe}.eml"
    path.write_bytes(bytes(msg))
    return path, msg


def smtp_send(msg):
    import smtplib
    with smtplib.SMTP(CONFIG["smtp_host"], CONFIG["smtp_port"]) as s:
        s.starttls()
        s.login(CONFIG["smtp_user"], CONFIG["smtp_pass"])
        s.send_message(msg)


def run(tab, sunday, do_send):
    print(f"[{VERSION}]  {'SEND' if do_send else 'dry-run'} mode")
    out_dir = Path(CONFIG["out_dir"]); out_dir.mkdir(exist_ok=True)
    dates = date_candidates(sunday)
    sheet_classes = classes_for_date(CONFIG["sheet_path"], tab)
    with sync_playwright() as pw:
        browser, ctx = new_context(pw)
        page = ctx.new_page()
        rows, used_date = [], None
        for d in dates:
            rows = metabase_rows(ctx, page, d, None)   # date-only; instructor is encrypted
            if rows:
                used_date = d
                break
        if not rows:
            print(f"No Metabase poll rows for {dates}."); browser.close(); return

        mb_by_class = {}
        for r in rows:
            mb_by_class.setdefault(r.get("Class Name"), []).append(r)
        matched, unmatched = match_classes(sheet_classes, mb_by_class)

        print(f"\nDate used: {used_date}  |  {len(rows)} poll rows across {len(mb_by_class)} classes that day")
        print(f"\nMATCHED sheet classes ({len(matched)})  [low-raters <= {CONFIG['rating_threshold']}]:")
        for _, mbname, mrows in matched:
            print(f"  {len(low_raters(mrows)):>3} low  |  {mbname}")
        print(f"\nUNMATCHED sheet classes ({len(unmatched)}) — will be SKIPPED:")
        for u in unmatched:
            print(f"   -  {u}")
        if not matched:
            print("\nNothing matched; aborting."); browser.close(); return
        if input("\nProceed to unlock emails + draft for MATCHED classes? [y/N] ").strip().lower() != "y":
            print("Aborted. No emails drafted."); browser.close(); return

        review_rows, per_class = [], {}
        for _, mbname, mrows in matched:
            lows = low_raters(mrows)
            print(f"  {mbname}: {len(lows)} low-raters")
            for lr in lows:
                surl = lr.get(CONFIG["col_student_url"])
                email = None
                for attempt in (1, 2):
                    if not surl:
                        break
                    try:
                        email = unlock_email(page, surl)
                        break
                    except Exception as e:
                        detail = str(e).splitlines()[0] if str(e) else ""
                        print(f"      !! attempt {attempt}/2 failed: {surl}  [{type(e).__name__}: {detail}]", flush=True)
                        try:
                            if page.is_closed():
                                page = ctx.new_page()
                                print("      (reopened browser tab)", flush=True)
                        except Exception:
                            pass
                        time.sleep(3)   # brief pause, then retry once
                if surl:
                    time.sleep(0.5)   # small gap between students so Uplevel isn't hammered
                review_rows.append({"date": used_date, "class": mbname,
                                    "student": lr.get(CONFIG["col_student"], ""),
                                    "rating": lr.get(CONFIG["col_rating"], ""),
                                    "email": email or "", "student_url": surl or ""})
                if email:
                    per_class.setdefault(mbname, {"date": used_date, "emails": set()})
                    per_class[mbname]["emails"].add(email)

        csv_path = out_dir / f"reachout_{sunday}.csv"
        with open(csv_path, "w", newline="", encoding="utf-8") as f:
            w = csv.DictWriter(f, fieldnames=["date", "class", "student", "rating",
                                              "email", "student_url"])
            w.writeheader(); w.writerows(review_rows)
        print(f"\nReview list -> {csv_path}  ({len(review_rows)} rows)")
        for cls, info in per_class.items():
            emails = sorted(info["emails"])
            if not emails:
                continue
            path, msg = write_eml(out_dir, cls, info["date"], emails)
            print(f"  drafted: {path.name}  (BCC {len(emails)})")
            if do_send:
                if not CONFIG["smtp_user"]:
                    print("   !! --send set but smtp_user/pass empty; skipped.")
                else:
                    smtp_send(msg); print("   sent.")
        browser.close()
    if not do_send:
        print("\nDry run: .eml files written for review (re-run with --send to send).")


def do_diag():
    with sync_playwright() as pw:
        browser, ctx = new_context(pw)
        page = ctx.new_page()
        token = mb_session_token(ctx)
        print("Metabase session cookie:", "found" if token else "NOT FOUND")
        status, text = mb_api(ctx, page, f"/api/card/{CONFIG['metabase_card_id']}")
        print("GET /api/card status:", status)
        if status != 200:
            print("Body:", text[:300])
            print(">> Re-run --login and make sure Metabase's HOME page loads (not the login "
                  "screen) before pressing Enter.")
            input("Enter to close... "); browser.close(); return
        card = json.loads(text)
        tags = card.get("dataset_query", {}).get("native", {}).get("template-tags", {})
        print("\nTemplate variables (filters):")
        for name, t in tags.items():
            print(f"  {name!r}  type={t.get('type')!r}")
        print("\nColumns (name):")
        for c in card.get("result_metadata", []):
            print(f"  {c.get('name')!r}")
        input("\nEnter to close... "); browser.close()


def run_test(tab, sunday):
    print(f"[{VERSION}]  preview mode")
    dates = date_candidates(sunday)
    sheet_classes = classes_for_date(CONFIG["sheet_path"], tab)
    print(f"{len(sheet_classes)} classes in sheet tab '{tab}'.")
    with sync_playwright() as pw:
        browser, ctx = new_context(pw)
        page = ctx.new_page()
        rows, used_date = [], None
        for d in dates:
            rows = metabase_rows(ctx, page, d, None)
            print(f"  {d}: {len(rows)} poll rows  (http {_LAST.get('status')})")
            if rows:
                used_date = d
                break
        if not rows:
            print("No rows for either date."); input("Enter to close... "); browser.close(); return
        mb_by_class = {}
        for r in rows:
            mb_by_class.setdefault(r.get("Class Name"), []).append(r)
        matched, unmatched = match_classes(sheet_classes, mb_by_class)
        print(f"\nMATCHED ({len(matched)}):")
        for _, mbname, mrows in matched:
            print(f"  {len(low_raters(mrows)):>3} low  |  {mbname}")
        print(f"\nUNMATCHED sheet classes ({len(unmatched)}) — would be skipped:")
        for u in unmatched:
            print(f"   -  {u}")
        input("\nPreview only — no emails touched. Enter to close... ")
        browser.close()


def main():
    ap = argparse.ArgumentParser(description="IK feedback reach-out agent")
    ap.add_argument("--login", action="store_true")
    ap.add_argument("--diag", action="store_true")
    ap.add_argument("--test", action="store_true")
    ap.add_argument("--tab")
    ap.add_argument("--sunday")
    ap.add_argument("--send", action="store_true")
    ap.add_argument("--list-tabs", action="store_true")
    a = ap.parse_args()
    if a.login:
        do_login(); return
    if a.list_tabs:
        print("\n".join(list_tabs(CONFIG["sheet_path"]))); return
    if a.diag:
        do_diag(); return
    if not (a.tab and a.sunday):
        ap.error("need --tab and --sunday (or --login / --diag / --list-tabs)")
    if a.test:
        run_test(a.tab, a.sunday); return
    run(a.tab, a.sunday, a.send)


if __name__ == "__main__":
    main()