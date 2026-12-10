#!/usr/bin/env python3
"""Build the public calendar from events.xlsx.

Usage:  python build_ics.py events.xlsx site

Writes two files into the output folder:
  calendar.ics   the feed people subscribe to
  index.html     a small page with a search box and the subscribe address

Only rows with Status = Approved are published. If any approved row has a
problem, nothing is written and the script exits with an error, so the last
good calendar stays online.
"""
import html
import sys
from datetime import date, datetime, time, timedelta, timezone
from pathlib import Path
from zoneinfo import ZoneInfo

import openpyxl

# ---- Settings you may want to change -------------------------------------
CAL_NAME = "Twin Cities MedTech Events"
CAL_DESC = ("Verified medtech and adjacent events in the Minneapolis-St. Paul area. "
            "Every entry links to the page where the date, host and place were checked.")
TIMEZONE = "America/Chicago"
UID_DOMAIN = "tc-medtech-calendar"
REFRESH_HOURS = 6          # a hint to calendar apps; each app decides for itself
SHEET = "Events"
# ---------------------------------------------------------------------------

TZ = ZoneInfo(TIMEZONE)
REQUIRED = ["EventID", "Status", "Subject", "StartISO", "EndISO", "Location", "SourceURL"]


def parse_dt(value):
    """Accept text like 2027-04-12T09:00:00 or a real Excel date/time."""
    if value is None or str(value).strip() == "":
        return None
    if isinstance(value, datetime):
        return value
    if isinstance(value, date):
        return datetime.combine(value, time(0, 0))
    text = str(value).strip().replace(" ", "T", 1) if "T" not in str(value) else str(value).strip()
    return datetime.fromisoformat(text)


def parse_day(value):
    if value is None or str(value).strip() == "":
        return None
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    return date.fromisoformat(str(value).strip()[:10])


def cell_text(value):
    return "" if value is None else str(value).strip()


def read_rows(path):
    wb = openpyxl.load_workbook(path, data_only=True)
    if SHEET not in wb.sheetnames:
        sys.exit(f"ERROR: the workbook has no sheet named '{SHEET}'.")
    ws = wb[SHEET]
    headers = [cell_text(c.value) for c in ws[1]]
    missing = [h for h in REQUIRED if h not in headers]
    if missing:
        sys.exit("ERROR: these column headers are missing from row 1: " + ", ".join(missing))
    rows = []
    for number, values in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
        record = dict(zip(headers, values))
        if not cell_text(record.get("EventID")) and not cell_text(record.get("Subject")):
            continue  # blank line
        record["_row"] = number
        rows.append(record)
    return rows


def build_event(rec, errors):
    row = rec["_row"]
    n_before = len(errors)
    label = f"row {row} ({cell_text(rec.get('EventID')) or 'no EventID'})"

    def fail(msg):
        errors.append(f"{label}: {msg}")

    for col in ("EventID", "Subject", "Location", "SourceURL"):
        if not cell_text(rec.get(col)):
            fail(f"{col} is empty")
    url = cell_text(rec.get("SourceURL"))
    if url and not url.lower().startswith(("http://", "https://")):
        fail("SourceURL must start with http:// or https://")

    all_day = cell_text(rec.get("AllDay")).lower() in ("yes", "y", "true", "1")
    try:
        start = parse_dt(rec.get("StartISO"))
        end = parse_dt(rec.get("EndISO"))
    except ValueError:
        fail("StartISO or EndISO is not a date such as 2027-04-12T09:00:00")
        return None
    if start is None or end is None:
        fail("StartISO and EndISO are both required")
        return None
    if end <= start:
        fail("EndISO must be after StartISO")
        return None
    verified = None
    try:
        verified = parse_day(rec.get("LastVerified"))
    except ValueError:
        fail("LastVerified must look like 2027-01-15")
    if len(errors) > n_before:
        return None

    return {
        "uid": f"{cell_text(rec['EventID'])}@{UID_DOMAIN}",
        "subject": cell_text(rec["Subject"]),
        "location": cell_text(rec["Location"]),
        "category": cell_text(rec.get("Category")),
        "organizer": cell_text(rec.get("Organizer")),
        "format": cell_text(rec.get("Format")),
        "description": cell_text(rec.get("Description")),
        "note": cell_text(rec.get("PublicNote")),
        "url": url,
        "all_day": all_day,
        "start": start,
        "end": end,
        "verified": verified,
    }


# ---- ICS writing -----------------------------------------------------------

def esc(text):
    return (text.replace("\\", "\\\\").replace(";", "\\;").replace(",", "\\,")
            .replace("\r\n", "\\n").replace("\n", "\\n"))


def fold(line):
    """Wrap a line at 75 bytes, as the calendar standard requires."""
    raw = line.encode("utf-8")
    if len(raw) <= 75:
        return line
    parts, current = [], b""
    limit = 75
    for ch in line:
        b = ch.encode("utf-8")
        if len(current) + len(b) > limit:
            parts.append(current.decode("utf-8"))
            current, limit = b"", 74
        current += b
    parts.append(current.decode("utf-8"))
    return "\r\n ".join(parts)


def utc(dt):
    if dt.tzinfo is None:
        dt = dt.replace(tzinfo=TZ)
    return dt.astimezone(timezone.utc).strftime("%Y%m%dT%H%M%SZ")


def event_lines(ev):
    stamp_day = ev["verified"] or date(2026, 1, 1)
    stamp = datetime.combine(stamp_day, time(0, 0), tzinfo=timezone.utc).strftime("%Y%m%dT%H%M%SZ")
    desc = []
    if ev["description"]:
        desc.append(ev["description"])
    if ev["format"]:
        desc.append(f"Format: {ev['format']}")
    if ev["organizer"]:
        desc.append(f"Host: {ev['organizer']}")
    if ev["note"]:
        desc.append(f"Note: {ev['note']}")
    desc.append(f"Source: {ev['url']}")
    if ev["verified"]:
        desc.append(f"Last checked: {ev['verified'].isoformat()}")

    out = ["BEGIN:VEVENT", f"UID:{ev['uid']}", f"DTSTAMP:{stamp}", f"LAST-MODIFIED:{stamp}"]
    if ev["all_day"]:
        out.append("DTSTART;VALUE=DATE:" + ev["start"].strftime("%Y%m%d"))
        out.append("DTEND;VALUE=DATE:" + ev["end"].strftime("%Y%m%d"))
        out.append("TRANSP:TRANSPARENT")   # all-day entries do not block free time
    else:
        out.append("DTSTART:" + utc(ev["start"]))
        out.append("DTEND:" + utc(ev["end"]))
    out.append("SUMMARY:" + esc(ev["subject"]))
    out.append("LOCATION:" + esc(ev["location"]))
    out.append("DESCRIPTION:" + esc("\n\n".join(desc)))
    out.append("URL:" + ev["url"])
    if ev["category"]:
        out.append("CATEGORIES:" + esc(ev["category"]))
    out.append("STATUS:CONFIRMED")
    out.append("END:VEVENT")
    return out


def build_ics(events):
    lines = [
        "BEGIN:VCALENDAR",
        "VERSION:2.0",
        "PRODID:-//TC MedTech Calendar//EN",
        "CALSCALE:GREGORIAN",
        "METHOD:PUBLISH",
        "X-WR-CALNAME:" + esc(CAL_NAME),
        "X-WR-CALDESC:" + esc(CAL_DESC),
        "X-WR-TIMEZONE:" + TIMEZONE,
        f"REFRESH-INTERVAL;VALUE=DURATION:PT{REFRESH_HOURS}H",
        f"X-PUBLISHED-TTL:PT{REFRESH_HOURS}H",
    ]
    for ev in events:
        lines.extend(event_lines(ev))
    lines.append("END:VCALENDAR")
    return "\r\n".join(fold(l) for l in lines) + "\r\n"


# ---- Web page --------------------------------------------------------------

def clock(dt):
    hour = dt.hour % 12 or 12
    return f"{hour}:{dt.minute:02d} {'AM' if dt.hour < 12 else 'PM'}"


def when_text(ev):
    s, e = ev["start"], ev["end"]
    if ev["all_day"]:
        last = e.date() - timedelta(days=1)
        if last <= s.date():
            return f"{s:%a %b} {s.day}, {s.year} (all day)"
        return f"{s:%a %b} {s.day} to {last:%a %b} {last.day}, {last.year} (all day)"
    return f"{s:%a %b} {s.day}, {s.year}, {clock(s)} to {clock(e)} Central"


def build_page(events):
    rows = []
    for ev in events:
        end_utc = utc(ev["end"]) if not ev["all_day"] else ev["end"].strftime("%Y%m%d") + "T000000Z"
        text = " ".join([ev["subject"], ev["organizer"], ev["location"], ev["category"], ev["description"]]).lower()
        note = f'<p class="note">Note: {html.escape(ev["note"])}</p>' if ev["note"] else ""
        rows.append(
            f'<li class="ev" data-end="{end_utc}" data-text="{html.escape(text, quote=True)}">'
            f'<p class="when">{html.escape(when_text(ev))}</p>'
            f'<h3>{html.escape(ev["subject"])}</h3>'
            f'<p class="meta">{html.escape(ev["organizer"])}'
            f'{" · " if ev["organizer"] and ev["category"] else ""}{html.escape(ev["category"])}</p>'
            f'<p class="meta">{html.escape(ev["location"])}</p>{note}'
            f'<p class="src"><a href="{html.escape(ev["url"], quote=True)}" rel="noopener">Source page</a></p></li>'
        )
    return PAGE.replace("{{TITLE}}", html.escape(CAL_NAME)).replace("{{DESC}}", html.escape(CAL_DESC)) \
               .replace("{{EVENTS}}", "\n".join(rows))


PAGE = """<!doctype html>
<html lang="en"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>{{TITLE}}</title>
<style>
:root{--bg:#f6f7f9;--fg:#1b232d;--mut:#5a6675;--card:#fff;--line:#d9dfe6;--acc:#1c5aa3}
@media (prefers-color-scheme:dark){:root{--bg:#11161c;--fg:#e5eaf0;--mut:#9ba7b6;--card:#19202a;--line:#2a3441;--acc:#7db4f0}}
*{box-sizing:border-box}
body{margin:0;background:var(--bg);color:var(--fg);font:16px/1.55 system-ui,-apple-system,"Segoe UI",sans-serif;padding:24px 16px 64px}
main{max-width:720px;margin:0 auto}
h1{font-size:1.7rem;margin:0 0 .4rem}h3{font-size:1.05rem;margin:.15rem 0}
p{margin:.35rem 0}.mut,.meta{color:var(--mut);font-size:.92rem}
.box{background:var(--card);border:1px solid var(--line);border-radius:8px;padding:14px 16px;margin:18px 0}
code{font-family:ui-monospace,Consolas,monospace;font-size:.9rem;overflow-wrap:anywhere}
button{font:inherit;font-size:.85rem;padding:3px 10px;border-radius:6px;border:1px solid var(--line);background:var(--card);color:var(--fg);cursor:pointer}
input[type=search]{width:100%;font:inherit;padding:10px 12px;border-radius:8px;border:1px solid var(--line);background:var(--card);color:var(--fg)}
ul{list-style:none;margin:0;padding:0}
.ev{background:var(--card);border:1px solid var(--line);border-radius:8px;padding:12px 16px;margin:10px 0}
.when{font-weight:600;color:var(--acc);font-size:.92rem}.note{font-size:.9rem}
a{color:var(--acc)}label{font-size:.9rem;color:var(--mut)}
</style></head><body><main>
<h1>{{TITLE}}</h1>
<p class="mut">{{DESC}}</p>
<div class="box">
<p><strong>Subscribe in your calendar app</strong></p>
<p>Copy this address, then choose "Add calendar from the internet" (Outlook), "From URL" (Google Calendar) or "New Calendar Subscription" (Apple Calendar).</p>
<p><code id="addr">calendar.ics</code> <button id="copy" type="button">Copy</button></p>
<p class="mut"><a id="webcal" href="calendar.ics">Open in your default calendar app</a>. Apps refresh on their own schedule, often every few hours.</p>
</div>
<p><input id="q" type="search" placeholder="Search events by title, host, place or topic" aria-label="Search events"></p>
<p><label><input id="past" type="checkbox"> Show past events</label> <span class="mut" id="count"></span></p>
<ul id="list">
{{EVENTS}}
</ul>
</main>
<script>
(function(){
  var addr=document.getElementById('addr'),a=document.getElementById('webcal');
  var url=new URL('calendar.ics',location.href).href;
  if(location.protocol.indexOf('http')===0){addr.textContent=url;a.href=url.replace(/^https?:/,'webcal:');}
  document.getElementById('copy').onclick=function(){
    var b=this;function ok(){b.textContent='Copied';setTimeout(function(){b.textContent='Copy'},1400)}
    try{navigator.clipboard.writeText(addr.textContent).then(ok,function(){})}catch(e){}
  };
  var items=[].slice.call(document.querySelectorAll('.ev')),q=document.getElementById('q'),past=document.getElementById('past'),count=document.getElementById('count');
  function parse(s){return new Date(Date.UTC(+s.slice(0,4),+s.slice(4,6)-1,+s.slice(6,8),+s.slice(9,11),+s.slice(11,13),+s.slice(13,15)))}
  function run(){
    var t=q.value.toLowerCase().trim().split(/\\s+/).filter(Boolean),now=new Date(),n=0;
    items.forEach(function(li){
      var hay=li.getAttribute('data-text')+' '+li.textContent.toLowerCase();
      var match=t.every(function(w){return hay.indexOf(w)>-1});
      var isPast=parse(li.getAttribute('data-end'))<now;
      var show=match&&(past.checked||!isPast);
      li.hidden=!show;if(show)n++;
    });
    count.textContent=n+' event'+(n===1?'':'s')+' shown';
  }
  q.oninput=run;past.onchange=run;run();
})();
</script></body></html>
"""


def main():
    if len(sys.argv) != 3:
        sys.exit("Usage: python build_ics.py events.xlsx output_folder")
    workbook, outdir = Path(sys.argv[1]), Path(sys.argv[2])
    rows = read_rows(workbook)

    errors, events, seen = [], [], set()
    for rec in rows:
        status = cell_text(rec.get("Status")).lower()
        eid = cell_text(rec.get("EventID"))
        if eid:
            if eid in seen:
                errors.append(f"row {rec['_row']}: EventID '{eid}' is used more than once")
            seen.add(eid)
        if status != "approved":
            continue
        ev = build_event(rec, errors)
        if ev:
            events.append(ev)

    if errors:
        print("The calendar was NOT updated. Fix these rows in the workbook:", file=sys.stderr)
        for e in errors:
            print("  - " + e, file=sys.stderr)
        sys.exit(1)

    events.sort(key=lambda e: (e["start"], e["subject"]))
    outdir.mkdir(parents=True, exist_ok=True)
    (outdir / "calendar.ics").write_text(build_ics(events), encoding="utf-8", newline="")
    (outdir / "index.html").write_text(build_page(events), encoding="utf-8")
    skipped = len(rows) - len(events)
    print(f"Published {len(events)} approved events; skipped {skipped} rows that are not Approved.")


if __name__ == "__main__":
    main()
