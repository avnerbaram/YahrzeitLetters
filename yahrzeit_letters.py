"""Monthly Yahrzeit letters: read Dates.xlsx from Google Drive, build one letter per
matching row for NEXT month (same letter layout and matching rules as the Claude
"Yahrzeit Letters" page), save the PDF to Drive, and email it.

Usage:
  python yahrzeit_letters.py                  # next month, normal recipients
  python yahrzeit_letters.py --month 2027-02 --only-me   # a specific month, email only you
  python yahrzeit_letters.py --month 2027-01 --local Dates.xlsx --no-email --no-drive   # offline test
"""
import argparse, calendar, datetime as dt, io, json, os, re, sys, traceback
from zoneinfo import ZoneInfo
from pyluach import dates, hebrewcal

TZ = ZoneInfo("America/New_York")
ME = os.environ.get("ERROR_TO", "avner.baram@gmail.com")
RECIPIENTS = [x.strip() for x in os.environ.get(
    "RECIPIENTS", "avner.baram@gmail.com,tziviaboim@gmail.com").split(",") if x.strip()]
SENDER_NAME = "Avner Bar-Am"
OUT_FOLDER = os.environ.get("OUTPUT_FOLDER_NAME", "Generated Notices")

# Month keys as used by the Claude page. "adar" (plain) means Adar in a regular year and
# Adar II in a leap year; "adar1" is always Adar I; "adar2" is always Adar II.
REC = {
    "nissan": "nissan", "nisan": "nissan", "iyar": "iyar", "iyyar": "iyar", "sivan": "sivan",
    "tammuz": "tamuz", "tamuz": "tamuz", "av": "av", "menachem av": "av", "elul": "elul",
    "tishrei": "tishrei", "tishri": "tishrei", "cheshvan": "cheshvan", "heshvan": "cheshvan",
    "marcheshvan": "cheshvan", "kislev": "kislev", "tevet": "tevet", "teves": "tevet",
    "shevat": "shevat", "shvat": "shevat", "adar": "adar", "adar i": "adar1", "adar 1": "adar1",
    "adar aleph": "adar1", "adar a": "adar1", "adar ii": "adar2", "adar 2": "adar2",
    "adar bet": "adar2", "adar b": "adar2",
}
# pyluach month numbers (1 Nissan ... 6 Elul, 7 Tishrei ... 11 Shevat, 12 Adar/Adar I, 13 Adar II)
NUM = {"nissan": 1, "iyar": 2, "sivan": 3, "tamuz": 4, "av": 5, "elul": 6, "tishrei": 7,
       "cheshvan": 8, "kislev": 9, "tevet": 10, "shevat": 11, "adar1": 12, "adar2": 13}


class JobError(Exception):
    pass


def s_(v):
    return "" if v is None else str(v).strip()


def read_rows(xlsx_bytes):
    from openpyxl import load_workbook
    ws = load_workbook(io.BytesIO(xlsx_bytes), data_only=True).worksheets[0]
    it = ws.iter_rows(values_only=True)
    hdr = [s_(c) for c in next(it)]
    need = ["FirstName", "LastName", "DFirstName", "DLastName", "HebDay", "HebMonth"]
    if any(n not in hdr for n in need):
        raise JobError(f"Header row must contain {need}; found {hdr}")
    ix = {n: hdr.index(n) for n in need}
    rows = []
    for n, r in enumerate(it, start=2):
        if not r:
            continue
        g = lambda k: s_(r[ix[k]]) if ix[k] < len(r) else ""
        try:
            day = int(float(g("HebDay"))) if g("HebDay") else 0
        except ValueError:
            day = 0
        if not g("FirstName") or not day:
            continue                      # blank / unusable row, skipped like the page does
        key = REC.get(re.sub(r"\s+", " ", g("HebMonth").lower()))
        if not key:
            raise JobError(f"Row {n}: unrecognized Hebrew month {g('HebMonth')!r}")
        rows.append(dict(first=g("FirstName"), last=g("LastName"), dfirst=g("DFirstName"),
                         dlast=g("DLastName"), day=day, month_text=g("HebMonth"), key=key, line=n))
    return rows


def target_key(k, leap):
    if leap:
        return "adar2" if k == "adar" else k
    return "adar" if k in ("adar1", "adar2") else k


def heb_key(h, leap):
    if h.month == 12:
        return "adar1" if leap else "adar"
    if h.month == 13:
        return "adar2"
    return {1: "nissan", 2: "iyar", 3: "sivan", 4: "tamuz", 5: "av", 6: "elul", 7: "tishrei",
            8: "cheshvan", 9: "kislev", 10: "tevet", 11: "shevat"}[h.month]


def find_hits(rows, year, month):
    """Walk every calendar day of the month, compute its Hebrew date, match rows."""
    hits = []
    for d in range(1, calendar.monthrange(year, month)[1] + 1):
        g = dt.date(year, month, d)
        h = dates.GregorianDate(year, month, d).to_heb()
        leap = hebrewcal.Year(h.year).leap
        nxt = dates.GregorianDate.from_pydate(g + dt.timedelta(days=1)).to_heb()
        end = nxt.day == 1
        hk = heb_key(h, leap)
        for r in rows:
            if target_key(r["key"], leap) == hk and (r["day"] == h.day or (r["day"] == 30 and h.day == 29 and end)):
                hits.append((g, h, r))
    hits.sort(key=lambda t: (t[0], t[2]["line"]))
    return hits


def independent_count(rows, year, month):
    """Second method: convert each row's Hebrew date TO Gregorian and see if it lands in the month."""
    first = dt.date(year, month, 1)
    last = dt.date(year, month, calendar.monthrange(year, month)[1])
    years = {dates.GregorianDate.from_pydate(first).to_heb().year,
             dates.GregorianDate.from_pydate(last).to_heb().year}
    n = 0
    for r in rows:
        for y in years:
            leap = hebrewcal.Year(y).leap
            tk = target_key(r["key"], leap)
            num = 12 if tk == "adar" else NUM[tk]
            if tk == "adar" and leap:
                continue
            length = len(list(hebrewcal.Month(y, num).iterdates()))
            if r["day"] == 30 and length == 29:
                day = 29
            elif r["day"] > length:
                continue
            else:
                day = r["day"]
            if first <= dates.HebrewDate(y, num, day).to_pydate() <= last:
                n += 1
    return n


def fmt_long(d):
    return f"{d.strftime('%B')} {d.day}, {d.year}"


# ---------------- PDF: same layout as the Claude page (makePdf) ----------------
AS, AH = 0.891, 0.905
FONTS = {("helvetica", "bolditalic"): "Helvetica-BoldOblique", ("times", "bold"): "Times-Bold",
         ("times", "normal"): "Times-Roman", ("times", "italic"): "Times-Italic",
         ("times", "bolditalic"): "Times-BoldItalic"}
HEAD = [[123.4, 8, "GIL FRIEMAN, Rabbi"], [139.7, 7, "IRVING EBERT z\u201dl"], [146.8, 7, "Rabbi Emeritus"],
        [162, 7, "ACTING -PRESIDENT", 1], [177.2, 7, "AVNER BAR-AM"], [200.5, 7, "RECORDING SECRETARY", 1],
        [215.7, 7, "HENRY VAISMAN"], [230.9, 7, "FINANCIAL SECRETARY", 1], [246.1, 7, "SHELDON TISHBERG"],
        [261.3, 7, "TREASURER", 1], [276.5, 7, "CHAIM POLLAK"], [299.7, 7, "BOARD OF TRUSTEES", 1],
        [459.7, 7, "GABBOIM", 1], [474.9, 7, "PHILIP BIRNBAUM"], [482.1, 7, "DR. JEFF FELDMAN"],
        [505.3, 7, "IN LOVING MEMORY", 1]]
TRUSTEES = ["AVNER BAR-AM", "PHILIP BIRNBAUM", "DR. JEFFREY FELDMAN", "MURRAY GOLDBERG", "BARRY KATZ",
            "ALLEN LEFKOWITZ", "REUBEN LEIBOWITZ", "MARC LEVINE", "MARAT LIKHTENSTEIN", "MARILYN MIGDAL",
            "FRED NADLER", "DR. RAISA OKLANDER", "JOSEPH PARILIS", "HAROLD POLLAK", "STEVEN SERBER",
            "CHAIM SHALMONE", "ARKADY STEPANSKY", "HENRY VAISMAN"]
MEMORIAL = ["AARON BRIER z\u201dl", "HERSCHEL EDELHEIT z\u201dl", "MAX JACKER z\u201dl", "MICHAEL JAHRE z\u201dl",
            "MORRIS KRANZ z\u201dl", "SAM KRUGLIAK z\u201dl", "DAVID  MIGDAL z\u201dl", "LOUIS ROSNER z\u201dl",
            "AL SCHAUDER z\u201dl", "MOTTEL TAGER z\u201dl ", "HARRY TURK z\u201dl", "HYMAN UNGER z\u201dl",
            "DAVID WEINSTEIN z\u201dl", "ETHEL WEINSTEIN z\"l", "CHAIM  WIENER z\"l", "NORMAN LANGER z\"l"]
for _i, _n in enumerate(TRUSTEES):
    HEAD.append([314.9 + _i * 7.1485, 7, _n])
for _i, _n in enumerate(MEMORIAL):
    HEAD.append([520.5 + _i * 7.1485, 7, _n])
PH = 792.0
BX, RM = 200.1, 558.0
BW = RM - BX


def build_pdf(hits, today, path):
    from reportlab.pdfgen import canvas
    from reportlab.pdfbase.pdfmetrics import stringWidth
    c = canvas.Canvas(path, pagesize=(612, 792))

    def width(txt, style, size=12):
        return stringWidth(txt, FONTS[("times", style)], size)

    def put(x, top, size, font, style, txt, asc=AS):
        c.setFont(FONTS[(font, style)], size)
        c.drawString(x, PH - (top + asc * size), txt)

    def flow(segs, y):
        lines, cur = [[]], 0.0
        for txt, style in segs:
            for part in re.split(r"(\n)", txt):
                if part == "\n":
                    lines.append([])
                    cur = 0.0
                    continue
                for tk in re.split(r"(\s+)", part):
                    if tk == "":
                        continue
                    w = width(tk, style)
                    ws = tk.isspace()
                    L = lines[-1]
                    if ws:
                        if not L:
                            continue
                        L.append((tk, style, w, True))
                        cur += w
                        continue
                    if cur + w > BW and L:
                        while L and L[-1][3]:
                            cur -= L[-1][2]
                            L.pop()
                        lines.append([])
                        cur = 0.0
                        L = lines[-1]
                    L.append((tk, style, w, False))
                    cur += w
        top = y
        for i, L in enumerate(lines):
            if i:
                top += 12.25
            x = BX
            for t in L:
                if not t[3]:
                    put(x, top, 12, "times", t[1], t[0])
                x += t[2]
        return top

    for pi, (g, h, r) in enumerate(hits):
        if pi:
            c.showPage()
        put(113.4, 51.3, 28, "helvetica", "bolditalic", "Jewish Center Nachlath Zion", AH)
        put(190.5, 83, 12, "helvetica", "bolditalic", "2201 East 23rd Street (Corner Avenue V) ", AH)
        put(200.1, 96.8, 12, "helvetica", "bolditalic", " Brooklyn, N.Y. 11229  (718) 648-4865 ", AH)
        for hd in HEAD:
            put(72.1, hd[0], hd[1], "times", "bold", hd[2])
            if len(hd) > 3:
                w = stringWidth(hd[2], FONTS[("times", "bold")], hd[1])
                c.setLineWidth(0.4)
                c.line(72.1, PH - (hd[0] + 7.05), 72.1 + w, PH - (hd[0] + 7.05))
        c.setFont("Times-Roman", 12)
        c.drawRightString(540, PH - (132.7 + AS * 12), fmt_long(today))
        put(BX, 172.7, 12, "times", "normal", "Dear " + r["first"] + ",")
        y = 172.7 + 26
        last = flow([("Please be advised that the Yahrzeit of ", "normal"),
                     (r["dfirst"] + " " + r["dlast"], "bolditalic"), (" on ", "normal"),
                     (str(r["day"]) + " " + r["month_text"], "bolditalic"),
                     (".  This year it begins on the evening of ", "normal"),
                     (f"{g.strftime('%B')} {g.day}, {g.year}", "bolditalic"),
                     (" when a Yahrzeit candle should be lit.", "normal")], y)
        y = last + 24.6
        last = flow([("To help elevate the ", "normal"), ("neshama", "italic"),
                     (" (soul) of your loved one, we warmly invite you to join us for the ", "normal"),
                     ("minyan", "italic"), (" so that ", "normal"), ("Kaddish", "italic"),
                     (" may be recited in their memory\nThe schedule of services is as follows:", "normal")], y)
        y = last + 26
        SV = [("Weekdays", 239.1, 291.75, [("Shacharis", "7:30 am"), ("Mincha/Maariv", "around 30 minutes before sunset")]),
              ("Shabbos", 239.1, 291.45, [("Shacharis", "8:45 am"), ("Mincha", "around 30 minutes before sunset")]),
              ("Sundays", 236.1, 282.45, [("Shacharis", "8:00 am"), ("Mincha/Maariv", "around 30 minutes before sunset")])]
        for i, sv in enumerate(SV):
            put(sv[1], y, 12, "times", "bold", sv[0])
            c.setLineWidth(0.7)
            ly = PH - (y + 12.1)
            c.line(239.15 - (3 if i == 2 else 0), ly, sv[2], ly)
            for j, row in enumerate(sv[3]):
                t = y + 12.3 + j * 12.25
                put(272.1, t, 12, "times", "normal", row[0])
                put(374.1, t, 12, "times", "normal", row[1])
            y += 50.55
        last = flow([("If there is an individual memorial plaque for your loved one in the Main Shul, it will be lit on this date and ", "normal"),
                     ("Kaddish", "italic"), (" will be recited in the synagogue in his or her memory", "normal")], y)
        y = last + 26.2
        last = flow([("As you remember the cherished name of your loved one during the Yahrzeit observance, it is customary to offer ", "normal"),
                     ("tzedakah", "italic"),
                     (" (charity) in their merit. Should you wish to contribute, donations can be sent via Zelle to ", "normal"),
                     ("jcnz613@gmail.com", "bold"), (" or ", "normal"), ("718-648-4865", "bold"), (".", "normal")], y)
        y = last + 26.2
        last = flow([("May the soul of your cherished loved one be bound up in the bond of eternal life.", "normal")], y)
        y = last + 40
        put(380.1, y, 12, "times", "normal", "Sincerely,")
        y += 39.9
        put(380.1, y, 12, "times", "normal", "Rabbi Frieman")
    c.save()
    return len(hits)


# ---------------- Google ----------------
def google_services():
    from google.oauth2.credentials import Credentials
    from google.auth.transport.requests import Request
    from googleapiclient.discovery import build
    info = json.loads(os.environ["GOOGLE_TOKEN_JSON"])
    creds = Credentials.from_authorized_user_info(info)
    if not creds.valid:
        creds.refresh(Request())
    return (build("drive", "v3", credentials=creds, cache_discovery=False),
            build("gmail", "v1", credentials=creds, cache_discovery=False))


def download_dates(drive, file_id):
    from googleapiclient.http import MediaIoBaseDownload
    meta = drive.files().get(fileId=file_id, fields="name,mimeType").execute()
    if meta["mimeType"] == "application/vnd.google-apps.spreadsheet":
        req = drive.files().export_media(
            fileId=file_id, mimeType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    else:
        req = drive.files().get_media(fileId=file_id)
    buf = io.BytesIO()
    dl = MediaIoBaseDownload(buf, req)
    done = False
    while not done:
        _, done = dl.next_chunk()
    return buf.getvalue()


def upload_pdf(drive, path, name):
    from googleapiclient.http import MediaFileUpload
    q = f"name='{OUT_FOLDER}' and mimeType='application/vnd.google-apps.folder' and trashed=false"
    f = drive.files().list(q=q, fields="files(id)").execute().get("files", [])
    fid = f[0]["id"] if f else drive.files().create(
        body={"name": OUT_FOLDER, "mimeType": "application/vnd.google-apps.folder"}, fields="id").execute()["id"]
    old = drive.files().list(q=f"name='{name}' and '{fid}' in parents and trashed=false",
                             fields="files(id)").execute().get("files", [])
    media = MediaFileUpload(path, mimetype="application/pdf")
    if old:
        drive.files().update(fileId=old[0]["id"], media_body=media).execute()
    else:
        drive.files().create(body={"name": name, "parents": [fid]}, media_body=media).execute()


def send_mail(gmail, to, subject, body, attach=None):
    import base64
    from email.message import EmailMessage
    m = EmailMessage()
    m["To"] = ", ".join(to)
    m["Subject"] = subject
    m.set_content(body)
    if attach:
        m.add_attachment(open(attach, "rb").read(), maintype="application", subtype="pdf",
                         filename=os.path.basename(attach))
    raw = base64.urlsafe_b64encode(m.as_bytes()).decode()
    gmail.users().messages().send(userId="me", body={"raw": raw}).execute()


# ---------------- main ----------------
def run(a, today, y, m, label):
    drive = gmail = None
    if not (a.local and a.no_email and a.no_drive):
        drive, gmail = google_services()
    data = open(a.local, "rb").read() if a.local else download_dates(drive, os.environ["DATES_FILE_ID"])
    rows = read_rows(data)
    hits = find_hits(rows, y, m)
    check = independent_count(rows, y, m)
    if check != len(hits):
        raise JobError(f"Self-check failed: matching found {len(hits)} letters but an independent count gives {check}.")
    to = [ME] if a.only_me else RECIPIENTS
    if not hits:
        if not a.no_email:
            send_mail(gmail, to, f"No Yahrzeit letters for {label}",
                      f"No yahrzeits fall in {label}.\n\nWarm regards,\n{SENDER_NAME}")
        print(f"No letters for {label}")
        return gmail
    name = f"Yahrzeit_Letters_{y}_{m:02d}_{calendar.month_name[m]}.pdf"
    path = os.path.join(os.environ.get("RUNNER_TEMP", "/tmp"), name)
    pages = build_pdf(hits, today, path)
    if pages != len(hits):
        raise JobError(f"PDF has {pages} pages but there are {len(hits)} letters (a letter ran onto a second page).")
    saved = "skipped"
    if not a.no_drive:
        try:
            upload_pdf(drive, path, name)
            saved = "saved"
        except Exception as e:  # keep going, mention it
            saved = f"NOT saved ({e})"
    if not a.no_email:
        send_mail(gmail, to, name,
                  f"The {pages}-page PDF packet for the {label} Yahrzeit mailing, processed on "
                  f"{fmt_long(today)}, is attached.\n\nWarm regards,\n{SENDER_NAME}", attach=path)
    print(f"{pages} letters, {name}, to {', '.join(to) if not a.no_email else '(no email)'}, Drive copy {saved}")
    return gmail


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--month", help="target month as YYYY-MM (default: next month, New York time)")
    ap.add_argument("--only-me", action="store_true", help="email only the ERROR_TO address")
    ap.add_argument("--local", help="read this local xlsx instead of Google Drive")
    ap.add_argument("--no-email", action="store_true")
    ap.add_argument("--no-drive", action="store_true", help="do not save the PDF copy to Drive")
    a = ap.parse_args()
    today = dt.datetime.now(TZ).date()
    if a.month:
        y, m = map(int, a.month.split("-"))
    else:
        y, m = (today.year + (today.month == 12), today.month % 12 + 1)
    label = f"{calendar.month_name[m]} {y}"
    try:
        run(a, today, y, m, label)
    except Exception as e:
        err = f"{e}\n\n{traceback.format_exc()}"
        print(err, file=sys.stderr)
        try:
            _, gmail = google_services()
            send_mail(gmail, [ME], f"Yahrzeit letters job FAILED - {label}",
                      f"The job failed with this error:\n\n{err}\n\nNo letters email was sent to the recipients.")
        except Exception as e2:
            print(f"Could not send the failure email either: {e2}", file=sys.stderr)
        sys.exit(1)


if __name__ == "__main__":
    main()
