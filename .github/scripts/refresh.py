"""Build the public archive from a private Google Sheets XLSX export."""
import collections, datetime as dt, io, json, os, re, urllib.parse, zipfile
from pathlib import Path
import openpyxl
from google.oauth2.service_account import Credentials
from google.auth.transport.requests import AuthorizedSession

secret = os.environ["GOOGLE_SERVICE_ACCOUNT_JSON"]
sheet_id = os.environ["GOOGLE_SHEET_ID"]
if not re.fullmatch(r"[A-Za-z0-9_-]+", sheet_id):
    raise SystemExit("Invalid spreadsheet ID")
credentials = Credentials.from_service_account_info(json.loads(secret), scopes=["https://www.googleapis.com/auth/drive.readonly"])
with AuthorizedSession(credentials) as session:
    response = session.get("https://www.googleapis.com/drive/v3/files/" + sheet_id + "/export",
        params={"mimeType":"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"}, timeout=90)
    if not response.ok:
        raise SystemExit("Drive export failed: HTTP " + str(response.status_code))
    payload = response.content
if not zipfile.is_zipfile(io.BytesIO(payload)):
    raise SystemExit("Invalid XLSX export")
workbook = openpyxl.load_workbook(io.BytesIO(payload), data_only=True)
def txt(value):
    return str(value).strip() if value is not None else ""
def link(cell):
    u = txt(cell.hyperlink.target if cell.hyperlink else cell.value)
    try:
        p = urllib.parse.urlsplit(u)
        if p.scheme == "https" and p.hostname in {"youtube.com","www.youtube.com","youtu.be","m.youtube.com","twitch.tv","www.twitch.tv"} and not p.username and not p.password:
            return u
    except ValueError:
        pass
    return ""
def date(value):
    if isinstance(value, dt.date):
        return value.strftime("%Y-%m-%d")
    m = re.search(r"(?<!\d)(20\d{2})[-_](\d{2})[-_](\d{2})(?!\d)",txt(value))
    if m:
        try:
            return dt.date(*map(int,m.groups())).isoformat()
        except ValueError:
            pass
    return ""
streams, playlists, yearlinks = [], [], {}
for ws in workbook:
    if ws.sheet_state != "visible":
        continue
    if re.fullmatch(r"20\d{2}",ws.title):
        year = int(ws.title)
        dc = 3 if year in (2015,2020,2021) else 2
        lc = dc + 1
        for row in ws.iter_rows(min_row=1,max_row=5,max_col=10):
            values = [txt(c.value).lower() for c in row]
            if values[0] in ("game","stream content"):
                dc = next((i for i,v in enumerate(values) if v in ("filename","date/filename","date")),dc)
                lc = next((i for i,v in enumerate(values) if v in ("vod","video links","video link")),lc)
                break
        for row in ws.iter_rows(max_col=max(dc+1,lc+1,5)):
            name, genre = txt(row[0].value), txt(row[1].value)
            if not name or name.lower() in ("game","stream content"):
                continue
            if "youtube stream playlist" in name.lower():
                if link(row[0]): yearlinks[year] = link(row[0])
                continue
            streams.append(dict(t=name,g=genre,y=year,d=date(row[dc].value),u=link(row[lc])))
    elif ws.title == "Playthrough Playlists":
        for row in ws.iter_rows(min_row=2,max_col=5):
            if txt(row[0].value):
                playlists.append(dict(t=txt(row[0].value),p=txt(row[1].value),u=link(row[2]),s={"Y":"Complete","N":"Incomplete"}.get(txt(row[3].value).upper(),"Not specified")))
genres = collections.defaultdict(collections.Counter)
for row in streams:
    if row["g"]: genres[row["g"].casefold()][row["g"]] += 1
for row in streams:
    if row["g"]: row["g"] = genres[row["g"].casefold()].most_common(1)[0][0]
html = Path("index.html").read_text(encoding="utf-8")
pattern = r'(<script[^>]+id="data"[^>]*>)(.*?)(</script>)'
match = re.search(pattern,html,re.S)
if not match:
    raise SystemExit("Archive data block missing")
old = json.loads(match.group(2))
if len(streams) < max(3500, int(len(old["streams"])*0.95)) or len(playlists) < max(1,int(len(old["playlists"])*0.95)):
    raise SystemExit("Archive size validation failed; no deployment")
if not set(r["y"] for r in old["streams"]).issubset({r["y"] for r in streams}):
    raise SystemExit("Year coverage validation failed; no deployment")
data = dict(streams=streams,playlists=playlists,yearlinks=yearlinks,snapshot=dt.datetime.now(dt.timezone.utc).isoformat())
new = json.dumps(data,ensure_ascii=False,separators=(",",":")).replace("<",r"\u003c")
html = re.sub(pattern,lambda m: m.group(1)+new+m.group(3),html,count=1,flags=re.S)
if sheet_id in html or "-----BEGIN PRIVATE KEY-----" in html or "https://www.youtube.com/@StruggleNationGaming" not in html:
    raise SystemExit("Public output validation failed")
Path("_site").mkdir(exist_ok=True)
Path("_site/index.html").write_text(html,encoding="utf-8")
print(f"Validated {len(streams)} archive entries and {len(playlists)} playlists.")
