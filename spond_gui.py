"""
Spond Uploader — Engadin Nordic
Web-GUI: startet automatisch im Browser, kein Installationsaufwand.
Starten: python3 spond_gui.py  (oder Doppelklick auf Windows)
"""

import sys, re, datetime, unicodedata, asyncio, threading, json, os
import tempfile, webbrowser

# SSL-Zertifikate für PyInstaller-Bundle setzen
try:
    import certifi
    os.environ["SSL_CERT_FILE"] = certifi.where()
    os.environ["REQUESTS_CA_BUNDLE"] = certifi.where()
except ImportError:
    pass
from http.server import HTTPServer, BaseHTTPRequestHandler
from urllib.parse import urlparse, parse_qs

# ══════════════════════════════════════════════════════════════
#  KONFIGURATION
# ══════════════════════════════════════════════════════════════

SPOND_EMAIL    = ""  # wird via Login-Formular gesetzt
SPOND_PASSWORT = ""
GRUPPE_ID_HAUPT = "2A4B3E627508426F8DE405FC18F51ADD"
UNTERGRUPPE_IDS = {
    "Elite Profis":  "EE0D7B4374E3409EB54DFA81C7B0E31F",
    "RLZ EN JUN":    "F4FCB6BF068947218E02932981259A4A",
    "3G+":           "72E68464391F434AA1EF010EAE02702B",
    "Kraft 5F 6G 7G":"32E68FA69D9747EF9543FA2498244E00",
    "Biathlon":      "DB8DE88EEB1D430D92E0BF86C5E29999",
    "RLZ EN U14U16": "21488B7165CF4B2296D11C8AEF9E8F5A",
}

# ══════════════════════════════════════════════════════════════
#  LOGIK
# ══════════════════════════════════════════════════════════════

def wer_zu_spond_gruppen(wer_zelle):
    if not wer_zelle or not wer_zelle.strip():
        return []
    wer = wer_zelle.strip().lower()
    if "ssp" in wer:
        return []
    ziele = []
    if re.search(r'rlz\s*en', wer) and "jun" not in wer:
        ziele.append(("Hauptgruppe", None))
    if "elite" in wer or "profi" in wer:
        ziele.append(("Elite Profis", UNTERGRUPPE_IDS["Elite Profis"]))
    if "jun" in wer and "rlz" in wer:
        ziele.append(("RLZ EN JUN", UNTERGRUPPE_IDS["RLZ EN JUN"]))
    if re.search(r'3g', wer) and "u14" not in wer and "u16" not in wer:
        ziele.append(("3G+", UNTERGRUPPE_IDS["3G+"]))
    if "5f" in wer or "6g" in wer:
        ziele.append(("Kraft 5F 6G 7G", UNTERGRUPPE_IDS["Kraft 5F 6G 7G"]))
    if "u14" in wer or "u16" in wer:
        ziele.append(("RLZ EN U14U16", UNTERGRUPPE_IDS["RLZ EN U14U16"]))
    if any(uid is None for (_, uid) in ziele):
        ziele = [(l, u) for (l, u) in ziele if u is None]
    seen = set()
    ziele = [(l, u) for (l, u) in ziele if (l, u) not in seen and not seen.add((l, u))]
    return ziele

def startjahr_bestimmen(ws):
    """Jahr des ersten Datums im Plan.

    Quelle: Titel (z.B. "Januar 2027"), sonst echte Excel-Daten, sonst das Jahr,
    in dem das erste Datum am nächsten bei heute liegt.
    """
    werte = [z[1] for z in ws.iter_rows(min_row=4, values_only=True) if len(z) > 1]
    # 2000 ist ein Schaltjahr, damit wird auch der 29.02. erkannt
    daten = [d for d in (parse_datum(w, 2000) for w in werte) if d]

    titel = " ".join(str(v) for z in ws.iter_rows(min_row=1, max_row=2, values_only=True)
                     for v in z if v is not None)
    jahre = re.findall(r'\b20\d{2}\b', titel)
    if jahre:
        # Das letzte Jahr im Titel gehört zum Ende des Plans
        wechsel = sum(ist_jahreswechsel(a, b) for a, b in zip(daten, daten[1:]))
        return int(jahre[-1]) - wechsel
    for w in werte:
        if isinstance(w, (datetime.date, datetime.datetime)):
            return w.year
    heute = datetime.date.today()
    if not daten:
        return heute.year
    monat = daten[0].month
    return min((heute.year - 1, heute.year, heute.year + 1),
               key=lambda j: abs((datetime.date(j, monat, 15) - heute).days))

def ist_jahreswechsel(vorher, nachher):
    """True, wenn zwischen zwei Plan-Daten ein Jahreswechsel liegt (z.B. Dez -> Jan)."""
    return vorher.month - nachher.month > 6

def spond_zeit(dt):
    """Schweizer Ortszeit mit korrektem Offset (Sommerzeit +02:00, Winterzeit +01:00)."""
    def letzter_sonntag(monat):
        d = datetime.datetime(dt.year, monat, 31)
        return d - datetime.timedelta(days=(d.weekday() + 1) % 7)
    beginn = letzter_sonntag(3).replace(hour=2)
    ende   = letzter_sonntag(10).replace(hour=3)
    return dt.strftime("%Y-%m-%dT%H:%M:%S") + ("+02:00" if beginn <= dt < ende else "+01:00")

def parse_datum(cell_val, jahr):
    if cell_val is None:
        return None
    if isinstance(cell_val, (datetime.date, datetime.datetime)):
        return datetime.date(jahr, cell_val.month, cell_val.day)
    s = str(cell_val).strip()
    m = re.match(r'^(\d{1,2})\.(\d{2})', s)
    if m:
        t, mo = int(m.group(1)), int(m.group(2))
        if 1 <= mo <= 12 and 1 <= t <= 31:
            return datetime.date(jahr, mo, t)
    return None

def excel_einlesen(pfad):
    from openpyxl import load_workbook
    wb = load_workbook(pfad)
    ws = wb.active

    # Jahr automatisch erkennen
    jahr = startjahr_bestimmen(ws)
    jetzt = datetime.datetime.now()

    # Trainer-Spalten dynamisch aus Zeile 3 lesen (ab Spalte 6, alle nicht-leeren)
    trainer_zeile = list(ws.iter_rows(min_row=3, max_row=3, values_only=True))[0]
    trainer_spalten = [i for i in range(6, len(trainer_zeile)) if trainer_zeile[i]]
    # Bemerkung = erste Spalte nach den Trainer-Spalten
    bemerkung_spalte = (max(trainer_spalten) + 1) if trainer_spalten else 17

    events, uebersprungen, aktuelles_datum = [], [], None

    for zeile in ws.iter_rows(min_row=4, values_only=True):
        datum_wert, zeit_str, training = zeile[1], zeile[2], zeile[3]
        ort, gruppe_wer = zeile[4], zeile[5]
        bemerkung = zeile[bemerkung_spalte] if len(zeile) > bemerkung_spalte else None
        geparstes = parse_datum(datum_wert, jahr)
        if geparstes:
            if aktuelles_datum and ist_jahreswechsel(aktuelles_datum, geparstes):
                jahr += 1
                geparstes = parse_datum(datum_wert, jahr)
            aktuelles_datum = geparstes
        if not training or not zeit_str or not aktuelles_datum:
            continue
        tm = re.match(r'(\d{1,2}):(\d{2})-(\d{1,2}):(\d{2})', str(zeit_str))
        if not tm:
            continue
        start = datetime.datetime(aktuelles_datum.year, aktuelles_datum.month, aktuelles_datum.day,
                                  int(tm.group(1)), int(tm.group(2)))
        ende  = datetime.datetime(aktuelles_datum.year, aktuelles_datum.month, aktuelles_datum.day,
                                  int(tm.group(3)), int(tm.group(4)))
        trainer = [trainer_zeile[i] for i in trainer_spalten
                   if i < len(zeile) and zeile[i] == 'x']
        ziele = wer_zu_spond_gruppen(gruppe_wer)
        if not ziele:
            grund = "SSP" if gruppe_wer and "ssp" in gruppe_wer.lower() else \
                    "Biathlon (bereits in Spond)" if gruppe_wer and "biathlon" in gruppe_wer.lower() else \
                    "keine Gruppe" if not gruppe_wer or not gruppe_wer.strip() else \
                    f"unbekannte Gruppe: {(gruppe_wer or '').strip()}"
            uebersprungen.append({"datum": aktuelles_datum, "titel": training.strip(),
                                   "wer": (gruppe_wer or "").strip(), "grund": grund})
            continue
        beschreibung_teile = []
        if trainer:   beschreibung_teile.append(f"Trainer: {', '.join(trainer)}")
        if bemerkung: beschreibung_teile.append(str(bemerkung))
        # Alle Untergruppen in einem Event zusammenführen
        gr = {"id": GRUPPE_ID_HAUPT}
        untergruppen = [uid for (_, uid) in ziele if uid is not None]
        if untergruppen:
            gr["subGroups"] = [{"id": uid} for uid in untergruppen]
        label = " / ".join(l for (l, _) in ziele)
        events.append({
            "_titel": training.strip(), "_datum": aktuelles_datum,
            "_spond_label": label, "_trainer_namen": trainer,
            "heading": training.strip(),
            "startTimestamp": spond_zeit(start),
            "endTimestamp":   spond_zeit(ende),
            "location":  {"feature": (ort or "").strip()},
            "description": "\n".join(beschreibung_teile),
            "recipients": {"group": gr},
            "autoReminderType": "REMIND_48H_BEFORE",
            "type": "EVENT", "visibility": "INVITEES",
        })
        # Spond lehnt Antwortfristen in der Vergangenheit ab: bei Trainings in den
        # nächsten 24h weglassen. Vergangene Trainings sollen weiterhin abgelehnt werden.
        frist = start - datetime.timedelta(hours=24)
        if not (frist <= jetzt < start):
            events[-1]["rsvpDate"] = spond_zeit(frist)
    return events, uebersprungen

def _norm(t):
    return unicodedata.normalize("NFD", t.lower()).encode("ascii", "ignore").decode()

async def spond_verbinden(email=None, passwort=None):
    from spond import spond as spond_lib
    s = spond_lib.Spond(username=email or SPOND_EMAIL, password=passwort or SPOND_PASSWORT)
    gruppe = await s.get_group(GRUPPE_ID_HAUPT)
    auth_token = getattr(s, "auth", None) or getattr(s, "token", None) or getattr(s, "_token", None)
    name_map, id_map = {}, {}
    for m in gruppe.get("members", []):
        vn = (m.get("firstName") or "").strip()
        nn = (m.get("lastName") or "").strip()
        fullname = f"{vn} {nn}".strip()
        pid = m.get("profile", {}).get("id")
        name_map[_norm(fullname)] = fullname
        name_map[_norm(vn)] = fullname
        if pid:
            id_map[_norm(fullname)] = pid
            id_map[_norm(vn)] = pid
    return s, auth_token, name_map, id_map

def trainer_aufloesen_namen(namen, name_map):
    result = []
    for name in namen:
        key = _norm(name.strip())
        if key in name_map:
            result.append(name_map[key])
        else:
            for k, v in name_map.items():
                if key == k.split()[0]:
                    result.append(v)
                    break
    return result

def trainer_aufloesen_ids(namen, id_map):
    result = []
    for name in namen:
        key = _norm(name.strip())
        if key in id_map:
            result.append(id_map[key])
        else:
            for k, pid in id_map.items():
                if key == k.split()[0]:
                    result.append(pid)
                    break
    return result

# ══════════════════════════════════════════════════════════════
#  HTML
# ══════════════════════════════════════════════════════════════

HTML = """<!DOCTYPE html>
<html lang="de">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Spond Uploader</title>
<style>
  * { box-sizing: border-box; margin: 0; padding: 0; }
  body { font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", sans-serif;
         background: #0f0f1a; color: #e0e0e0; min-height: 100vh; }
  header { background: #1a5276; padding: 18px 24px;
           font-size: 1.3rem; font-weight: 700; color: white;
           display: flex; align-items: center; justify-content: space-between; }
  #btn-quit { background: transparent; border: 1px solid rgba(255,255,255,.4);
              color: white; font-size: 0.85rem; font-weight: 500;
              padding: 6px 16px; border-radius: 6px; cursor: pointer; }
  #btn-quit:hover { background: rgba(255,255,255,.15); opacity: 1; }
  .container { max-width: 960px; margin: 0 auto; padding: 20px; }
  .card { background: #1a1a2e; border-radius: 10px; padding: 20px; margin-bottom: 16px; }
  label { font-size: 0.85rem; color: #aaa; display: block; margin-bottom: 5px; margin-top: 12px; }
  label:first-child { margin-top: 0; }
  input[type=text], input[type=email], input[type=password], input[type=file] {
    width: 100%; background: #0f0f1a; color: #e0e0e0;
    border: 1px solid #333; border-radius: 6px; padding: 9px 12px;
    font-size: 0.95rem; outline: none; }
  input:focus { border-color: #2980b9; }
  .row2 { display: grid; grid-template-columns: 1fr 1fr; gap: 12px; }
  .btn-row { display: flex; gap: 12px; flex-wrap: wrap; margin-top: 18px; }
  button { padding: 10px 28px; border: none; border-radius: 7px; font-size: 1rem;
           font-weight: 600; cursor: pointer; transition: opacity .15s; }
  button:hover { opacity: .85; }
  button:disabled { opacity: .4; cursor: default; }
  #btn-vorschau { background: #2980b9; color: white; }
  #btn-upload   { background: #27ae60; color: white; }
  #status { font-size: 0.9rem; color: #85c1e9; padding: 6px 0; min-height: 24px; }
  #output { background: #0d0d1a; border-radius: 8px; padding: 16px;
            font-family: "Courier New", monospace; font-size: 0.88rem;
            white-space: pre-wrap; min-height: 300px; max-height: 52vh;
            overflow-y: auto; border: 1px solid #222; }
  .ok   { color: #2ecc71; }
  .warn { color: #f39c12; }
  .err  { color: #e74c3c; }
  .info { color: #85c1e9; }
  .head { color: #ffffff; font-weight: bold; }
  #confirm-overlay { display:none; position:fixed; inset:0; background:rgba(0,0,0,.7);
    z-index:100; align-items:center; justify-content:center; }
  #confirm-overlay.show { display:flex; }
  .confirm-box { background:#1a1a2e; border-radius:12px; padding:32px;
    max-width:420px; text-align:center; }
  .confirm-box h2 { margin-bottom:12px; }
  .confirm-box p  { color:#aaa; margin-bottom:24px; font-size:.95rem; }
  .confirm-btns { display:flex; gap:12px; justify-content:center; }
</style>
</head>
<body>
<header>
  <span>Spond Uploader — Engadin Nordic</span>
  <button id="btn-quit" onclick="beenden()">Beenden</button>
</header>
<div class="container">
  <div class="card">
    <div class="row2">
      <div>
        <label>Spond E-Mail</label>
        <input type="email" id="email" placeholder="name@example.com" autocomplete="email">
      </div>
      <div>
        <label>Spond Passwort</label>
        <input type="password" id="passwort" placeholder="Passwort" autocomplete="current-password">
      </div>
    </div>
    <label>Excel-Datei (Monatsplanung)</label>
    <input type="file" id="excel-file" accept=".xlsx,.xls">
    <div class="btn-row">
      <button id="btn-vorschau" onclick="vorschau()">Vorschau</button>
      <button id="btn-upload"   onclick="uploadBestaetigen()">Hochladen</button>
    </div>
    <div id="status">Bereit.</div>
  </div>
  <div class="card">
    <div id="output"><span class="info">E-Mail, Passwort und Datei auswaehlen, dann Vorschau klicken...</span></div>
  </div>
</div>

<div id="confirm-overlay">
  <div class="confirm-box">
    <h2>Hochladen bestaetigen</h2>
    <p id="confirm-text">Alle Events jetzt in Spond hochladen?</p>
    <div class="confirm-btns">
      <button style="background:#555;color:white" onclick="closeConfirm()">Abbrechen</button>
      <button style="background:#27ae60;color:white" onclick="hochladen()">Ja, hochladen</button>
    </div>
  </div>
</div>

<script>
let _session = null;

function setStatus(msg) { document.getElementById('status').textContent = msg; }
function setBtns(disabled) {
  document.getElementById('btn-vorschau').disabled = disabled;
  document.getElementById('btn-upload').disabled = disabled;
}
function clearOutput() { document.getElementById('output').innerHTML = ''; }
function appendLine(text, cls) {
  const el = document.getElementById('output');
  const span = document.createElement('span');
  if (cls) span.className = cls;
  span.textContent = text + '\\n';
  el.appendChild(span);
  el.scrollTop = el.scrollHeight;
}

function validate() {
  const email    = document.getElementById('email').value.trim();
  const passwort = document.getElementById('passwort').value;
  const file     = document.getElementById('excel-file').files[0];
  if (!email)    { alert('Bitte Spond E-Mail eingeben.');    return false; }
  if (!passwort) { alert('Bitte Spond Passwort eingeben.');  return false; }
  if (!file)     { alert('Bitte Excel-Datei auswaehlen.');   return false; }
  return true;
}

async function upload() {
  const email    = document.getElementById('email').value.trim();
  const passwort = document.getElementById('passwort').value;
  const file     = document.getElementById('excel-file').files[0];
  const fd = new FormData();
  fd.append('file', file);
  fd.append('email', email);
  fd.append('passwort', passwort);
  const r = await fetch('/upload', { method: 'POST', body: fd });
  const d = await r.json();
  if (!d.ok) { alert(d.error || 'Upload fehlgeschlagen.'); return null; }
  return d.session;
}

function streamSSE(endpoint, session, onDone) {
  const es = new EventSource(endpoint + '?session=' + encodeURIComponent(session));
  es.onmessage = e => {
    const d = JSON.parse(e.data);
    if (d.done) { es.close(); setBtns(false); onDone(d.text); return; }
    appendLine(d.text, d.cls);
  };
  es.onerror = () => { es.close(); setBtns(false); setStatus('Verbindungsfehler.'); };
}

async function vorschau() {
  if (!validate()) return;
  clearOutput();
  setBtns(true);
  setStatus('Wird vorbereitet...');
  _session = await upload();
  if (!_session) { setBtns(false); return; }
  setStatus('Verbinde mit Spond...');
  streamSSE('/vorschau', _session, () => setStatus('Vorschau fertig — Hochladen klicken wenn alles stimmt.'));
}

function uploadBestaetigen() {
  if (!validate()) return;
  const fname = document.getElementById('excel-file').files[0].name;
  document.getElementById('confirm-text').textContent =
    'Alle Events aus "' + fname + '" jetzt in Spond hochladen?';
  document.getElementById('confirm-overlay').classList.add('show');
}
function closeConfirm() { document.getElementById('confirm-overlay').classList.remove('show'); }

async function beenden() {
  if (!confirm('Spond Uploader beenden?')) return;
  await fetch('/quit', { method: 'POST' }).catch(() => {});
  document.body.innerHTML = '<div style="display:flex;align-items:center;justify-content:center;height:100vh;font-family:sans-serif;color:#aaa;background:#0f0f1a"><p>Spond Uploader wurde beendet. Dieser Tab kann geschlossen werden.</p></div>';
}

async function hochladen() {
  closeConfirm();
  clearOutput();
  setBtns(true);
  setStatus('Wird vorbereitet...');
  _session = await upload();
  if (!_session) { setBtns(false); return; }
  setStatus('Lade in Spond hoch...');
  streamSSE('/hochladen', _session, msg => setStatus(msg));
}
</script>
</body>
</html>"""

# ══════════════════════════════════════════════════════════════
#  HTTP SERVER
# ══════════════════════════════════════════════════════════════

_tmp_dir  = tempfile.mkdtemp()
_sessions = {}  # session_id -> {"email": ..., "passwort": ..., "pfad": ...}

def sse_line(text, cls="", done=False):
    data = json.dumps({"text": text, "cls": cls, "done": done})
    return f"data: {data}\n\n".encode()

def run_vorschau(pfad, write, email=None, passwort=None):
    async def _run():
        from collections import Counter
        write(sse_line("Excel wird gelesen...", "info"))
        events, uebersprungen = excel_einlesen(pfad)
        write(sse_line(f"{len(events)} Events, {len(uebersprungen)} uebersprungen.\n", "info"))
        write(sse_line("Verbinde mit Spond...", "info"))
        s, _, name_map, _ = await spond_verbinden(email, passwort)
        await s.clientsession.close()
        write(sse_line("Verbunden.\n", "ok"))
        for event in events:
            event["_trainer_spond"] = trainer_aufloesen_namen(event.get("_trainer_namen", []), name_map)

        write(sse_line("=" * 68, "head"))
        write(sse_line(f"  VORSCHAU  —  {len(events)} Events", "head"))
        write(sse_line("=" * 68, "head"))
        letztes_datum = None
        for e in events:
            if e["_datum"] != letztes_datum:
                wt = ["Mo","Di","Mi","Do","Fr","Sa","So"][e["_datum"].weekday()]
                write(sse_line(f"\n  {wt}, {e['_datum'].strftime('%d.%m.%Y')}", "head"))
                letztes_datum = e["_datum"]
            start  = e["startTimestamp"][11:16]
            end_   = e["endTimestamp"][11:16]
            tr     = ", ".join(e.get("_trainer_spond") or []) or "—"
            write(sse_line(f"    {start}-{end_}  {e['_titel'][:28]:<28}  -> {e['_spond_label']:<18}  Trainer: {tr}", "ok"))

        write(sse_line(f"\n{'—'*68}", "head"))
        write(sse_line("  Verteilung:", "head"))
        stats = Counter(e["_spond_label"] for e in events)
        for gruppe, anzahl in sorted(stats.items(), key=lambda x: -x[1]):
            write(sse_line(f"    {gruppe:<20} {anzahl:>3}x", "info"))

        if uebersprungen:
            write(sse_line(f"\n{'—'*68}", "head"))
            write(sse_line(f"  {len(uebersprungen)} uebersprungene Trainings:", "warn"))
            letztes_datum = None
            for e in uebersprungen:
                if e["datum"] != letztes_datum:
                    wt = ["Mo","Di","Mi","Do","Fr","Sa","So"][e["datum"].weekday()]
                    write(sse_line(f"\n  {wt}, {e['datum'].strftime('%d.%m.%Y')}", "warn"))
                    letztes_datum = e["datum"]
                write(sse_line(f"    {e['titel'][:38]:<38}  ({e['wer']})  -> {e['grund']}", "warn"))

        write(sse_line(f"\n{'='*68}", "head"))
        write(sse_line("  Bereit — 'Hochladen' klicken.", "info"))
        write(sse_line("", done=True))

    if sys.platform == "win32":
        asyncio.set_event_loop_policy(asyncio.WindowsSelectorEventLoopPolicy())
    asyncio.run(_run())

def run_hochladen(pfad, write, email=None, passwort=None):
    async def _run():
        write(sse_line("Excel wird gelesen...", "info"))
        events, _ = excel_einlesen(pfad)
        write(sse_line(f"{len(events)} Events vorbereitet.\n", "info"))
        write(sse_line("Verbinde mit Spond...", "info"))
        s, auth_token, name_map, id_map = await spond_verbinden(email, passwort)
        write(sse_line("Verbunden.\n", "ok"))
        post_headers = {"Authorization": f"Bearer {auth_token}"}
        erfolgreich = fehler = 0

        for i, event in enumerate(events, 1):
            api_event = {k: v for k, v in event.items() if not k.startswith("_")}
            owner_ids = trainer_aufloesen_ids(event.get("_trainer_namen", []), id_map)
            if owner_ids:
                api_event["owners"] = [{"id": pid} for pid in owner_ids]
            datum_str = event["_datum"].strftime("%d.%m.")
            label     = event["_spond_label"]
            titel     = event["_titel"][:30]
            try:
                response = await s.clientsession.post(
                    "https://api.spond.com/core/v1/sponds",
                    json=api_event, headers=post_headers)
                body_text = await response.text()
                if response.status in (200, 201):
                    write(sse_line(f"  [{i:02d}/{len(events)}]  {datum_str}  {titel:<30}  -> {label}", "ok"))
                    erfolgreich += 1
                else:
                    write(sse_line(f"  [{i:02d}/{len(events)}]  {datum_str}  {titel}  FEHLER {response.status}: {body_text[:80]}", "err"))
                    fehler += 1
            except Exception as e:
                write(sse_line(f"  [{i:02d}/{len(events)}]  {titel}: {e}", "err"))
                fehler += 1
            await asyncio.sleep(0.4)

        await s.clientsession.close()
        write(sse_line(f"\n{'='*60}", "head"))
        write(sse_line(f"  Erfolgreich: {erfolgreich}", "ok"))
        if fehler:
            write(sse_line(f"  Fehler:      {fehler}", "err"))
        write(sse_line(f"{'='*60}", "head"))
        summary = f"Fertig: {erfolgreich} hochgeladen" + (f", {fehler} Fehler" if fehler else "")
        write(sse_line(summary, done=True))

    if sys.platform == "win32":
        asyncio.set_event_loop_policy(asyncio.WindowsSelectorEventLoopPolicy())
    asyncio.run(_run())


class Handler(BaseHTTPRequestHandler):
    def log_message(self, *a): pass  # kein Serverlog im Terminal

    def do_GET(self):
        parsed = urlparse(self.path)
        path   = parsed.path
        params = parse_qs(parsed.query)

        if path == "/":
            self._html(HTML)
        elif path in ("/vorschau", "/hochladen"):
            sid  = params.get("session", [None])[0]
            sess = _sessions.get(sid)
            if not sess:
                self._text("Session ungueltig", 400); return
            pfad = sess["pfad"]
            if not os.path.exists(pfad):
                self._text("Datei nicht gefunden", 404); return
            self.send_response(200)
            self.send_header("Content-Type", "text/event-stream")
            self.send_header("Cache-Control", "no-cache")
            self.send_header("Access-Control-Allow-Origin", "*")
            self.end_headers()
            def write(data):
                try: self.wfile.write(data); self.wfile.flush()
                except: pass
            fn = run_vorschau if path == "/vorschau" else run_hochladen
            try:
                fn(pfad, write, sess["email"], sess["passwort"])
            except Exception as e:
                write(sse_line(f"Fehler: {e}", "err"))
                write(sse_line("", done=True))
        else:
            self._text("Not found", 404)

    def do_POST(self):
        if self.path == "/quit":
            self._text("bye")
            threading.Thread(target=self.server.shutdown).start()
            return
        if self.path == "/upload":
            import uuid
            from email.parser import BytesFeedParser
            from email.policy import compat32
            content_type   = self.headers.get("Content-Type", "")
            content_length = int(self.headers.get("Content-Length", 0))
            boundary_match = re.search(r'boundary=([^\s;]+)', content_type)
            if not boundary_match:
                self._json({"ok": False, "error": "Ungültiger Content-Type"}); return
            boundary = boundary_match.group(1).strip('"')
            raw_data = self.rfile.read(content_length)
            msg_data = f"Content-Type: multipart/form-data; boundary={boundary}\r\n\r\n".encode() + raw_data
            parser = BytesFeedParser(policy=compat32)
            parser.feed(msg_data)
            msg = parser.close()
            form = {}
            for part in msg.get_payload():
                if isinstance(part, str): continue
                cd = part.get("Content-Disposition", "")
                m = re.search(r'name="([^"]+)"', cd)
                if m: form[m.group(1)] = part.get_payload(decode=True)
            file_data = form.get("file")
            email     = (form.get("email")    or b"").decode()
            passwort  = (form.get("passwort") or b"").decode()
            if file_data is None or not email or not passwort:
                self._json({"ok": False, "error": "Datei, Email und Passwort benoetigt"}); return
            tmp = os.path.join(_tmp_dir, "upload.xlsx")
            with open(tmp, "wb") as f:
                f.write(file_data)
            sid = str(uuid.uuid4())
            _sessions[sid] = {"email": email, "passwort": passwort, "pfad": tmp}
            self._json({"ok": True, "session": sid})
        else:
            self._text("Not found", 404)

    def _html(self, body):
        b = body.encode()
        self.send_response(200)
        self.send_header("Content-Type", "text/html; charset=utf-8")
        self.send_header("Content-Length", len(b))
        self.end_headers()
        self.wfile.write(b)

    def _json(self, obj):
        b = json.dumps(obj).encode()
        self.send_response(200)
        self.send_header("Content-Type", "application/json")
        self.send_header("Content-Length", len(b))
        self.end_headers()
        self.wfile.write(b)

    def _text(self, msg, code=200):
        b = msg.encode()
        self.send_response(code)
        self.send_header("Content-Type", "text/plain")
        self.send_header("Content-Length", len(b))
        self.end_headers()
        self.wfile.write(b)


# ══════════════════════════════════════════════════════════════

PORT = 8471

class ReuseHTTPServer(HTTPServer):
    allow_reuse_address = True

def start():
    # Falls Port noch belegt, alten Prozess beenden
    import socket
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as sock:
        if sock.connect_ex(("127.0.0.1", PORT)) == 0:
            import subprocess, sys
            subprocess.call(f"kill $(lsof -ti:{PORT}) 2>/dev/null || true", shell=True)
            import time; time.sleep(0.5)
    server = ReuseHTTPServer(("127.0.0.1", PORT), Handler)
    url = f"http://127.0.0.1:{PORT}"
    print(f"\n  Spond Uploader gestartet: {url}")
    print("  Browser oeffnet sich automatisch...")
    print("  Zum Beenden: Ctrl+C\n")
    threading.Timer(0.8, lambda: webbrowser.open(url)).start()
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("\n  Beendet.")

if __name__ == "__main__":
    start()
