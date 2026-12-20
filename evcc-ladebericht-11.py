#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
evcc-Ladebericht -> A4-PDF  (nur Python-Standardbibliothek, keine Installation nötig)

Version 1.1
20.12.2026
BraweProg2

Ablauf:
  1. Programm starten:  python evcc_ladebericht.py
  2. xlsx / csv / json aus dem evcc-Export auswählen
  3. Monat, Fahrer, Ladepunkt, Kennung, Fahrzeug, Preis prüfen/auswählen
  4. "PDF erstellen" -> Ladebericht (A4) im Quellverzeichnis

Gespeichert wird neben der Importdatei die Datei  evcc_ladebericht_daten.json
(letzte Auswahl + Fenstergröße + Prüfsummen der erzeugten PDFs). Fehlt sie,
wird sie angelegt.

Neu in 1.1:
  - PDFs werden mit einem PDF-Standardsicherheitshandler geschützt (RC4-128,
    /P -1340): Anzeigen und Drucken erlaubt, Ändern/Kopieren gesperrt.
    Die Datei lässt sich ohne Passwort öffnen (nur Owner-Passwort).
  - Die Datei erhält zusätzlich das Schreibschutz-Attribut (read-only).
  - SHA-256 jeder erzeugten PDF wird in der Datendatei gespeichert;
    "PDF prüfen" erkennt nachträgliche Veränderungen.
"""

import os
import re
import csv
import json
import hashlib
import zipfile
import xml.etree.ElementTree as ET
from datetime import datetime, timedelta

import tkinter as tk
from tkinter import ttk, filedialog, messagebox

# ----------------------------------------------------------------------------
# Konstanten / Hilfsfunktionen
# ----------------------------------------------------------------------------

MONATS_KURZ = ["Jan", "Feb", "Mär", "Apr", "Mai", "Jun",
               "Jul", "Aug", "Sep", "Okt", "Nov", "Dez"]
MONATS_LANG = ["Januar", "Februar", "März", "April", "Mai", "Juni",
               "Juli", "August", "September", "Oktober", "November", "Dezember"]

DATA_FILENAME = "evcc_ladebericht_daten.json"

A4W, A4H = 595.28, 841.89
MARGIN = 48.0

# /P -1340: Drucken (Bit 3) + Drucken hoher Auflösung (Bit 12) + Extraktion
# für Barrierefreiheit (Bit 10); Ändern, Kopieren, Anmerkungen, Formulare
# und Zusammenfügen sind gesperrt; reservierte Bits wie vorgeschrieben gesetzt.
PERMS_PRINT_ONLY = -1340

# Fester Owner-Passwortwert (nur nötig, um die Berechtigungen zu ändern;
# zum Öffnen/Anzeigen/Drucken ist kein Passwort erforderlich).
OWNER_PASSWORD = "evcc-ladebericht"


def norm_header(s):
    s = (s or "").strip().lower()
    s = re.sub(r"\(.*?\)", "", s)
    return re.sub(r"[\s_]+", "", s)


def parse_float(v):
    if isinstance(v, (int, float)):
        return float(v)
    if v is None:
        return None
    s = str(v).strip()
    if not s:
        return None
    s = s.split("/")[0].replace("€", "").replace(" ", "").replace("\u00a0", "")
    s = s.replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return None


def parse_dt(v):
    if isinstance(v, datetime):
        return v
    if v is None:
        return None
    s = str(v).strip()
    if not s:
        return None
    s2 = s.replace("Z", "+00:00")
    s2 = re.sub(r"(\.\d{6})\d+", r"\1", s2)   # Nanosekunden kappen
    try:
        return datetime.fromisoformat(s2)
    except ValueError:
        pass
    for fmt in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M", "%d.%m.%Y %H:%M:%S",
                "%d.%m.%Y %H:%M", "%d.%m.%Y", "%Y-%m-%d"):
        try:
            return datetime.strptime(s, fmt)
        except ValueError:
            continue
    return None


def parse_duration(v):
    """'2h53m14s' oder '2:53:14' -> Sekunden"""
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v or "").strip()
    if not s:
        return None
    # Excel-Zeitwert, der als Datum 30.12.1899 gelesen wurde
    m = re.match(r"^1899-12-3\d[ T](\d{1,2}:\d{2}(?::\d{2})?)$", s)
    if m:
        s = m.group(1)
    m = re.match(r"^(?:(\d+)h)?(?:(\d+)m)?(?:(\d+)s)?$", s)
    if m and any(m.groups()):
        return int(m.group(1) or 0) * 3600 + int(m.group(2) or 0) * 60 + int(m.group(3) or 0)
    parts = s.split(":")
    if len(parts) in (2, 3):
        try:
            nums = [int(p) for p in parts]
            while len(nums) < 3:
                nums.insert(0, 0)
            return nums[0] * 3600 + nums[1] * 60 + nums[2]
        except ValueError:
            return None
    return None


def de_num(v, dec=2):
    s = "{:,.{d}f}".format(float(v), d=dec)
    return s.replace(",", "\x00").replace(".", ",").replace("\x00", ".")


def fmt_hm(sec):
    sec = int(round(sec or 0))
    return "%02d:%02d:%02d" % (sec // 3600, (sec % 3600) // 60, sec % 60)


def date_de(dt):
    return dt.strftime("%d.%m.%Y") if dt else "–"


def time_de(dt):
    return dt.strftime("%H:%M:%S") if dt else "–"


def sha256_file(path):
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(1 << 16), b""):
            h.update(chunk)
    return h.hexdigest()


def set_readonly(path):
    """Schreibschutz-Attribut setzen (Windows) bzw. Datei auf r--r--r-- setzen."""
    try:
        if os.name == "nt":
            import ctypes
            k32 = ctypes.windll.kernel32
            get_attrs = k32.GetFileAttributesW
            get_attrs.argtypes = [ctypes.c_wchar_p]
            get_attrs.restype = ctypes.c_uint32
            set_attrs = k32.SetFileAttributesW
            set_attrs.argtypes = [ctypes.c_wchar_p, ctypes.c_uint32]
            set_attrs.restype = ctypes.c_int
            attrs = get_attrs(path)
            if attrs != 0xFFFFFFFF:
                set_attrs(path, attrs | 0x1)          # FILE_ATTRIBUTE_READONLY
        else:
            os.chmod(path, 0o444)
    except Exception:
        pass


# ----------------------------------------------------------------------------
# Datei einlesen: xlsx / csv / json
# ----------------------------------------------------------------------------

def _local(tag):
    return tag.split("}")[-1]


def _xlsx_col_of(ref):
    m = re.match(r"([A-Z]+)", ref or "")
    if not m:
        return 0
    n = 0
    for ch in m.group(1):
        n = n * 26 + (ord(ch) - 64)
    return n - 1


def _xlsx_date_styles(z):
    try:
        root = ET.fromstring(z.read("xl/styles.xml"))
    except Exception:
        return []
    custom = {}
    for el in root.iter():
        if _local(el.tag) == "numFmt":
            try:
                custom[int(el.get("numFmtId"))] = el.get("formatCode") or ""
            except (TypeError, ValueError):
                pass
    builtin = set(range(14, 23)) | set(range(27, 37)) | set(range(45, 48)) | set(range(50, 59))
    styles = []
    for el in root.iter():
        if _local(el.tag) == "cellXfs":
            for xf in el:
                if _local(xf.tag) != "xf":
                    continue
                try:
                    fid = int(xf.get("numFmtId") or 0)
                except ValueError:
                    fid = 0
                is_date = fid in builtin
                if not is_date and fid in custom:
                    fc = custom[fid].lower()
                    is_date = ("y" in fc or "d" in fc or "h" in fc) and '"' not in fc
                styles.append(is_date)
            break
    return styles


def read_xlsx(path):
    with zipfile.ZipFile(path) as z:
        names = z.namelist()
        sst = []
        if "xl/sharedStrings.xml" in names:
            root = ET.fromstring(z.read("xl/sharedStrings.xml"))
            for si in root:
                if _local(si.tag) != "si":
                    continue
                sst.append("".join(t.text or "" for t in si.iter() if _local(t.tag) == "t"))
        date_styles = _xlsx_date_styles(z)
        sheets = sorted(n for n in names if re.match(r"xl/worksheets/sheet\d+\.xml$", n))
        if not sheets:
            raise ValueError("Keine Tabelle in der xlsx-Datei gefunden.")
        root = ET.fromstring(z.read(sheets[0]))
        rows = []
        for row in root.iter():
            if _local(row.tag) != "row":
                continue
            cells = {}
            for c in row:
                if _local(c.tag) != "c":
                    continue
                ci = _xlsx_col_of(c.get("r"))
                t = c.get("t") or "n"
                s_attr = c.get("s")
                vtext = None
                inlin = None
                for ch in c:
                    lt = _local(ch.tag)
                    if lt == "v":
                        vtext = ch.text
                    elif lt == "is":
                        inlin = "".join(x.text or "" for x in ch.iter() if _local(x.tag) == "t")
                if t == "s":
                    try:
                        val = sst[int(vtext)]
                    except (TypeError, ValueError, IndexError):
                        val = ""
                elif t == "inlineStr":
                    val = inlin or ""
                elif t in ("str", "e"):
                    val = vtext or ""
                elif t == "b":
                    val = "WAHR" if vtext == "1" else "FALSCH"
                else:
                    if vtext is None:
                        val = None
                    else:
                        try:
                            num = float(vtext)
                        except ValueError:
                            num = None
                        is_date = False
                        if s_attr is not None:
                            try:
                                is_date = date_styles[int(s_attr)]
                            except (ValueError, IndexError):
                                is_date = False
                        if num is not None and is_date:
                            val = (datetime(1899, 12, 30) +
                                   timedelta(days=num)).strftime("%Y-%m-%d %H:%M:%S")
                        else:
                            val = vtext
                cells[ci] = val
            if not cells:
                continue
            width = max(cells) + 1
            rows.append([cells.get(i) for i in range(width)])
    return rows


def read_csv(path):
    with open(path, "r", encoding="utf-8-sig", newline="") as f:
        sample = f.readline()
        f.seek(0)
        delim = max([",", ";", "\t"], key=lambda d: sample.count(d))
        return [r for r in csv.reader(f, delimiter=delim) if any((c or "").strip() for c in r)]


def records_from_table(rows):
    if not rows:
        return []
    headers = rows[0]

    def idx(*names):
        for n in names:
            for i, h in enumerate(headers):
                if norm_header(h) == n or norm_header(h).startswith(n):
                    return i
        return None

    i_s = idx("startzeit")
    i_e = idx("endzeit")
    i_lp = idx("ladepunkt")
    i_k = idx("kennung")
    i_f = idx("fahrzeug")
    i_en = idx("energie")
    i_d = idx("ladedauer")
    if i_s is None:
        raise ValueError("Spalte 'Startzeit' nicht gefunden.")

    def cell(r, i):
        return r[i] if i is not None and i < len(r) else None

    recs = []
    for r in rows[1:]:
        start = parse_dt(cell(r, i_s))
        if start is None:
            continue
        recs.append({
            "start": start,
            "end": parse_dt(cell(r, i_e)),
            "ladepunkt": (str(cell(r, i_lp)) if cell(r, i_lp) is not None else "").strip(),
            "kennung": (str(cell(r, i_k)) if cell(r, i_k) is not None else "").strip(),
            "fahrzeug": (str(cell(r, i_f)) if cell(r, i_f) is not None else "").strip(),
            "energie": parse_float(cell(r, i_en)),
            "dauer": parse_duration(cell(r, i_d)),
        })
    return recs


def records_from_json(path):
    with open(path, "r", encoding="utf-8-sig") as f:
        data = json.load(f)
    recs = []
    for it in (data if isinstance(data, list) else []):
        cd = it.get("chargeDuration")
        recs.append({
            "start": parse_dt(it.get("created")),
            "end": parse_dt(it.get("finished")),
            "ladepunkt": (it.get("loadpoint") or "").strip(),
            "kennung": (it.get("identifier") or "").strip(),
            "fahrzeug": (it.get("vehicle") or "").strip(),
            "energie": parse_float(it.get("chargedEnergy")),
            "dauer": (float(cd) / 1e9) if isinstance(cd, (int, float)) else None,
        })
    recs.sort(key=lambda x: x["start"] or datetime.min)
    return recs


def load_records(path):
    ext = os.path.splitext(path)[1].lower()
    if ext == ".xlsx":
        return records_from_table(read_xlsx(path))
    if ext == ".csv":
        return records_from_table(read_csv(path))
    if ext == ".json":
        return records_from_json(path)
    raise ValueError("Unterstützte Formate: .xlsx, .csv, .json")


# ----------------------------------------------------------------------------
# PDF-Verschlüsselung: RC4-128 nach dem PDF-Standardsicherheitshandler (R4)
# ----------------------------------------------------------------------------

_PAD = bytes((
    0x28, 0xBF, 0x4E, 0x5E, 0x4E, 0x75, 0x8A, 0x41,
    0x64, 0x00, 0x4E, 0x56, 0xFF, 0xFA, 0x01, 0x08,
    0x2E, 0x2E, 0x00, 0xB6, 0xD0, 0x68, 0x3E, 0x80,
    0x2F, 0x0C, 0xA9, 0xFE, 0x64, 0x53, 0x69, 0x7A,
))


def _pad_pw(pw):
    b = (pw or "").encode("latin-1", "replace")[:32]
    return (b + _PAD)[:32]


def _rc4(key, data):
    S = list(range(256))
    j = 0
    for i in range(256):
        j = (j + S[i] + key[i % len(key)]) & 0xFF
        S[i], S[j] = S[j], S[i]
    out = bytearray(len(data))
    i = j = 0
    for idx, b in enumerate(data):
        i = (i + 1) & 0xFF
        j = (j + S[i]) & 0xFF
        S[i], S[j] = S[j], S[i]
        out[idx] = b ^ S[(S[i] + S[j]) & 0xFF]
    return bytes(out)


def _pdf_security(owner_pw, user_pw, perms, file_id, key_len=128):
    """O-Wert, U-Wert und Dateischlüssel für /V 4 /R 4 (RC4-128) berechnen."""
    n = key_len // 8
    # Algorithmus 3: O-Wert (Owner-Schlüssel aus dem Owner-Passwort)
    h = hashlib.md5(_pad_pw(owner_pw or user_pw)).digest()
    for _ in range(50):
        h = hashlib.md5(h[:n]).digest()
    okey = h[:n]
    O = _rc4(okey, _pad_pw(user_pw))
    for i in range(1, 20):
        O = _rc4(bytes(c ^ i for c in okey), O)
    # Algorithmus 2: Dateischlüssel
    h = hashlib.md5()
    h.update(_pad_pw(user_pw))
    h.update(O)
    h.update((perms & 0xFFFFFFFF).to_bytes(4, "little"))
    h.update(file_id)
    d = h.digest()
    for _ in range(50):
        d = hashlib.md5(d[:n]).digest()
    file_key = d[:n]
    # Algorithmus 5: U-Wert (Revision 4)
    h = hashlib.md5(_pad_pw(user_pw) + file_id).digest()
    U = _rc4(file_key, h)
    for i in range(1, 20):
        U = _rc4(bytes(c ^ i for c in file_key), U)
    U += b"\x00" * 16
    return O, U, file_key


def _pdf_obj_key(file_key, num, gen=0):
    h = hashlib.md5()
    h.update(file_key)
    h.update(num.to_bytes(3, "little"))
    h.update(gen.to_bytes(2, "little"))
    return h.digest()[:min(len(file_key) + 5, 16)]


# ----------------------------------------------------------------------------
# Minimaler PDF-Writer (Helvetica, WinAnsi) – reine Standardbibliothek
# ----------------------------------------------------------------------------

# Echte Helvetica-Zeichenbreiten (in 1/1000 em), damit Abstände exakt passen
_ASCII = (" !\"#$%&'()*+,-./0123456789:;<=>?@"
          "ABCDEFGHIJKLMNOPQRSTUVWXYZ[\\]^_`"
          "abcdefghijklmnopqrstuvwxyz{|}~")

_W_REG = dict(zip(_ASCII, [
    278, 278, 355, 556, 556, 889, 667, 191, 333, 333, 389, 584, 278, 333, 278, 278,
    556, 556, 556, 556, 556, 556, 556, 556, 556, 556, 278, 278, 584, 584, 584, 556,
    1015,
    667, 667, 722, 722, 667, 611, 778, 722, 278, 500, 667, 556, 833, 722, 778, 667,
    778, 722, 667, 611, 722, 667, 944, 667, 667, 611,
    278, 278, 278, 469, 556, 333,
    556, 556, 500, 556, 556, 278, 556, 556, 222, 222, 500, 222, 833, 556, 556, 556,
    556, 333, 500, 278, 556, 500, 722, 500, 500, 500,
    334, 260, 334, 584,
]))
_W_REG.update({"€": 556, "–": 556, "—": 1000, "…": 1000, "·": 278, "°": 400,
               "•": 350, "×": 584, "²": 333, "³": 333, "ä": 556, "ö": 556,
               "ü": 556, "Ä": 667, "Ö": 778, "Ü": 722, "ß": 611, "’": 222,
               "‘": 222, "“": 333, "”": 333, "§": 556, "µ": 556})

_W_BOLD = dict(zip(_ASCII, [
    278, 333, 474, 556, 556, 889, 722, 238, 333, 333, 389, 584, 278, 333, 278, 278,
    556, 556, 556, 556, 556, 556, 556, 556, 556, 556, 333, 333, 584, 584, 584, 611,
    975,
    722, 722, 722, 722, 667, 611, 778, 722, 278, 556, 722, 611, 833, 722, 778, 667,
    778, 722, 667, 611, 722, 667, 944, 667, 667, 611,
    333, 278, 333, 584, 556, 333,
    556, 611, 556, 611, 556, 333, 611, 611, 278, 278, 556, 278, 889, 611, 611, 611,
    611, 389, 556, 333, 611, 556, 778, 556, 556, 500,
    389, 280, 389, 584,
]))
_W_BOLD.update({"€": 556, "–": 556, "—": 1000, "…": 1000, "·": 278, "°": 400,
                "•": 350, "×": 584, "²": 333, "³": 333, "ä": 556, "ö": 556,
                "ü": 556, "Ä": 722, "Ö": 778, "Ü": 722, "ß": 611, "’": 278,
                "‘": 278, "“": 500, "”": 500, "§": 611, "µ": 611})

# Zeichen, die in WinAnsi auf speziellen Bytewerten liegen (nicht in Latin-1)
_WINANSI = {
    "€": "\x80", "‚": "\x82", "ƒ": "\x83", "„": "\x84", "…": "\x85",
    "†": "\x86", "‡": "\x87", "ˆ": "\x88", "‰": "\x89", "Š": "\x8a",
    "‹": "\x8b", "Œ": "\x8c", "Ž": "\x8e", "‘": "\x91", "’": "\x92",
    "“": "\x93", "”": "\x94", "•": "\x95", "–": "\x96", "—": "\x97",
    "˜": "\x98", "™": "\x99", "š": "\x9a", "›": "\x9b", "œ": "\x9c",
    "ž": "\x9e", "Ÿ": "\x9f",
}


def _txt_width(s, size, bold=False):
    table = _W_BOLD if bold else _W_REG
    total = 0
    for ch in str(s):
        total += table.get(ch, 556)
    return total * size / 1000.0


def _esc(s):
    s = str(s)
    s = "".join(_WINANSI.get(ch, ch) for ch in s)
    s = s.encode("latin-1", "replace").decode("latin-1")
    return s.replace("\\", "\\\\").replace("(", "\\(").replace(")", "\\)")


def _fit(s, width, size, bold=False):
    s = str(s)
    if _txt_width(s, size, bold) <= width:
        return s
    while len(s) > 1 and _txt_width(s + "…", size, bold) > width:
        s = s[:-1]
    return s + "…"


class PDF:
    def __init__(self, protect=True, perms=PERMS_PRINT_ONLY):
        self.pages = []
        self.ops = None
        self.protect = protect
        self.perms = perms
        self.new_page()

    def new_page(self):
        self.ops = []
        self.pages.append(self.ops)

    def text(self, x, y, s, size=10, bold=False, align="left"):
        w = _txt_width(s, size, bold)
        if align == "right":
            x -= w
        elif align == "center":
            x -= w / 2.0
        font = "F2" if bold else "F1"
        self.ops.append("BT /%s %.2f Tf %.2f %.2f Td (%s) Tj ET"
                        % (font, size, x, y, _esc(s)))

    def line(self, x1, y1, x2, y2, w=0.5):
        self.ops.append("%.2f w %.2f %.2f m %.2f %.2f l S" % (w, x1, y1, x2, y2))

    def fill_rect(self, x, y, w, h, gray=0.93):
        self.ops.append("%.2f g %.2f %.2f %.2f %.2f re f 0 g" % (gray, x, y, w, h))

    def save(self, path, owner_password=OWNER_PASSWORD):
        contents = [("\n".join(p)).encode("latin-1", "replace") for p in self.pages]
        encrypt = self.protect
        file_id = os.urandom(16)
        O = U = file_key = None
        if encrypt:
            O, U, file_key = _pdf_security(owner_password, "", self.perms, file_id)

        objs = {}
        objs[1] = b"<< /Type /Catalog /Pages 2 0 R >>"
        objs[3] = (b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica "
                   b"/Encoding /WinAnsiEncoding >>")
        objs[4] = (b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold "
                   b"/Encoding /WinAnsiEncoding >>")
        kids = []
        for i, stream in enumerate(contents):
            pnum = 5 + 2 * i
            cnum = pnum + 1
            kids.append(pnum)
            objs[pnum] = ("<< /Type /Page /Parent 2 0 R /MediaBox [0 0 %.2f %.2f] "
                          "/Resources << /Font << /F1 3 0 R /F2 4 0 R >> >> "
                          "/Contents %d 0 R >>" % (A4W, A4H, cnum)).encode("latin-1")
            data = _rc4(_pdf_obj_key(file_key, cnum), stream) if encrypt else stream
            objs[cnum] = (b"<< /Length " + str(len(data)).encode("latin-1") +
                          b" >>\nstream\n" + data + b"\nendstream")
        objs[2] = ("<< /Type /Pages /Kids [" +
                   " ".join("%d 0 R" % n for n in kids) +
                   "] /Count %d >>" % len(kids)).encode("latin-1")

        enc_num = None
        if encrypt:
            enc_num = max(objs) + 1
            objs[enc_num] = (
                "<< /Filter /Standard /V 4 /R 4 /Length 128 /P %d "
                "/O <%s> /U <%s> "
                "/CF << /StdCF << /CFM /V2 /AuthEvent /DocOpen /Length 16 >> >> "
                "/StmF /StdCF /StrF /StdCF >>"
                % (self.perms, O.hex().upper(), U.hex().upper())).encode("latin-1")

        maxnum = max(objs)
        out = bytearray(b"%PDF-1.4\n%\xe2\xe3\xcf\xd3\n")
        offsets = {}
        for n in range(1, maxnum + 1):
            offsets[n] = len(out)
            out += ("%d 0 obj\n" % n).encode("latin-1") + objs[n] + b"\nendobj\n"
        xref = len(out)
        out += ("xref\n0 %d\n" % (maxnum + 1)).encode("latin-1")
        out += b"0000000000 65535 f \n"
        for n in range(1, maxnum + 1):
            out += ("%010d 00000 n \n" % offsets[n]).encode("latin-1")
        trailer = "<< /Size %d /Root 1 0 R" % (maxnum + 1)
        if encrypt:
            trailer += (" /Encrypt %d 0 R /ID [<%s> <%s>]"
                        % (enc_num, file_id.hex().upper(), file_id.hex().upper()))
        trailer += " >>"
        out += ("trailer\n" + trailer + "\nstartxref\n%d\n%%%%EOF\n" % xref).encode("latin-1")
        with open(path, "wb") as f:
            f.write(out)


# ----------------------------------------------------------------------------
# PDF-Bericht im Stil des MeruX-Berichts (A4)
# ----------------------------------------------------------------------------

def build_pdf(path, r, protect=True):
    pdf = PDF(protect=protect)
    x0, x1 = MARGIN, A4W - MARGIN
    usable = x1 - x0
    top, bottom = A4H - 56, 58
    y = top
    page_no = 1

    def footer():
        pdf.line(x0, 46, x1, 46, 0.4)
        pdf.text(x0, 34, "Ladebericht " + r["monat_lang"] + " – erstellt mit evcc-Ladedaten",
                 8, align="left")
        pdf.text(x1, 34, "Seite %d" % page_no, 8, align="right")

    def section(x, yy, title, w):
        pdf.text(x, yy, title, 11, bold=True)
        pdf.line(x, yy - 6, x + w, yy - 6, 0.8)

    def kv(x, yy, label, value, size=10):
        lab = label + ":"
        pdf.text(x, yy, lab, size, bold=True)
        off = _txt_width(lab, size, True) + _txt_width(" ", size, True) + 1.5
        pdf.text(x + off, yy, value, size)

    # ---------------- Kopf ----------------
    pdf.text(x1, y, "Berichtsdatum: " + r["berichtsdatum"], 9, align="right")
    pdf.text(x0, y - 32, "Ladebericht", 26, bold=True)
    pdf.text(x0, y - 52, r["monat_lang"] + " – Auswertung der Ladedaten (evcc)", 11)
    pdf.line(x0, y - 64, x1, y - 64, 1.0)
    y -= 64

    # ---------------- Fahrer / Ladestation ----------------
    colw = (usable - 18) / 2.0
    y -= 26
    section(x0, y, "Fahrer", colw)
    kv(x0, y - 20, "Name", r["fahrer"] or "–")
    kv(x0, y - 36, "Abrechnungsmonat", r["monat_lang"])

    sx = x0 + colw + 18
    section(sx, y, "Ladestation Details", colw)
    kv(sx, y - 20, "Ladepunkt", r["ladepunkt"] or "–")
    kv(sx, y - 36, "Kennung", r["kennung"] or "–")
    y -= 36

    # ---------------- Fahrzeugdaten ----------------
    y -= 30
    section(x0, y, "Fahrzeugdaten", usable)
    kv(x0, y - 20, "Fahrzeug / Kennzeichen", r["fahrzeug"] or "–")
    y -= 20

    # ---------------- Abrechnungsinformationen ----------------
    y -= 30
    section(x0, y, "Abrechnungsinformationen", usable)
    kv(x0, y - 20, "Abrechnungszeitraum", "%s bis %s" % (r["zeitraum_start"], r["zeitraum_end"]))
    kv(x0 + colw + 18, y - 20, "Festpreis", de_num(r["preis"], 2) + " €/kWh")
    kv(x0, y - 36, "Berichtsdatum", r["berichtsdatum"])
    kv(x0 + colw + 18, y - 36, "Ladevorgänge", str(r["anzahl"]))
    y -= 36

    # ---------------- Tabelle Ladevorgänge ----------------
    cols = [("LFD.\nNR.", 26, "left"),
            ("Fahrzeug", 92, "left"),
            ("Startdatum &\nUhrzeit", 84, "left"),
            ("Enddatum &\nUhrzeit", 84, "left"),
            ("Dauer", 52, "left"),
            ("Energie\n(kWh)", 54, "right"),
            ("EUR\n(kWh)", 54, "right"),
            ("Kosten\n(€)", 54, "right")]
    tw = sum(c[1] for c in cols)

    def draw_header(yy):
        pdf.fill_rect(x0, yy - 28, tw, 30, 0.93)
        cx = x0
        for name, w, al in cols:
            lines = name.split("\n")
            for k, ln in enumerate(lines):
                fx = (cx + w - 3) if al == "right" else (cx + 4)
                pdf.text(fx, yy - 11 - k * 10, ln, 8, bold=True, align=al)
            cx += w
        pdf.line(x0, yy - 30, x0 + tw, yy - 30, 0.7)
        return yy - 30

    y -= 30
    if y - 90 < bottom:
        footer()
        pdf.new_page()
        page_no += 1
        y = top
    pdf.text(x0, y, "Ladevorgänge", 12, bold=True)
    y -= 18
    y = draw_header(y)

    for i, row in enumerate(r["zeilen"], 1):
        if y - 26 < bottom + 34:
            footer()
            pdf.new_page()
            page_no += 1
            y = top
            y = draw_header(y)
        cells = [
            str(i),
            row["fahrzeug"],
            date_de(row["start"]),
            date_de(row["ende_eff"]),
            fmt_hm(row["dauer"]),
            de_num(row["energie"], 2),
            de_num(r["preis"], 2),
            de_num(row["energie"] * r["preis"], 2),
        ]
        two_line = [row["start"], row["ende_eff"]]
        cx = x0
        for k, (name, w, al) in enumerate(cols):
            if k in (2, 3):
                dt = two_line[k - 2]
                lines = [date_de(dt), time_de(dt)]
                for li, ln in enumerate(lines):
                    pdf.text(cx + 4, y - 11 - li * 10, _fit(ln, w - 7, 8.5), 8.5)
            else:
                fx = (cx + w - 3) if al == "right" else (cx + 4)
                pdf.text(fx, y - 16, _fit(cells[k], w - 7, 8.5), 8.5, align=al)
            cx += w
        pdf.line(x0, y - 26, x0 + tw, y - 26, 0.35)
        y -= 26

    # ---------------- Zusammenfassung ----------------
    y -= 22
    if y - 80 < bottom:
        footer()
        pdf.new_page()
        page_no += 1
        y = top
    pdf.text(x0, y, "Zusammenfassung", 12, bold=True)
    y -= 14

    kpis = [("Ladevorgänge gesamt", "%02d" % r["anzahl"]),
            ("Gesamtenergie (kWh)", de_num(r["energie_sum"], 2)),
            ("Gesamtladezeit", fmt_hm(r["dauer_sum"])),
            ("Gesamtkosten (€)", de_num(r["kosten_sum"], 2))]
    bw = (usable - 3 * 10) / 4.0
    bh = 52
    for k, (label, value) in enumerate(kpis):
        bx = x0 + k * (bw + 10)
        pdf.fill_rect(bx, y - bh, bw, bh, 0.95)
        pdf.line(bx, y, bx + bw, y, 0.8)
        pdf.line(bx, y - bh, bx + bw, y - bh, 0.8)
        pdf.text(bx + 8, y - 16, _fit(label, bw - 12, 8), 8)
        pdf.text(bx + 8, y - 38, value, 16, bold=True)
    y -= bh

    # ---------------- Fußnoten ----------------
    y -= 22
    note1 = "Abrechnungszeitraum: %s bis %s" % (r["zeitraum_start"], r["zeitraum_end"])
    note2 = ("Dauer: effektive Ladedauer laut Export (Spalte 'Ladedauer' bzw. chargeDuration); "
             "Enddatum & Uhrzeit = Start + Dauer")
    note3 = ("Die Export-Endzeit kann die Standzeit nach Ladeende enthalten und wird deshalb nicht zur Dauerberechnung verwendet")
    note4 = ("EUR/kWh: Festpreis laut Auswahl")

    pdf.text(x0, y, note1, 8)
    pdf.text(x0, y - 11, note2, 8)
    pdf.text(x0, y - 22, note3, 8)
    pdf.text(x0, y - 33, note4, 8)
    footer()
    pdf.save(path)


# ----------------------------------------------------------------------------
# Datenhaltung neben der Importdatei
# ----------------------------------------------------------------------------

def load_data(path):
    try:
        with open(path, "r", encoding="utf-8") as f:
            d = json.load(f)
            return d if isinstance(d, dict) else {}
    except Exception:
        return {}


def save_data(path, data):
    try:
        with open(path, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=2)
    except Exception:
        pass


# ----------------------------------------------------------------------------
# GUI
# ----------------------------------------------------------------------------

class App:
    def __init__(self, root, file_path):
        self.root = root
        self.data_path = os.path.join(os.path.dirname(os.path.abspath(file_path)), DATA_FILENAME)
        self.data = load_data(self.data_path)
        self.records = []
        self.month_map = {}

        root.title("evcc Ladebericht – PDF-Auswertung")
        root.minsize(600, 360)
        self._build_ui()
        self._load_file(file_path)

        geo = self.data.get("fenster")
        if geo:
            try:
                root.geometry(geo)
            except tk.TclError:
                pass
        root.protocol("WM_DELETE_WINDOW", self.on_close)

    # ---------------- UI ----------------
    def _build_ui(self):
        pad = ttk.Frame(self.root, padding=14)
        pad.pack(fill="both", expand=True)
        pad.columnconfigure(1, weight=1)

        self.lbl_file = ttk.Label(pad, text="", foreground="#444")
        ttk.Label(pad, text="Datei:").grid(row=0, column=0, sticky="w", pady=2)
        self.lbl_file.grid(row=0, column=1, columnspan=3, sticky="w", pady=2)

        ttk.Button(pad, text="Andere Datei wählen …",
                   command=self.choose_file).grid(row=1, column=0, columnspan=2,
                                                  sticky="w", pady=(6, 12))

        def row(r, label):
            ttk.Label(pad, text=label).grid(row=r, column=0, sticky="w", pady=3)

        row(2, "Abrechnungsmonat:")
        self.var_monat = tk.StringVar()
        self.cb_monat = ttk.Combobox(pad, textvariable=self.var_monat, state="readonly", width=28)
        self.cb_monat.grid(row=2, column=1, sticky="w", pady=3)

        row(3, "Name des Fahrers:")
        self.var_fahrer = tk.StringVar()
        ttk.Entry(pad, textvariable=self.var_fahrer, width=30).grid(row=3, column=1, sticky="w", pady=3)

        row(4, "Ladepunkt:")
        self.var_lp = tk.StringVar()
        self.cb_lp = ttk.Combobox(pad, textvariable=self.var_lp, width=28)
        self.cb_lp.grid(row=4, column=1, sticky="w", pady=3)

        row(5, "Kennung:")
        self.var_kennung = tk.StringVar()
        self.cb_kennung = ttk.Combobox(pad, textvariable=self.var_kennung, width=28)
        self.cb_kennung.grid(row=5, column=1, sticky="w", pady=3)

        row(6, "Fahrzeug / Kennzeichen:")
        self.var_fzg = tk.StringVar()
        self.cb_fzg = ttk.Combobox(pad, textvariable=self.var_fzg, width=28)
        self.cb_fzg.grid(row=6, column=1, sticky="w", pady=3)

        row(7, "Preis pro kWh (€):")
        self.var_preis = tk.StringVar(value="0,39")
        self.ent_preis = ttk.Entry(pad, textvariable=self.var_preis, width=30)
        self.ent_preis.grid(row=7, column=1, sticky="w", pady=3)

        for cb in (self.cb_monat, self.cb_lp, self.cb_kennung, self.cb_fzg):
            cb.bind("<<ComboboxSelected>>", lambda e: self.update_info())

        # Schutzoption: PDF verschlüsseln (/P -1340) und schreibgeschützt ablegen
        self.var_schutz = tk.BooleanVar(value=bool(self.data.get("schutz", True)))
        ttk.Checkbutton(pad, text="PDF schützen (nur Drucken erlaubt, Datei schreibgeschützt)",
                        variable=self.var_schutz).grid(row=8, column=0, columnspan=4,
                                                       sticky="w", pady=(8, 0))

        self.lbl_info = ttk.Label(pad, text="", foreground="#444")
        self.lbl_info.grid(row=9, column=0, columnspan=4, sticky="w", pady=(10, 4))

        btns = ttk.Frame(pad)
        btns.grid(row=10, column=0, columnspan=4, sticky="w", pady=(8, 0))
        ttk.Button(btns, text="PDF erstellen",
                   command=self.create_pdf).pack(side="left")
        ttk.Button(btns, text="Auswahl speichern",
                   command=self.save_current).pack(side="left", padx=8)
        ttk.Button(btns, text="PDF prüfen …",
                   command=self.check_pdf).pack(side="left")

    # ---------------- Datei ----------------
    def choose_file(self):
        p = filedialog.askopenfilename(
            title="evcc-Ladedatei auswählen",
            filetypes=[("Ladedaten", "*.xlsx *.csv *.json"), ("Alle Dateien", "*.*")])
        if not p:
            return
        self.data_path = os.path.join(os.path.dirname(os.path.abspath(p)), DATA_FILENAME)
        self.data = load_data(self.data_path)
        self.var_schutz.set(bool(self.data.get("schutz", True)))
        self._load_file(p)

    def _load_file(self, path):
        try:
            recs = load_records(path)
        except Exception as e:
            messagebox.showerror("Fehler", "Die Datei konnte nicht gelesen werden:\n%s" % e)
            return
        self.records = recs
        self.lbl_file.config(text=os.path.basename(path))

        months = sorted({r["start"].strftime("%Y-%m") for r in recs if r["start"]}, reverse=True)
        self.month_map = {}
        for m in months:
            y_, m_ = m.split("-")
            disp = "%s %s" % (MONATS_KURZ[int(m_) - 1], y_)
            self.month_map[disp] = m
        self.cb_monat["values"] = list(self.month_map.keys())
        if self.month_map:
            self.var_monat.set(list(self.month_map.keys())[0])

        def uniq(key):
            return sorted({(r.get(key) or "").strip() for r in recs if (r.get(key) or "").strip()})

        self.cb_lp["values"] = uniq("ladepunkt")
        self.cb_kennung["values"] = uniq("kennung")
        self.cb_fzg["values"] = uniq("fahrzeug")

        # zuletzt gespeicherte Werte anwenden, sonst erste Werte
        werte = self.data.get("werte", {})
        for var, cb, key in ((self.var_lp, self.cb_lp, "ladepunkt"),
                             (self.var_kennung, self.cb_kennung, "kennung"),
                             (self.var_fzg, self.cb_fzg, "fahrzeug")):
            vals = list(cb["values"])
            old = werte.get(key)
            if old and old in vals:
                var.set(old)
            elif vals:
                var.set(vals[0])
        if werte.get("fahrer"):
            self.var_fahrer.set(werte["fahrer"])
        if werte.get("preis"):
            self.var_preis.set(werte["preis"])
        if werte.get("monat") in self.month_map.values():
            for disp, m in self.month_map.items():
                if m == werte["monat"]:
                    self.var_monat.set(disp)
                    break
        self.update_info()

    # ---------------- Info / Speichern ----------------
    def filtered(self):
        m = self.month_map.get(self.var_monat.get())
        fzg = self.var_fzg.get()
        return [r for r in self.records
                if r["start"] and r["start"].strftime("%Y-%m") == m
                and (not fzg or r["fahrzeug"] == fzg)]

    def update_info(self):
        f = self.filtered()
        self.lbl_info.config(
            text="%d Ladevorgänge in der Datei · %d für die aktuelle Auswahl"
                 % (len(self.records), len(f)))

    def save_current(self):
        try:
            geo = self.root.geometry()
        except Exception:
            geo = None
        self.data["fenster"] = geo
        self.data["schutz"] = bool(self.var_schutz.get())
        self.data["werte"] = {
            "monat": self.month_map.get(self.var_monat.get(), ""),
            "fahrer": self.var_fahrer.get().strip(),
            "ladepunkt": self.var_lp.get().strip(),
            "kennung": self.var_kennung.get().strip(),
            "fahrzeug": self.var_fzg.get().strip(),
            "preis": self.var_preis.get().strip(),
        }
        save_data(self.data_path, self.data)

    def on_close(self):
        self.save_current()
        self.root.destroy()

    # ---------------- PDF prüfen ----------------
    def check_pdf(self):
        p = filedialog.askopenfilename(
            title="PDF zur Prüfung auswählen",
            filetypes=[("PDF-Datei", "*.pdf"), ("Alle Dateien", "*.*")])
        if not p:
            return
        try:
            digest = sha256_file(p)
        except Exception as e:
            messagebox.showerror("Fehler", "Die Datei konnte nicht gelesen werden:\n%s" % e)
            return
        berichte = self.data.get("berichte", {})
        rec = berichte.get(os.path.abspath(p))
        if not rec:
            for k, v in berichte.items():
                if os.path.basename(k).lower() == os.path.basename(p).lower():
                    rec = v
                    break
        if not rec:
            messagebox.showinfo(
                "PDF prüfen",
                "Für diese Datei liegt kein gespeicherter Prüfwert vor.\n\n"
                "SHA-256:\n" + digest)
        elif rec.get("sha256") == digest:
            messagebox.showinfo(
                "PDF prüfen",
                "Die Datei ist unverändert.\n\nErstellt: %s\nSHA-256:\n%s"
                % (rec.get("erstellt", "?"), digest))
        else:
            messagebox.showwarning(
                "PDF prüfen",
                "Die Datei wurde nachträglich verändert!\n\n"
                "Gespeichert: %s\nAktuell:         %s"
                % (rec.get("sha256", ""), digest))

    # ---------------- PDF ----------------
    def create_pdf(self):
        price = parse_float(self.var_preis.get())
        if not price or price <= 0:
            messagebox.showerror("Preis fehlt", "Bitte einen gültigen Preis pro kWh eingeben (z. B. 0,39).")
            return
        m = self.month_map.get(self.var_monat.get())
        if not m:
            messagebox.showwarning("Kein Monat", "Bitte einen Abrechnungsmonat auswählen.")
            return
        rows = self.filtered()
        if not rows:
            messagebox.showwarning("Keine Daten",
                                   "Für die gewählte Auswahl (Monat/Fahrzeug) sind keine Ladevorgänge vorhanden.")
            return

        y_, m_ = int(m[:4]), int(m[5:7])
        if m_ == 12:
            last_day = 31
        else:
            last_day = (datetime(y_, m_ + 1, 1) - timedelta(days=1)).day

        zeilen = []
        energie_sum = 0.0
        dauer_sum = 0.0
        kosten_sum = 0.0
        for rec in rows:
            en = float(rec["energie"] or 0.0)
            # Ladedauer kommt aus der Export-Spalte (Ladedauer / chargeDuration).
            # Nur wenn sie fehlt, wird ersatzweise Endzeit - Startzeit gebildet.
            if rec["dauer"] is not None:
                d = float(rec["dauer"])
            elif rec["start"] and rec["end"]:
                d = (rec["end"] - rec["start"]).total_seconds()
            else:
                d = 0.0
            # Effektives Ladeende = Start + effektive Dauer (nicht die Absteckzeit)
            if rec["start"]:
                ende_eff = rec["start"] + timedelta(seconds=d)
            else:
                ende_eff = rec["end"]
            zeilen.append({
                "fahrzeug": rec["fahrzeug"] or "–",
                "start": rec["start"],
                "ende_eff": ende_eff,
                "dauer": d,
                "energie": en,
            })
            energie_sum += en
            dauer_sum += d
            kosten_sum += en * price

        now = datetime.now()
        report = {
            "monat_lang": MONATS_LANG[m_ - 1] + " " + str(y_),
            "zeitraum_start": "01.%02d.%d" % (m_, y_),
            "zeitraum_end": "%02d.%02d.%d" % (last_day, m_, y_),
            "berichtsdatum": "%d. %s %d" % (now.day, MONATS_KURZ[now.month - 1], now.year),
            "fahrer": self.var_fahrer.get().strip(),
            "ladepunkt": self.var_lp.get().strip(),
            "kennung": self.var_kennung.get().strip(),
            "fahrzeug": self.var_fzg.get().strip(),
            "preis": price,
            "zeilen": zeilen,
            "anzahl": len(zeilen),
            "energie_sum": energie_sum,
            "dauer_sum": dauer_sum,
            "kosten_sum": kosten_sum,
        }

        safe = re.sub(r"[^A-Za-z0-9]+", "-", "%s %s" % (self.var_fzg.get() or "Fahrzeug", MONATS_LANG[m_ - 1] + " " + str(y_))).strip("-")
        default = os.path.join(
            os.path.dirname(os.path.abspath(self.data_path)),
            "Ladebericht-%s-%s.pdf" % (safe, now.strftime("%Y%m%d-%H%M%S")))
        out = filedialog.asksaveasfilename(
            title="PDF speichern unter", defaultextension=".pdf",
            initialfile=os.path.basename(default),
            initialdir=os.path.dirname(default),
            filetypes=[("PDF-Datei", "*.pdf")])
        if not out:
            return
        protect = bool(self.var_schutz.get())
        try:
            build_pdf(out, report, protect=protect)
        except Exception as e:
            messagebox.showerror("Fehler beim PDF", str(e))
            return

        # Prüfsumme für die Unverändertheits-Prüfung ablegen
        try:
            digest = sha256_file(out)
            self.data.setdefault("berichte", {})[os.path.abspath(out)] = {
                "sha256": digest,
                "erstellt": now.strftime("%Y-%m-%d %H:%M:%S"),
            }
        except Exception:
            digest = ""
        if protect:
            set_readonly(out)

        self.save_current()
        hinweis = ""
        if protect:
            hinweis = "\n\nSchutz aktiv: nur Drucken erlaubt, Datei schreibgeschützt."
        if digest:
            hinweis += "\nSHA-256: %s" % digest[:16] + "…"
        if messagebox.askyesno("Fertig",
                               "PDF wurde erstellt:\n%s%s\n\nJetzt öffnen?" % (out, hinweis)):
            try:
                os.startfile(out)          # Windows
            except AttributeError:
                import subprocess, sys
                subprocess.call(["open" if sys.platform == "darwin" else "xdg-open", out])


# ----------------------------------------------------------------------------
# Start
# ----------------------------------------------------------------------------

def main():
    root = tk.Tk()
    root.withdraw()
    path = filedialog.askopenfilename(
        title="evcc-Ladedatei auswählen (xlsx, csv oder json)",
        filetypes=[("Ladedaten", "*.xlsx *.csv *.json"), ("Alle Dateien", "*.*")])
    if not path:
        root.destroy()
        return
    App(root, path)
    root.deiconify()
    root.mainloop()


if __name__ == "__main__":
    main()
