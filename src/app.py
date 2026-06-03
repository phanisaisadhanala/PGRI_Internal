from flask import Flask, request, jsonify
from flask_cors import CORS
import openpyxl
import re
import io
import os
from concurrent.futures import ThreadPoolExecutor, as_completed

app = Flask(__name__)
CORS(app)

# ─── VERSION (bump this on every release) ───────────────────────────────────
APP_VERSION = "1.3.2"

ALL_PRC = ["PRC-023", "PRC-025", "PRC-026"]

# ─── Pre-compile regex patterns (compiled once at module load) ───────────────
_RE_SECTION   = re.compile(r'^\[([A-Za-z0-9_]+)\]')
_RE_KV        = re.compile(r'^([A-Za-z0-9_]+),\s*"([^"]*)"')
_RE_LINE_NAME = re.compile(r'L-\d{3}|LINE\s*#?\d', re.IGNORECASE)
_RE_PORT      = re.compile(r'\b(P[1-5F])\b', re.IGNORECASE)
_RE_NORM      = re.compile(r'\s*-\s*')

_SAFE_LOAD_PATTERNS = [
    re.compile(r'Safe\s*Load\s*=\s*(\d+)', re.IGNORECASE),
    re.compile(r'Minimum\s+Calculated\s+AMP\s+LINE\s+LIMIT\s+Rounded\s*\[A\]\s*=\s*(\d+)', re.IGNORECASE),
    re.compile(r'Min(?:imum)?\s+Calc[^\n]*=\s*(\d+)', re.IGNORECASE),
    re.compile(r'SOTF\s+AMP\s+LINE\s+LIMIT\s*\[A\]\s*=\s*(\d+)', re.IGNORECASE),
]

# ─── Top-level import of olefile (avoids re-importing inside hot path) ───────
try:
    import olefile as _olefile
    _OLEFILE_AVAILABLE = True
except ImportError:
    _OLEFILE_AVAILABLE = False

# ─── Two separate thread pools to avoid nested-submit deadlock ───────────────
# _GROUP_EXECUTOR : one thread per group (I/O-bound Excel + text parsing)
# _FILE_EXECUTOR  : one thread per file within a group (RDBs, parallel calc/FR)
_cpu = os.cpu_count() or 4
_GROUP_EXECUTOR = ThreadPoolExecutor(max_workers=min(64, _cpu * 4))
_FILE_EXECUTOR  = ThreadPoolExecutor(max_workers=min(128, _cpu * 8))


def _safe_int(val):
    if val is None: return None
    try: return int(float(str(val).strip()))
    except: return None

def _safe_float(val):
    if val is None: return None
    try: return float(str(val).strip())
    except: return None

def extract_rdb_text(raw_bytes):
    """Extract text from RDB file (OLE compound or plain text)."""
    if _OLEFILE_AVAILABLE:
        try:
            parts = []
            ole = _olefile.OleFileIO(io.BytesIO(raw_bytes))
            for entry in ole.listdir():
                try:
                    data = ole.openstream(entry).read()
                    try: parts.append(data.decode("utf-8", errors="replace"))
                    except: parts.append(data.decode("latin-1", errors="replace"))
                except: pass
            ole.close()
            if parts:
                return "\n".join(parts)
        except: pass
    try: return raw_bytes.decode("utf-8", errors="replace")
    except: return raw_bytes.decode("latin-1", errors="replace")

def parse_rdb_sections(content):
    """Parse RDB ini-style sections into a dict."""
    sections, current, settings = {}, None, {}
    for raw in content.splitlines():
        line = raw.strip()
        if not line: continue
        sec = _RE_SECTION.match(line)
        if sec:
            if current is not None: sections[current] = settings
            current, settings = sec.group(1).upper(), {}
            continue
        kv = _RE_KV.match(line)
        if kv and current is not None:
            settings[kv.group(1).upper()] = kv.group(2).strip()
    if current is not None: sections[current] = settings
    return sections

_RELAY_SHEET_KEYWORDS = ["sel-411l", "sel-421", "sel-311l", "sel-311c", "411l", "421", "311l", "311c"]

# ─── Relay type detection from RDB filename ──────────────────────────────────
_RE_RELAY_TYPE = re.compile(
    r'sel[-_\s]*(421[-_\s]*5|421[-_\s]*3|421|411l|311l[-_\s]*c[-_\s]*1|311l[-_\s]*c[-_\s]*0|311c[-_\s]*1|311c[-_\s]*0|311c|311l)',
    re.IGNORECASE
)

def detect_relay_type_from_name(name):
    """
    Detect relay model from RDB filename or calc sheet name.
    Returns one of: 'SEL-411L', 'SEL-421', 'SEL-311LC-1', 'SEL-311C-0', 'SEL-311L', 'SEL-311C', or None.
    """
    if not name:
        return None
    m = _RE_RELAY_TYPE.search(name)
    if not m:
        return None
    raw = m.group(1).upper().replace(' ', '').replace('_', '').replace('-', '')
    if raw.startswith('4215') or raw.startswith('421'):
        return 'SEL-421'
    if raw == '411L':
        return 'SEL-411L'
    if raw in ('311LC1', '311C1'):
        return 'SEL-311LC-1'
    if raw in ('311LC0', '311C0'):
        return 'SEL-311C-0'
    if raw == '311L':
        return 'SEL-311L'
    if raw == '311C':
        return 'SEL-311C'
    return None

def detect_relay_type_from_sheet(wb):
    """Detect relay type from workbook sheet names."""
    for sname in wb.sheetnames:
        sl = sname.lower()
        if '421-5' in sl: return 'SEL-421'
        if '421-3' in sl: return 'SEL-421'
        if '421'   in sl: return 'SEL-421'
        if '411l'  in sl: return 'SEL-411L'
        if '311l' in sl and 'c-1' in sl: return 'SEL-311LC-1'
        if '311l' in sl and 'c-0' in sl: return 'SEL-311C-0'
        if '311l'  in sl: return 'SEL-311L'
        if '311c-1' in sl: return 'SEL-311LC-1'
        if '311c-0' in sl: return 'SEL-311C-0'
        if '311c'  in sl: return 'SEL-311C'
    return None

# Full ordered list of SEL-411L settings to cross-verify  (104 total)
SEL411L_SETTINGS_TO_CHECK = [
    "RID","BID1","BID2",
    "CTRW","CTRX","PTRY","VNOMY","PTRZ","VNOMZ","Z1MAG","Z1ANG","Z0MAG","Z0ANG",
    "LL","E87L","E21MP","E21MG","E21XG","87CTP1R","87LPP","87LQP","87LGP",
    "Z1MP","Z2MP","Z3MP","Z4MP","Z5MP","Z4PD","Z1MG","Z2MG","Z3MG","Z4MG","Z5MG",
    "XG1","RG1","XG2","RG2","XG4","RG4","XG5","RG5","K0M1","K0A1","Z4GD","Z1D",
    "Z2D","Z4D","ZLF","ZLR","PLAF","NLAF","PLAR","NLAR","50P1P","67P1D","67P1TC",
    "50P2P","50P3P","50P4P","50G2P","50G3P","50G4P","50Q3P","50Q4P","51P01","51C01",
    "51TD01","51P02","50FP1","BFPU1","50RP1","NPU1","50FP2","BFPU2","50RP2","NPU2",
    "SYNCP","25VL","25VH","SYNCS1","KS1M","KS1A","SYNCS2","KS2M","KS2A",
    "27LP","59LP","27BK1P","59BK1P","27BK2P","59BK2P","PCT01PU","PMV05","PMV06",
    "PSV10","PSV12","PMV10","PMV11","PMV13","PCT16PU","PSV58","ASV041","AMV004","TMB1B",
]

# SEL-421 settings list
SEL421_SETTINGS_TO_CHECK = [
    "RID","BID1","BID2",
    "CTR","PTR","VNOM","Z1MAG","Z1ANG","Z0MAG","Z0ANG",
    "Z1MP","Z2MP","Z3MP","Z4MP","Z5MP","Z1MG","Z2MG","Z3MG","Z4MG","Z5MG",
    "XG1","RG1","XG2","RG2","XG3","RG3","XG4","RG4","K0M1","K0A1",
    "Z1D","Z2D","Z3D","Z4D","ZLF","ZLR","PLAF","NLAF","PLAR","NLAR",
    "50P1P","50P2P","50P3P","50P4P","50G1P","50G2P","50G3P","50G4P",
    "51P","51G","51C","51TD",
    "SYNCP","25VL","25VH","SYNCS1","KS1M","KS1A",
    "27P","59P","BFPU","50FP","50RP",
]

# SEL-311L settings list
SEL311L_SETTINGS_TO_CHECK = [
    "RID","BID1",
    "CTR","PTR","VNOM","Z1MAG","Z1ANG","Z0MAG","Z0ANG",
    "Z1MP","Z2MP","Z3MP","Z4MP","Z1MG","Z2MG","Z3MG","Z4MG",
    "XG1","RG1","XG2","RG2","XG4","RG4","K0M1","K0A1",
    "ZLF","ZLR","PLAF","NLAF","PLAR","NLAR",
    "50P1P","50P2P","50G1P","50G2P","50Q1P",
    "51P","51C","51TD",
    "BFPU","50FP","50RP",
]

# SEL-311C settings list (also used for SEL-311C-0 and SEL-311LC-1 as a base)
SEL311C_SETTINGS_TO_CHECK = [
    "RID","BID1",
    "CTR","PTR","VNOM","Z1MAG","Z1ANG","Z0MAG","Z0ANG",
    "Z1MP","Z2MP","Z3MP","Z4MP","Z1MG","Z2MG","Z3MG","Z4MG",
    "XG1","RG1","XG2","RG2","K0M1","K0A1",
    "ZLF","ZLR","PLAF","NLAF","PLAR","NLAR",
    "50P1P","50P2P","50G1P","50G2P",
    "51P","51C","51TD",
    "BFPU","50FP","50RP",
]

RELAY_SETTINGS_MAP = {
    'SEL-411L':   SEL411L_SETTINGS_TO_CHECK,
    'SEL-421':    SEL421_SETTINGS_TO_CHECK,
    'SEL-311L':   SEL311L_SETTINGS_TO_CHECK,
    'SEL-311LC-1':SEL311C_SETTINGS_TO_CHECK,
    'SEL-311C-0': SEL311C_SETTINGS_TO_CHECK,
    'SEL-311C':   SEL311C_SETTINGS_TO_CHECK,
}

# Settings stored in PROTSEL automation lines (L1-L6 sections) in RDB rather than S1-S6
_AUTOMATION_KEYS = {
    "PCT01PU","PMV05","PMV06","PSV10","PSV12",
    "PMV10","PMV11","PMV13","PCT16PU","PSV58","ASV041","AMV004",
}

# Regex to extract   VARNAME := value   from a PROTSEL line
_RE_ASSIGN = re.compile(r'^([A-Za-z][A-Za-z0-9]+)\s*:=\s*(.+?)(?:\s*#.*)?$')

def _read_all_relay_tabs(wb):
    """
    Read EVERY relay-type sheet found in the workbook.
    Returns dict: {relay_type_str: (settings_dict, sheet_name)}
    e.g. {'SEL-411L': ({...}, 'SEL-411L'), 'SEL-421': ({...}, 'SEL-421 Settings'), ...}
    If multiple sheets map to the same relay type, only the first (by priority order) is kept.
    """
    _priority = ["421-5", "421-3", "421", "411l", "311l", "311c"]
    ordered = sorted(
        wb.sheetnames,
        key=lambda s: next(
            (i for i, k in enumerate(_priority) if k in s.lower()), len(_priority)
        )
    )
    result = {}
    for sname in ordered:
        sl = sname.lower()
        if not any(k in sl for k in _RELAY_SHEET_KEYWORDS):
            continue
        relay_type = detect_relay_type_from_name(sname)
        if not relay_type:
            continue
        if relay_type in result:          # already have a tab for this type
            continue
        ws   = wb[sname]
        d    = {}
        # Cap row scan: relay settings never exceed ~800 rows; stop after
        # 20 consecutive blank rows (settings end, only whitespace below).
        _cap         = min(ws.max_row or 800, 800)
        _blank_run   = 0
        for row in ws.iter_rows(min_row=1, max_row=_cap,
                                 min_col=1, max_col=3, values_only=True):
            name = row[0]
            if not name or not isinstance(name, str):
                _blank_run += 1
                if _blank_run >= 20:
                    break
                continue
            _blank_run = 0
            key = name.strip().upper()
            if not key: continue
            val = row[2]
            if isinstance(val, str) and val.startswith("#"): val = None
            d[key] = val
        has_ctr = any(k in d for k in ("CTRW","CTR","CTRX","PTR","PTRY"))
        if has_ctr:
            result[relay_type] = (d, sname)
    return result


def _parse_rdb_automation_settings(rdb_sections):
    """
    Extract automation settings from:
      - PROTSEL lines in L1-L6  (PCT, PMV, PSV …)
      - AUTO_N  lines in A1-A10 (ASV, AMV …)
      - TMB1B from O1 output map
    """
    found = {}

    for sec in ["L1","L2","L3","L4","L5","L6"]:
        if sec not in rdb_sections: continue
        for _k, val in rdb_sections[sec].items():
            if not _k.startswith("PROTSEL"): continue
            m = _RE_ASSIGN.match((val or "").strip())
            if not m: continue
            vn, vv = m.group(1).upper(), m.group(2).strip()
            if vn in _AUTOMATION_KEYS and vn not in found:
                found[vn] = vv
        if len(found) >= len(_AUTOMATION_KEYS): break

    remaining = _AUTOMATION_KEYS - found.keys()
    for sec in ["A1","A2","A3","A4","A5","A6","A7","A8","A9","A10"]:
        if not remaining: break
        if sec not in rdb_sections: continue
        for _k, val in rdb_sections[sec].items():
            if not _k.upper().startswith("AUTO"): continue
            m = _RE_ASSIGN.match((val or "").strip())
            if not m: continue
            vn, vv = m.group(1).upper(), m.group(2).strip()
            if vn in remaining:
                found[vn] = vv
                remaining.discard(vn)

    o1 = rdb_sections.get("O1", {})
    tmb1b_raw = o1.get("TMB1B")
    if tmb1b_raw is not None:
        val = tmb1b_raw.split("#")[0].strip()
        found["TMB1B"] = val if val else tmb1b_raw
    return found


def _relay_vals_equal(calc_raw, rdb_str, key=None):
    """
    Compare a calc-sheet value against an RDB string value.
    - Excel error cells (#VALUE! …): skip → None.
    - Binary/N/A: RDB=N/A + calc=0/N/A → PASS (and vice-versa).
    - Numeric: round both to nearest int; also tight ±0.011 for small decimals.
    - String: case-insensitive exact match.
    - RID: strip KV/voltage info and leading station prefixes for comparison.
    Returns True / False / None.
    """
    if calc_raw is None or rdb_str is None:
        return None
    c_str = str(calc_raw).strip()
    r_str = str(rdb_str).strip()
    if not c_str or not r_str:
        return None
    if c_str.startswith("#"):          # Excel error cell — skip
        return None

    # ── RID special handling: strip voltage kV suffixes and normalize ──
    if key == "RID":
        def _norm_rid(s):
            # Remove voltage patterns like 230KV, 230 KV, (230KV)
            s2 = re.sub(r'\s*[\(\[]?\d{2,3}\s*[Kk][Vv][\)\]]?', '', s).strip()
            # Strip trailing punctuation / spaces
            s2 = re.sub(r'[\s\-_]+$', '', s2).strip()
            return s2.upper()
        c_str_cmp = _norm_rid(c_str)
        r_str_cmp = _norm_rid(r_str)
        if c_str_cmp and r_str_cmp:
            return c_str_cmp == r_str_cmp
        # Fallback to full comparison if stripping leaves empty

    c_up = c_str.upper()
    r_up = r_str.upper()

    _NA_SET   = {'N/A', 'NA', 'N\\A', 'NONE', '-'}
    _ZERO_SET = {'0', '0.0', '0.00'}
    rdb_na    = r_up in _NA_SET;  calc_na   = c_up in _NA_SET
    rdb_zero  = r_up in _ZERO_SET; calc_zero = c_up in _ZERO_SET

    if rdb_na  and (calc_na  or calc_zero): return True
    if calc_na and (rdb_na   or rdb_zero):  return True

    try:
        cv, rv = float(c_str), float(r_str)
        if round(cv) == round(rv): return True      # round-to-nearest
        return abs(cv - rv) < 0.011                 # tight tolerance
    except ValueError:
        pass

    return c_up == r_up

def parse_calc_sheet(file_bytes):
    """
    Parse calc Excel workbook.
    Single workbook open: reads Data Entry sheet + relay settings sheet in one pass,
    eliminating the previous double-open overhead.
    Falls back to row scan only for fields still missing after direct cell reads.
    """
    result = {
        "nominal_kv": None, "calc_ctrw": None, "calc_ctrx": None,
        "calc_ptry": None, "calc_ptrz": None, "ctr_w_primary": None,
        "ctr_x_primary": None, "ptry": None, "conductor_rating_from_fr": None,
        "prc_criteria_raw": None, "relay_sheet_used": None,
        "line_name": None, "relay_settings_raw": {}, "relay_type": None,
    }

    wb = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True, read_only=True)

    de_name = next((s for s in wb.sheetnames if "data entry" in s.lower()), None)
    if de_name:
        ws = wb[de_name]

        # ── Fast path: read known cell positions directly ──
        def col_e(r): return ws.cell(row=r, column=5).value
        result["nominal_kv"]               = _safe_float(col_e(16))
        result["conductor_rating_from_fr"] = _safe_int(col_e(19))
        result["ctr_w_primary"]            = _safe_int(col_e(22))
        result["ctr_x_primary"]            = _safe_int(col_e(23))
        result["ptry"]                     = _safe_int(col_e(24))
        prc_raw = col_e(34)
        if prc_raw: result["prc_criteria_raw"] = str(prc_raw).strip()

        # ── Line name: scan only first 20 rows × 5 cols ──
        for r in range(1, 20):
            for c in range(1, 6):
                v = ws.cell(row=r, column=c).value
                if v and isinstance(v, str) and _RE_LINE_NAME.search(v):
                    result["line_name"] = v.strip()
                    break
            if result["line_name"]:
                break

        # ── Fallback row scan only for fields still missing ──
        need_fallback = (
            result["ctr_w_primary"] is None or
            result["ctr_x_primary"] is None or
            result["ptry"] is None or
            result["conductor_rating_from_fr"] is None
        )
        if need_fallback:
            _de_cap = min(ws.max_row or 300, 300)
            for row in ws.iter_rows(min_row=1, max_row=_de_cap, values_only=True):
                label = " ".join(str(c).lower() for c in row if c)
                nums  = [c for c in row if isinstance(c, (int, float)) and c > 0]
                if not nums: continue
                if result["ctr_w_primary"] is None and ("w winding ct" in label or "ctr  sel 311" in label):
                    result["ctr_w_primary"] = int(max(nums))
                if result["ctr_x_primary"] is None and "x winding ct" in label:
                    result["ctr_x_primary"] = int(max(nums))
                if result["ptry"] is None and "ptr:" in label:
                    result["ptry"] = int(nums[0])
                if result["conductor_rating_from_fr"] is None and "conductor rating from fr" in label:
                    result["conductor_rating_from_fr"] = int(nums[0])
                if all(result[k] is not None for k in (
                    "ctr_w_primary", "ctr_x_primary", "ptry", "conductor_rating_from_fr"
                )):
                    break

    # ── Read ALL relay-type sheets in one workbook pass ──
    all_tabs = _read_all_relay_tabs(wb)
    wb.close()

    result["relay_settings_by_type"] = {rt: d   for rt, (d, _)  in all_tabs.items()}
    result["relay_sheet_by_type"]    = {rt: sn  for rt, (_, sn) in all_tabs.items()}

    # Primary tab (first found by priority) kept for backward-compat fields
    if all_tabs:
        primary_type       = next(iter(all_tabs))
        primary_d, p_sname = all_tabs[primary_type]
    else:
        primary_type, primary_d, p_sname = None, {}, None

    result["relay_sheet_used"]   = p_sname
    result["relay_settings_raw"] = primary_d
    result["relay_type"]         = primary_type
    if primary_d:
        result["calc_ctrw"] = _safe_int(primary_d.get("CTRW"))
        result["calc_ctrx"] = _safe_int(primary_d.get("CTRX"))
        result["calc_ptry"] = _safe_int(primary_d.get("PTRY"))
        result["calc_ptrz"] = _safe_int(primary_d.get("PTRZ"))

    if result["calc_ctrw"] is None and result["ctr_w_primary"] is not None:
        result["calc_ctrw"] = result["ctr_w_primary"] // 5
    if result["calc_ctrx"] is None and result["ctr_x_primary"] is not None:
        result["calc_ctrx"] = result["ctr_x_primary"] // 5
    if result["calc_ptry"] is None:
        result["calc_ptry"] = result["ptry"]

    return result

def parse_fr_workbook(file_bytes):
    """
    Parse FR workbook.
    Optimization: single pass over rows instead of two separate passes,
    using a state machine to handle sections 2 and 3 together.
    """
    wb  = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True, read_only=True)
    ws  = wb.active

    through_segs = set()
    loc_amps     = {}

    in_s2 = False
    in_s3 = False
    last_seg     = None
    current_loc  = None

    for row in ws.iter_rows(values_only=True):
        r0, r1 = row[0], row[1] if len(row) > 1 else None

        # ── Section boundary detection ──
        if isinstance(r0, int):
            if r0 == 2 and r1 and "limiting" in str(r1).lower():
                in_s2, in_s3 = True, False
                continue
            if r0 == 3 and r1 and "component" in str(r1).lower():
                in_s2, in_s3 = False, True
                continue
            if r0 == 4:
                break  # past all sections we care about

        # ── Section 2: through-segment detection ──
        if in_s2:
            if r0 in ('A','B','C','D','E','F','G','H','I','J','K','Z') and r1:
                last_seg = str(r1).strip()
            for ci in (0, 1):
                if ci < len(row) and row[ci] and str(row[ci]).strip().upper() == "THROUGH":
                    if last_seg: through_segs.add(last_seg)
            continue

        # ── Section 3: conductor amp collection ──
        if in_s3:
            loc_val = r1
            if loc_val and isinstance(loc_val, str) and loc_val.strip():
                s = loc_val.strip()
                if s.lower() not in {'station or line', 'line panel', 'model information'}:
                    current_loc = s
            device = str(row[2]).strip() if len(row) > 2 and row[2] else ""
            amp    = row[5] if len(row) > 5 else None
            if "conductor" in device.lower() and isinstance(amp, (int, float)) and amp > 0:
                loc = current_loc or "_unknown_"
                loc_amps.setdefault(loc, []).append(int(amp))

    wb.close()

    def _norm(s): return _RE_NORM.sub('-', str(s).lower().strip())
    through_n = {_norm(t) for t in through_segs}
    through_c = {loc: amps for loc, amps in loc_amps.items() if _norm(loc) in through_n} or loc_amps
    per_max   = {loc: max(amps) for loc, amps in through_c.items()}
    fr_rating = min(per_max.values()) if per_max else None

    return {"fr_rating": fr_rating, "through_segments": sorted(through_segs), "conductor_detail": through_c}

def parse_safe_load(content):
    """Parse safe load value from SLC file content using pre-compiled patterns."""
    for pat in _SAFE_LOAD_PATTERNS:
        m = pat.search(content)
        if m: return int(m.group(1))
    return None

def classify_prc(raw):
    if not raw:
        return {"selected": None, "label": "Not set", "not_applicable": list(ALL_PRC), "primary": "none"}
    r = raw.upper()
    if "023" in r:
        return {"selected": "PRC-023", "label": "PRC-023", "not_applicable": ["PRC-025", "PRC-026"], "primary": "023"}
    if "026" in r:
        return {"selected": "PRC-026", "label": "PRC-026", "not_applicable": ["PRC-023", "PRC-025"], "primary": "026"}
    if "025" in r:
        return {"selected": "PRC-025", "label": "PRC-025", "not_applicable": ["PRC-023", "PRC-026"], "primary": "025"}
    return {"selected": raw.strip(), "label": raw.replace("_", " ").strip(),
            "not_applicable": [p for p in ALL_PRC if p not in r], "primary": "other"}

def nums_equal(a, b):
    try: return abs(float(a) - float(b)) < 0.01
    except: return False

def _extract_port(name):
    """Extract port identifier (P1-P5, PF) from filename."""
    m = _RE_PORT.search(name or '')
    return m.group(1).upper() if m else None

# ─── No filename-based matching — grouping is by root folder structure only ──

def _run_checks(calc_data, rdb_sections, fr_result, slc_content,
                calc_name=None, rdb_name=None, fr_name=None, slc_name=None):
    results, all_errors = {}, []

    # Folder-based grouping: no cross-file name mismatch checks
    mismatches = {"ctr_ptr": [], "conductor": [], "prc": []}
    results["file_mismatches"] = mismatches

    # ── Detect relay type early — used by BOTH CTR/PTR and relay settings checks ──
    _relay_type_active = (
        detect_relay_type_from_name(rdb_name) or
        detect_relay_type_from_name(calc_name) or
        (calc_data.get("relay_type") if calc_data else None) or
        'SEL-411L'
    )
    _rsbt   = (calc_data.get("relay_settings_by_type") or {}) if calc_data else {}
    _shbt   = (calc_data.get("relay_sheet_by_type")    or {}) if calc_data else {}
    # Settings dict for the active relay type (falls back to primary/raw if not found)
    _active_relay_d     = _rsbt.get(_relay_type_active) or \
                          ((calc_data.get("relay_settings_raw") or {}) if calc_data else {})
    _active_relay_sheet = _shbt.get(_relay_type_active) or \
                          (calc_data.get("relay_sheet_used") if calc_data else None)

    # Cache the S1 section once — reused by ctr_ptr_check and relay_settings_check
    _s1_section = next((rdb_sections[n] for n in ["S1","S2","S3","S4","S5","S6"] if n in rdb_sections), {})

    if calc_data or rdb_sections:
        try:
            s1 = _s1_section
            rdb_ctrw = _safe_int(s1.get("CTRW"))
            rdb_ctrx = _safe_int(s1.get("CTRX"))
            rdb_ptry = _safe_int(s1.get("PTRY")) or _safe_int(s1.get("PTR"))
            rdb_ptrz = _safe_int(s1.get("PTRZ"))
            # Pull CTR/PTR values from the relay-type-specific calc tab
            if _active_relay_d:
                c_ctrw = _safe_int(_active_relay_d.get("CTRW"))
                c_ctrx = _safe_int(_active_relay_d.get("CTRX"))
                c_ptry = _safe_int(_active_relay_d.get("PTRY")) or _safe_int(_active_relay_d.get("PTR"))
                c_ptrz = _safe_int(_active_relay_d.get("PTRZ"))
            else:
                c_ctrw = calc_data.get("calc_ctrw") if calc_data else None
                c_ctrx = calc_data.get("calc_ctrx") if calc_data else None
                c_ptry = calc_data.get("calc_ptry")  if calc_data else None
                c_ptrz = calc_data.get("calc_ptrz")  if calc_data else None
            e22 = calc_data.get("ctr_w_primary") if calc_data else None
            e23 = calc_data.get("ctr_x_primary") if calc_data else None
            nom_kv      = calc_data.get("nominal_kv") if calc_data else None
            relay_sheet = _active_relay_sheet
            kv_str      = f"{int(nom_kv)} kV" if nom_kv else "the system"
            ctrw_ok = nums_equal(rdb_ctrw, c_ctrw) if (rdb_ctrw is not None and c_ctrw is not None) else None
            ctrx_ok = nums_equal(rdb_ctrx, c_ctrx) if (rdb_ctrx is not None and c_ctrx is not None) else None
            ptry_ok = nums_equal(rdb_ptry, c_ptry)  if (rdb_ptry is not None and c_ptry is not None) else None
            ptrz_ok = nums_equal(rdb_ptrz, c_ptrz)  if (rdb_ptrz is not None and c_ptrz is not None) else None
            ctrw_x5    = (rdb_ctrw * 5) if rdb_ctrw is not None else None
            ctrx_x5    = (rdb_ctrx * 5) if rdb_ctrx is not None else None
            ctrw_x5_ok = nums_equal(ctrw_x5, e22) if (ctrw_x5 is not None and e22 is not None) else None
            ctrx_x5_ok = nums_equal(ctrx_x5, e23) if (ctrx_x5 is not None and e23 is not None) else None
            ptry_warn = (f"Expected PTR for {kv_str} system is {c_ptry}") if ptry_ok is False and c_ptry is not None else None
            ptrz_warn = ("") if ptrz_ok is False and c_ptrz is not None else None
            passed = all(v is True or v is None for v in [ctrw_ok, ctrx_ok, ptry_ok, ptrz_ok, ctrw_x5_ok, ctrx_x5_ok])
            has_name_mismatch_ctr = bool(mismatches["ctr_ptr"])
            results["ctr_ptr_check"] = {
                "pass": passed and not has_name_mismatch_ctr, "relay_sheet": relay_sheet,
                "rdb_ctrw": rdb_ctrw, "calc_ctrw": c_ctrw, "ctrw_ok": ctrw_ok,
                "rdb_ctrx": rdb_ctrx, "calc_ctrx": c_ctrx, "ctrx_ok": ctrx_ok,
                "rdb_ptry": rdb_ptry, "calc_ptry": c_ptry, "ptry_ok": ptry_ok, "ptry_warning": ptry_warn,
                "rdb_ptrz": rdb_ptrz, "calc_ptrz": c_ptrz, "ptrz_ok": ptrz_ok, "ptrz_warning": ptrz_warn,
                "ctrw_x5": ctrw_x5, "e22": e22, "ctrw_x5_ok": ctrw_x5_ok,
                "ctrx_x5": ctrx_x5, "e23": e23, "ctrx_x5_ok": ctrx_x5_ok,
                "name_mismatches": mismatches["ctr_ptr"],
            }
            if ctrw_ok    is False: all_errors.append(f"CTRW mismatch — RDB={rdb_ctrw}, Calc ({relay_sheet})={c_ctrw}")
            if ctrx_ok    is False: all_errors.append(f"CTRX mismatch — RDB={rdb_ctrx}, Calc ({relay_sheet})={c_ctrx}")
            if ptry_ok    is False: all_errors.append(f"PTRY mismatch — RDB={rdb_ptry}, Calc={c_ptry}. {ptry_warn or ''}")
            if ptrz_ok    is False: all_errors.append(f"PTRZ mismatch — RDB={rdb_ptrz}, Calc ({relay_sheet})={c_ptrz}")
            if ctrw_x5_ok is False: all_errors.append(f"CTRW×5 mismatch — RDB CTRW×5={ctrw_x5}, Data Entry E22={e22}")
            if ctrx_x5_ok is False: all_errors.append(f"CTRX×5 mismatch — RDB CTRX×5={ctrx_x5}, Data Entry E23={e23}")
            for mm in mismatches["ctr_ptr"]: all_errors.append(mm)
        except Exception as e:
            results["ctr_ptr_check"] = {"pass": False, "error": str(e)}
            all_errors.append(f"CTR/PTR check failed: {e}")
    else:
        results["ctr_ptr_check"] = {"pass": None, "message": "Calc Sheet and RDB file not available"}

    if rdb_sections:
        port_details, port_errors, ports_in_use = [], [], []
        for pname in ["P1","P2","P3","P4","P5","PF"]:
            if pname not in rdb_sections: continue
            s       = rdb_sections[pname]
            eport   = s.get("EPORT",   "N").strip().upper()
            proto   = s.get("PROTO",   "").strip().upper()
            timeout = s.get("TIMEOUT", "").strip()
            speed   = s.get("SPEED",   "").strip()
            entry   = {"port": pname, "eport": eport, "proto": proto,
                       "timeout": timeout, "speed": speed, "checked": eport == "Y", "pass": True}
            ports_in_use.append(pname)
            if eport == "Y":
                if proto == "SEL":
                    bad = timeout.upper() in ("0", "OFF", "")
                    entry["pass"] = not bad
                    if bad:
                        msg = (f"Port {pname}: EPORT=Y, PROTO=SEL but TIMEOUT='{timeout}'"
                               f" (must not be 0 or OFF when PROTO=SEL)")
                        port_errors.append(msg); all_errors.append(msg)
                else:
                    entry["pass"] = True
            port_details.append(entry)
        results["port_check"] = {
            "pass": (len(port_errors) == 0) if port_details else None,
            "files": port_details, "errors": port_errors,
            "ports_in_use": ("Ports in use: " + ", ".join(ports_in_use)) if ports_in_use else "No active ports found in RDB",
        }
    else:
        results["port_check"] = {"pass": None, "message": "RDB file not uploaded"}

    conductor_rating_to_use = None
    if fr_result and calc_data:
        try:
            fr_rating   = fr_result["fr_rating"]
            calc_rating = calc_data.get("conductor_rating_from_fr")
            match = fr_rating is not None and calc_rating is not None and fr_rating == calc_rating
            conductor_rating_to_use = calc_rating if match else (calc_rating or fr_rating)
            has_name_mismatch_cond = bool(mismatches["conductor"])
            results["conductor_check"] = {
                "pass": match and not has_name_mismatch_cond,
                "fr_rating": fr_rating, "calc_rating": calc_rating,
                "name_mismatches": mismatches["conductor"],
            }
            if not match:
                all_errors.append(f"Conductor rating mismatch — FR Workbook={fr_rating} A, Calc Sheet={calc_rating} A")
            for mm in mismatches["conductor"]: all_errors.append(mm)
        except Exception as e:
            results["conductor_check"] = {"pass": False, "error": str(e)}
            all_errors.append(f"Conductor rating check failed: {e}")
    elif fr_result is None:
        results["conductor_check"] = {"pass": None, "message": "FR Workbook not uploaded"}
        if calc_data:
            conductor_rating_to_use = calc_data.get("conductor_rating_from_fr")
    else:
        results["conductor_check"] = {"pass": None, "message": "Calc Sheet not available"}

    # ── PRC Safe Load Check ──
    if slc_content is not None:
        try:
            safe_load = parse_safe_load(slc_content)
            cr        = conductor_rating_to_use
            prc_raw   = calc_data.get("prc_criteria_raw") if calc_data else None
            prc_info  = classify_prc(prc_raw or "")
            primary   = prc_info.get("primary", "none")
            has_name_mismatch_prc = bool(mismatches["prc"])
            if safe_load is None:
                results["safe_load_check"] = {
                    "pass": False, "message": "Could not parse Safe Load value from SLC file",
                    "prc_label": prc_info["label"], "prc_info": prc_info,
                    "name_mismatches": mismatches["prc"],
                }
                all_errors.append("Safe Load value not found in SLC file.")
            elif cr is None:
                results["safe_load_check"] = {
                    "pass": None, "safe_load": safe_load,
                    "message": "Conductor rating unavailable for comparison",
                    "prc_label": prc_info["label"], "prc_info": prc_info,
                    "name_mismatches": mismatches["prc"],
                }
            else:
                passed    = safe_load >= cr and not has_name_mismatch_prc
                load_line = f"Safe Load ({safe_load} A) {'≥' if safe_load >= cr else '<'} Conductor Rating ({cr} A)"
                results["safe_load_check"] = {
                    "pass": passed, "safe_load": safe_load, "conductor_rating": cr,
                    "prc_label": prc_info["label"], "prc_not_applicable": prc_info["not_applicable"],
                    "prc_info": prc_info, "load_line": load_line,
                    "name_mismatches": mismatches["prc"],
                }
                if safe_load < cr:
                    all_errors.append(f"Safe Load ({safe_load} A) < Conductor Rating ({cr} A)")
                for mm in mismatches["prc"]: all_errors.append(mm)
        except Exception as e:
            results["safe_load_check"] = {"pass": False, "error": str(e)}
            all_errors.append(f"Safe Load check failed: {e}")
    else:
        results["safe_load_check"] = {"pass": None, "message": "SLC file not uploaded"}

    # ── Relay Settings Check (relay-type aware) ────────────────────────────
    if calc_data and rdb_sections:
        try:
            # Use the relay type and tab already resolved at the top of _run_checks
            relay_type    = _relay_type_active
            relay_d       = _active_relay_d
            relay_sheet   = _active_relay_sheet
            settings_list = RELAY_SETTINGS_MAP.get(relay_type, SEL411L_SETTINGS_TO_CHECK)
            s1          = _s1_section
            auto_vals   = _parse_rdb_automation_settings(rdb_sections)

            detail_rows = []
            mismatched  = []

            for key in settings_list:
                calc_raw = relay_d.get(key)

                # ── Special case: LL must match both LLR and TWLL in RDB (SEL-411L only) ──
                if key == "LL" and relay_type == 'SEL-411L':
                    rdb_llr  = s1.get("LLR")
                    rdb_twll = s1.get("TWLL")
                    ok_llr   = _relay_vals_equal(calc_raw, rdb_llr, key="LL")
                    ok_twll  = _relay_vals_equal(calc_raw, rdb_twll, key="LL")
                    if ok_llr is False or ok_twll is False:
                        ok = False
                    elif ok_llr is True and ok_twll is True:
                        ok = True
                    else:
                        ok = None
                    detail_rows.append({
                        "key":      "LL",
                        "calc":     str(calc_raw) if calc_raw is not None else None,
                        "rdb":      f"LLR={rdb_llr}, TWLL={rdb_twll}",
                        "rdb_llr":  str(rdb_llr)  if rdb_llr  is not None else None,
                        "rdb_twll": str(rdb_twll) if rdb_twll is not None else None,
                        "ok_llr":   ok_llr,
                        "ok_twll":  ok_twll,
                        "ok":       ok,
                        "dual":     True,
                    })
                    if ok is False:
                        mismatched.append(
                            f"{relay_type} LL mismatch — Calc={calc_raw}, "
                            f"RDB LLR={rdb_llr}, TWLL={rdb_twll}"
                        )
                    continue

                # ── Normal single-value lookup ────────────────────────────────
                # RID, BID1, BID2 live in the [G1] section of the RDB
                if key in {"RID", "BID1", "BID2"}:
                    g1_sec = (rdb_sections.get("G1")
                              or rdb_sections.get("SET")
                              or rdb_sections.get("ID")
                              or {})
                    rdb_val = g1_sec.get(key)
                elif key in _AUTOMATION_KEYS or key == "TMB1B":
                    rdb_val = auto_vals.get(key)
                else:
                    rdb_val = s1.get(key)

                ok = _relay_vals_equal(calc_raw, rdb_val, key=key)
                # Classify: not_in_calc if calc_raw is None/missing, not_in_rdb if rdb_val is None/missing
                not_in_calc = (calc_raw is None or str(calc_raw).strip() == "")
                not_in_rdb  = (rdb_val  is None or str(rdb_val).strip()  == "")
                detail_rows.append({
                    "key":         key,
                    "calc":        str(calc_raw) if calc_raw is not None else None,
                    "rdb":         str(rdb_val)  if rdb_val  is not None else None,
                    "ok":          ok,
                    "not_in_calc": not_in_calc,
                    "not_in_rdb":  not_in_rdb,
                })
                if ok is False:
                    mismatched.append(
                        f"{relay_type} {key} mismatch — "
                        f"RDB={rdb_val}, Calc ({relay_sheet})={calc_raw}"
                    )
                    # NOTE: NOT added to all_errors — shown only in relay settings card

            results["relay_settings_check"] = {
                "pass":        len(mismatched) == 0,
                "relay_sheet": relay_sheet,
                "relay_type":  relay_type,
                "detail":      detail_rows,
                "mismatches":  mismatched,
            }
        except Exception as e:
            results["relay_settings_check"] = {"pass": False, "error": str(e)}
            all_errors.append(f"Relay settings check failed: {e}")
    else:
        results["relay_settings_check"] = {
            "pass": None,
            "message": "Calc Sheet or RDB not available for relay settings check",
        }

    # ── Group Values Consistency Check ────────────────────────────────────────
    # ── Group Values Consistency Check ────────────────────────────────────────
    # S1 is the reference (it is copied to all other groups).
    # Compare S2..S6 against S1 and flag any group whose values differ.
    # NOTE: no entries are added to all_errors — this is a warning-only check
    #       and must NOT affect the Issues Found table or the pass/fail result.
    _GROUP_SECTIONS = ["S1","S2","S3","S4","S5","S6"]
    _present_groups = {g: rdb_sections[g] for g in _GROUP_SECTIONS if g in rdb_sections}

    if "S1" in _present_groups and len(_present_groups) >= 2:
        try:
            s1_data      = _present_groups["S1"]
            other_groups = {g: d for g, d in _present_groups.items() if g != "S1"}

            # All keys present in S1 or in any other group
            all_keys = set(s1_data.keys())
            for _sec_data in other_groups.values():
                all_keys.update(_sec_data.keys())

            differing_keys = []   # list of dicts describing each mismatch
            for _key in sorted(all_keys):
                s1_val   = s1_data.get(_key)
                row_vals = {"S1": s1_val}
                outlier_groups = []
                for grp, gdata in other_groups.items():
                    gval = gdata.get(_key)
                    row_vals[grp] = gval
                    if gval != s1_val:
                        outlier_groups.append(grp)

                if outlier_groups:
                    differing_keys.append({
                        "key":            _key,
                        "s1_value":       s1_val,        # reference value
                        "values":         row_vals,       # {group: value}
                        "outlier_groups": outlier_groups, # groups that differ from S1
                    })

            gvc_pass = len(differing_keys) == 0
            results["group_values_check"] = {
                "pass":            gvc_pass,
                "groups_checked":  list(_present_groups.keys()),
                "differing_count": len(differing_keys),
                "differences":     differing_keys,
                # NO entries added to all_errors — warning card only
            }
        except Exception as e:
            results["group_values_check"] = {"pass": False, "error": str(e)}
            # intentionally NOT added to all_errors
    elif "S1" not in _present_groups and len(_present_groups) >= 1:
        results["group_values_check"] = {
            "pass": None,
            "message": "S1 group not found — cannot use as reference.",
            "groups_checked": list(_present_groups.keys()),
        }
    elif len(_present_groups) < 2:
        results["group_values_check"] = {
            "pass": None,
            "message": "Only one group section found — nothing to compare.",
            "groups_checked": list(_present_groups.keys()),
        }
    else:
        results["group_values_check"] = {
            "pass": None,
            "message": "No group sections (S1-S6) found in RDB.",
            "groups_checked": [],
        }

    return results, all_errors, (len(all_errors) == 0)


# ─── VERSION / UPDATE ENDPOINTS ──────────────────────────────────────────────
@app.route("/api/version")
def version():
    return jsonify({"version": APP_VERSION})

@app.route("/api/check_update")
def check_update():
    import urllib.request, json as _json
    GITHUB_LATEST = "https://api.github.com/repos/phanisaisadhanala/Compliance_Checker/releases/latest"
    try:
        req = urllib.request.Request(GITHUB_LATEST, headers={"User-Agent": "PhasorGrid"})
        with urllib.request.urlopen(req, timeout=5) as resp:
            data = _json.loads(resp.read())
        latest = data.get("tag_name", "").lstrip("v")
        download_url = next(
            (a["browser_download_url"] for a in data.get("assets", [])
             if a["name"].endswith(".exe")), None
        )
        update_available = latest and latest != APP_VERSION
        return jsonify({
            "current": APP_VERSION, "latest": latest,
            "update_available": update_available, "download_url": download_url,
        })
    except Exception as e:
        return jsonify({"current": APP_VERSION, "update_available": False, "error": str(e)})


# ─── SINGLE CHECK ─────────────────────────────────────────────────────────────
@app.route("/api/check", methods=["POST"])
def check():
    results_top, all_errors = {}, []
    calc_file = request.files.get("calc_sheet")
    rdb_file  = request.files.get("rdb_file")
    fr_file   = request.files.get("fr_workbook")
    slc_file  = request.files.get("sel_file")  # field name kept for API compat
    if not calc_file and not any([rdb_file, fr_file, slc_file]):
        return jsonify({"success": False, "errors": ["Please upload the Calc Sheet and at least one supporting file."], "results": {}, "_no_table": True})
    if not calc_file:
        return jsonify({"success": False, "errors": ["Please upload the Calc Sheet first."], "results": {}, "_no_table": True})
    if not any([rdb_file, fr_file, slc_file]):
        return jsonify({"success": False, "errors": ["Please upload at least one supporting file (RDB, FR Workbook, or SLC)."], "results": {}, "_no_table": True})
    calc_data = None
    try:
        calc_data = parse_calc_sheet(calc_file.read())
        results_top["calc_sheet"] = {"parsed": True, "values": calc_data}
    except Exception as e:
        results_top["calc_sheet"] = {"parsed": False, "error": str(e)}
        all_errors.append(f"Failed to parse Calc Sheet: {e}")
    rdb_sections = {}
    if rdb_file:
        try:
            raw = rdb_file.read()
            text = extract_rdb_text(raw)
            rdb_sections = parse_rdb_sections(text)
            results_top["rdb_parsed"] = {"ok": True, "sections": list(rdb_sections.keys())}
        except Exception as e:
            results_top["rdb_parsed"] = {"ok": False, "error": str(e)}
            all_errors.append(f"Failed to parse RDB file: {e}")
    else:
        results_top["rdb_parsed"] = {"ok": False, "message": "RDB file not uploaded"}
    fr_result = None
    if fr_file:
        try: fr_result = parse_fr_workbook(fr_file.read())
        except Exception as e: all_errors.append(f"Failed to parse FR Workbook: {e}")
    slc_content = None
    if slc_file:
        try: slc_content = slc_file.read().decode("utf-8", errors="ignore")
        except Exception as e: all_errors.append(f"Failed to read SLC file: {e}")

    check_results, check_errors, success = _run_checks(
        calc_data, rdb_sections, fr_result, slc_content,
        calc_name=calc_file.filename if calc_file else None,
        rdb_name=rdb_file.filename   if rdb_file  else None,
        fr_name=fr_file.filename     if fr_file   else None,
        slc_name=slc_file.filename   if slc_file  else None,
    )
    all_errors.extend(check_errors)
    relay_fail = check_results.get("relay_settings_check", {}).get("pass") is False
    return jsonify({"success": len(all_errors) == 0 and not relay_fail, "errors": all_errors,
                    "results": {**results_top, **check_results}, "_no_table": False})


# ─── MULTI CHECK (legacy, kept for compatibility) ─────────────────────────────
@app.route("/api/check_multi", methods=["POST"])
def check_multi():
    """Legacy endpoint — deprecated. Grouping MUST use root folder structure.
    Use /api/batch_group_check instead (folder-based submission).
    This endpoint is kept for backward compatibility only and returns an error.
    """
    return jsonify({
        "success": False,
        "summary": {"total_groups": 0, "total_rdb": 0, "passed": 0, "failed": 0},
        "groups": [],
        "errors": [
            "The legacy multi-file endpoint is disabled. "
            "Grouping MUST be based on root folder structure only. "
            "Please use the Group RDB Check mode (folder drop) which uses /api/batch_group_check."
        ]
    }), 400


# ─── GROUP RDB CHECK — New endpoint for folder-based submission ───────────────
@app.route("/api/group_check", methods=["POST"])
def group_check():
    """
    Accepts folder-structured file upload.
    FormData fields:
      calc_sheet    — single calc xlsx/xlsm
      rdb_files[]   — one or more .rdb files
      fr_workbook   — single FR workbook (optional)
      sel_files[]   — one or more SLC .txt files (field name kept for frontend compat)
      group_name    — (optional) display name of the root folder

    Returns same structure as /api/check_multi but with a single group.
    """
    calc_file  = request.files.get("calc_sheet")
    rdb_files  = request.files.getlist("rdb_files[]") or request.files.getlist("rdb_files")
    fr_file    = request.files.get("fr_workbook")
    slc_files  = request.files.getlist("sel_files[]") or request.files.getlist("sel_files")
    group_name = request.form.get("group_name", "Group Check")

    errors = []
    if not calc_file:
        return jsonify({"success": False, "errors": ["Calc Sheet is required for Group Check."],
                        "summary": {}, "groups": []}), 400
    if not rdb_files:
        return jsonify({"success": False, "errors": ["At least one RDB file is required."],
                        "summary": {}, "groups": []}), 400

    # ── Parse shared files once (calc + FR) ──
    calc_bytes = calc_file.read()
    calc_data  = None
    try:
        calc_data = parse_calc_sheet(calc_bytes)
    except Exception as e:
        errors.append(f"Failed to parse Calc Sheet: {e}")

    fr_result = None
    if fr_file:
        try: fr_result = parse_fr_workbook(fr_file.read())
        except Exception as e: errors.append(f"Failed to parse FR Workbook: {e}")

    # ── Build SLC lookup by port ──
    slc_by_port  = {}
    slc_default  = None
    slc_default_name = None
    for sf in slc_files:
        try: content = sf.read().decode("utf-8", errors="ignore")
        except: continue
        port = _extract_port(sf.filename)
        if port:
            if port not in slc_by_port:
                slc_by_port[port] = (content, sf.filename)
        else:
            if slc_default is None:
                slc_default = content
                slc_default_name = sf.filename

    def pick_slc(port):
        if port and port in slc_by_port: return slc_by_port[port]
        if slc_default is not None:      return slc_default, slc_default_name
        if slc_by_port:                  return next(iter(slc_by_port.values()))
        return None, None

    # ── Read all RDB bytes eagerly (before threads) ──
    rdb_items = []
    for rdb_f in rdb_files:
        fname = rdb_f.filename or "unknown.rdb"
        try:    raw = rdb_f.read()
        except: raw = b""
        rdb_items.append((fname, raw))

    # ── Process each RDB in parallel ──
    def process_rdb(fname, raw):
        port  = _extract_port(fname)
        ferrs = list(errors)
        rdb_sections = {}
        try:
            text = extract_rdb_text(raw)
            rdb_sections = parse_rdb_sections(text)
        except Exception as e:
            ferrs.append(f"Failed to parse RDB '{fname}': {e}")

        slc_content, slc_name_used = pick_slc(port)
        check_res, check_errs, _ = _run_checks(
            calc_data, rdb_sections, fr_result, slc_content,
            calc_name=calc_file.filename if calc_file else None,
            rdb_name=fname,
            fr_name=fr_file.filename if fr_file else None,
            slc_name=slc_name_used,
        )
        ferrs.extend(check_errs)
        ok = len(ferrs) == 0
        return {
            "file_name": fname, "port": port,
            "success": ok, "errors": ferrs, "results": check_res,
        }

    group_results = []
    futures = {_FILE_EXECUTOR.submit(process_rdb, fname, raw): fname for fname, raw in rdb_items}
    # Preserve submission order in results
    fname_to_result = {}
    for future in as_completed(futures):
        try:   fname_to_result[futures[future]] = future.result()
        except Exception as e:
            fname_to_result[futures[future]] = {
                "file_name": futures[future], "port": None,
                "success": False, "errors": [str(e)], "results": {},
            }
    for fname, _ in rdb_items:
        group_results.append(fname_to_result[fname])

    total_rdb = len(group_results)
    passed    = sum(1 for r in group_results if r["success"])
    failed    = total_rdb - passed

    all_ok = failed == 0
    return jsonify({
        "success": all_ok,
        "summary": {
            "total_groups": 1, "total_rdb": total_rdb,
            "passed": passed, "failed": failed,
        },
        "groups": [{
            "group_name": group_name,
            "group_key": "group_0",
            "summary": {"total_rdb": total_rdb, "passed": passed, "failed": failed},
            "files": {
                "calc": calc_file.filename if calc_file else None,
                "rdb": [fname for fname, _ in rdb_items],
                "fr":  [fr_file.filename] if fr_file else [],
                "sel": [s.filename for s in slc_files],
            },
            "results": group_results,
        }],
    })


# ─── BATCH GROUP CHECK — 100+ folders in one request ─────────────────────────
@app.route("/api/batch_group_check", methods=["POST"])
def batch_group_check():
    """
    Accepts N job folders in a single FormData payload.
    Each group i is identified by the field-name suffix _i:
      group_name_i      — folder display name
      calc_sheet_i      — single .xlsx/.xlsm calc sheet
      rdb_files_i[]     — one or more .rdb files
      fr_workbook_i     — optional FR workbook .xlsx
      sel_files_i[]     — optional SLC .txt files (field name kept for frontend compat)

    Frontend sends group_count to tell us how many groups to expect.
    Returns same JSON schema as /api/check_multi.

    Optimization: groups are processed in parallel using a thread pool.
    Within each group, shared files (calc, FR) are parsed once and RDB
    files are also processed in parallel.
    """
    try:
        group_count = int(request.form.get("group_count", 0))
    except (ValueError, TypeError):
        return jsonify({"success": False, "errors": ["Invalid group_count."],
                        "summary": {}, "groups": []}), 400

    if group_count == 0:
        return jsonify({"success": False, "errors": ["No groups received."],
                        "summary": {}, "groups": []}), 400

    # ── Eagerly read all file bytes before spawning threads ──
    # Flask request context is not thread-safe; read everything up front.
    group_specs = []
    for idx in range(group_count):
        group_name  = request.form.get(f"group_name_{idx}", f"Group {idx+1}")
        calc_file   = request.files.get(f"calc_sheet_{idx}")
        fr_file     = request.files.get(f"fr_workbook_{idx}")
        rdb_files   = (request.files.getlist(f"rdb_files_{idx}[]") or
                       request.files.getlist(f"rdb_files_{idx}"))
        slc_files   = (request.files.getlist(f"sel_files_{idx}[]") or
                       request.files.getlist(f"sel_files_{idx}"))

        calc_bytes  = calc_file.read()  if calc_file else None
        calc_fname  = calc_file.filename if calc_file else None
        fr_bytes    = fr_file.read()    if fr_file   else None
        fr_fname    = fr_file.filename  if fr_file   else None

        rdb_items = [(f.filename or f"unknown_{i}.rdb", f.read())
                     for i, f in enumerate(rdb_files)]

        slc_items = []
        for sf in slc_files:
            try:    content = sf.read().decode("utf-8", errors="ignore")
            except: content = ""
            slc_items.append((sf.filename, content))

        group_specs.append({
            "idx":        idx,
            "group_name": group_name,
            "calc_bytes": calc_bytes,
            "calc_fname": calc_fname,
            "fr_bytes":   fr_bytes,
            "fr_fname":   fr_fname,
            "rdb_items":  rdb_items,
            "slc_items":  slc_items,
        })

    def _process_group(spec):
        idx        = spec["idx"]
        group_name = spec["group_name"]
        calc_bytes = spec["calc_bytes"]
        calc_fname = spec["calc_fname"]
        fr_bytes   = spec["fr_bytes"]
        fr_fname   = spec["fr_fname"]
        rdb_items  = spec["rdb_items"]
        slc_items  = spec["slc_items"]

        group_errors = []

        # ── Parse calc sheet + FR workbook IN PARALLEL (both are independent) ──
        calc_future = _FILE_EXECUTOR.submit(parse_calc_sheet, calc_bytes) if calc_bytes else None
        fr_future   = _FILE_EXECUTOR.submit(parse_fr_workbook, fr_bytes)  if fr_bytes  else None

        calc_data = None
        if calc_future:
            try:
                calc_data = calc_future.result()
            except Exception as e:
                group_errors.append(f"Failed to parse Calc Sheet: {e}")
        else:
            group_errors.append("Calc Sheet missing for this group.")

        fr_result = None
        if fr_future:
            try:
                fr_result = fr_future.result()
            except Exception as e:
                group_errors.append(f"Failed to parse FR Workbook: {e}")

        # ── Build SLC lookup ──
        slc_by_port  = {}
        slc_default  = None
        slc_default_name = None
        for sf_fname, content in slc_items:
            port = _extract_port(sf_fname)
            if port:
                if port not in slc_by_port:
                    slc_by_port[port] = (content, sf_fname)
            else:
                if slc_default is None:
                    slc_default = content
                    slc_default_name = sf_fname

        def pick_slc(port):
            if port and port in slc_by_port: return slc_by_port[port]
            if slc_default is not None:      return slc_default, slc_default_name
            if slc_by_port:                  return next(iter(slc_by_port.values()))
            return None, None

        if not rdb_items:
            return {
                "group_name": group_name, "group_key": f"group_{idx}",
                "summary": {"total_rdb": 0, "passed": 0, "failed": 0},
                "files": {
                    "calc": calc_fname, "rdb": [], "fr": [fr_fname] if fr_fname else [],
                    "sel": [sf for sf, _ in slc_items],
                },
                "results": [],
                "warning": "No .rdb files provided for this group.",
                "_g_total": 0, "_g_passed": 0, "_g_failed": 0,
            }

        # ── Process RDB files in parallel within the group ──
        def process_rdb(fname, raw):
            port  = _extract_port(fname)
            ferrs = list(group_errors)
            rdb_sections = {}
            try:
                text = extract_rdb_text(raw)
                rdb_sections = parse_rdb_sections(text)
            except Exception as e:
                ferrs.append(f"Failed to parse RDB '{fname}': {e}")

            slc_content, slc_name_used = pick_slc(port)
            check_res, check_errs, _ = _run_checks(
                calc_data, rdb_sections, fr_result, slc_content,
                calc_name=calc_fname, rdb_name=fname,
                fr_name=fr_fname, slc_name=slc_name_used,
            )
            ferrs.extend(check_errs)
            # Also fail the RDB if SEL-411L relay settings check has mismatches
            relay_check = check_res.get("relay_settings_check", {})
            if relay_check.get("pass") is False:
                ok = False
            else:
                ok = len(ferrs) == 0
            return {
                "file_name": fname, "port": port,
                "success": ok, "errors": ferrs, "results": check_res,
            }

        rdb_futures = {_FILE_EXECUTOR.submit(process_rdb, fname, raw): fname
                       for fname, raw in rdb_items}
        fname_to_result = {}
        for future in as_completed(rdb_futures):
            fn = rdb_futures[future]
            try:   fname_to_result[fn] = future.result()
            except Exception as e:
                fname_to_result[fn] = {
                    "file_name": fn, "port": None,
                    "success": False, "errors": [str(e)], "results": {},
                }

        # Restore submission order
        group_results = [fname_to_result[fname] for fname, _ in rdb_items]
        g_total  = len(group_results)
        g_passed = sum(1 for r in group_results if r["success"])
        g_failed = g_total - g_passed

        return {
            "group_name": group_name, "group_key": f"group_{idx}",
            "summary": {"total_rdb": g_total, "passed": g_passed, "failed": g_failed},
            "files": {
                "calc": calc_fname,
                "rdb":  [fname for fname, _ in rdb_items],
                "fr":   [fr_fname] if fr_fname else [],
                "sel":  [sf for sf, _ in slc_items],
            },
            "results": group_results,
            "_g_total": g_total, "_g_passed": g_passed, "_g_failed": g_failed,
        }

    # ── Dispatch all groups in parallel ──
    idx_to_future = {spec["idx"]: _GROUP_EXECUTOR.submit(_process_group, spec)
                     for spec in group_specs}
    idx_to_out = {}
    for idx, future in idx_to_future.items():
        try:   idx_to_out[idx] = future.result()
        except Exception as e:
            idx_to_out[idx] = {
                "group_name": f"Group {idx+1}", "group_key": f"group_{idx}",
                "summary": {"total_rdb": 0, "passed": 0, "failed": 0},
                "files": {}, "results": [],
                "error": str(e),
                "_g_total": 0, "_g_passed": 0, "_g_failed": 0,
            }

    # ── Assemble final response in original order ──
    all_groups_out = []
    total_rdb_all = passed_all = failed_all = 0
    for idx in range(group_count):
        out = idx_to_out[idx]
        total_rdb_all += out.pop("_g_total",  0)
        passed_all    += out.pop("_g_passed", 0)
        failed_all    += out.pop("_g_failed", 0)
        all_groups_out.append(out)

    return jsonify({
        "success": failed_all == 0,
        "summary": {
            "total_groups": len(all_groups_out),
            "total_rdb":    total_rdb_all,
            "passed":       passed_all,
            "failed":       failed_all,
        },
        "groups": all_groups_out,
    })


@app.route("/health")
def health():
    return jsonify({"status": "ok", "version": APP_VERSION})


if __name__ == "__main__":
    app.run(debug=False, port=5051, host="127.0.0.1")