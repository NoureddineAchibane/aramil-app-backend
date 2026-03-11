from fastapi import FastAPI, HTTPException, Query
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import StreamingResponse
from pydantic import BaseModel
from typing import Optional, List
import csv, io, uuid, os, re
from datetime import date, datetime
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

app = FastAPI(title="Aramilat — Gestion", version="2.0")
app.add_middleware(CORSMiddleware, allow_origins=["*"], allow_methods=["*"], allow_headers=["*"])

DATA_DIR       = os.path.join(os.path.dirname(__file__), "data")
ARAMILAT_CSV   = os.path.join(DATA_DIR, "aramilat.csv")
ENFANTS_CSV    = os.path.join(DATA_DIR, "enfants.csv")
os.makedirs(DATA_DIR, exist_ok=True)

A_FIELDS = ["id","nom","prenom","date_naissance","cin","date_deces_mari",
            "nom_mari","prenom_mari","adresse","telephone","notes"]
E_FIELDS = ["id","aramila_id","nom","prenom","sexe","date_naissance",
            "taille_vetements","taille_chaussures"]

# ─── CSV helpers ───────────────────────────────────────────

def init_csv(path, fields):
    if not os.path.exists(path):
        with open(path,"w",newline="",encoding="utf-8") as f:
            csv.DictWriter(f, fieldnames=fields).writeheader()

init_csv(ARAMILAT_CSV, A_FIELDS)
init_csv(ENFANTS_CSV,  E_FIELDS)

def read_csv(path):
    if not os.path.exists(path): return []
    with open(path,"r",encoding="utf-8") as f:
        return list(csv.DictReader(f))

def write_csv(path, fields, rows):
    with open(path,"w",newline="",encoding="utf-8") as f:
        w = csv.DictWriter(f, fieldnames=fields)
        w.writeheader(); w.writerows(rows)

# ─── Age / date helpers ────────────────────────────────────

def parse_date(s: str):
    """Parse YYYY-MM-DD → date object or None."""
    try:
        return datetime.strptime(s.strip(), "%Y-%m-%d").date()
    except Exception:
        return None

def calc_age(dob_str: str) -> Optional[int]:
    d = parse_date(dob_str)
    if not d: return None
    today = date.today()
    return today.year - d.year - ((today.month, today.day) < (d.month, d.day))

def years_since(d_str: str) -> Optional[int]:
    """Years elapsed since a date (e.g. since death)."""
    return calc_age(d_str)   # same formula

# ─── Smart filter engine ───────────────────────────────────
#
# Each filter_* param is a string like:
#   ">=30"   "<=5"   "=Casablanca"   "LIKE casab"   "BETWEEN 2010,2020"
#   "IN M,F"  "NOT NULL"  "NULL"   or bare text (implicit LIKE/=)
#
# For date fields the operand can be a year (YYYY) or full date (YYYY-MM-DD).

OP_RE = re.compile(
    r'^(>=|<=|!=|>|<|=|LIKE|ILIKE|BETWEEN|IN|NOT NULL|NULL)\s*(.*)',
    re.IGNORECASE
)

def coerce_numeric(val: str):
    """Try int then float."""
    try:    return int(val)
    except Exception:
        try:    return float(val)
        except Exception: return None

def apply_op(op: str, field_raw: str, operand: str) -> bool:
    """Apply a single filter operation to a raw string field value."""
    op = op.upper()
    fv = field_raw.strip()

    if op == "NULL":
        return fv == ""
    if op == "NOT NULL":
        return fv != ""

    if op in ("LIKE", "ILIKE"):
        return operand.lower() in fv.lower()

    if op == "IN":
        choices = [c.strip().lower() for c in operand.split(",")]
        return fv.lower() in choices

    if op == "BETWEEN":
        parts = [p.strip() for p in operand.split(",")]
        if len(parts) != 2: return True
        lo, hi = parts
        # Try as dates first
        d_fv = parse_date(fv)
        d_lo = parse_date(lo) or (date(int(lo),1,1) if lo.isdigit() else None)
        d_hi = parse_date(hi) or (date(int(hi),12,31) if hi.isdigit() else None)
        if d_fv and d_lo and d_hi:
            return d_lo <= d_fv <= d_hi
        # Fallback numeric
        n_fv = coerce_numeric(fv)
        n_lo = coerce_numeric(lo)
        n_hi = coerce_numeric(hi)
        if n_fv is not None and n_lo is not None and n_hi is not None:
            return n_lo <= n_fv <= n_hi
        return True

    # Comparison operators: >=  <=  >  <  =  !=
    # Try numeric first, then date, then string
    n_op  = coerce_numeric(operand)
    n_fv  = coerce_numeric(fv)
    if n_op is not None and n_fv is not None:
        if op == ">=": return n_fv >= n_op
        if op == "<=": return n_fv <= n_op
        if op == ">":  return n_fv >  n_op
        if op == "<":  return n_fv <  n_op
        if op == "=":  return n_fv == n_op
        if op == "!=": return n_fv != n_op

    d_fv = parse_date(fv)
    d_op = parse_date(operand)
    # Allow year-only operand: ">=2015" on a date field
    if not d_op and operand.isdigit() and len(operand)==4:
        d_op = date(int(operand), 1, 1) if op in (">",">=") else date(int(operand), 12, 31)
    if d_fv and d_op:
        if op == ">=": return d_fv >= d_op
        if op == "<=": return d_fv <= d_op
        if op == ">":  return d_fv >  d_op
        if op == "<":  return d_fv <  d_op
        if op == "=":  return d_fv == d_op
        if op == "!=": return d_fv != d_op

    # String equality / contains
    if op == "=":  return fv.lower() == operand.lower()
    if op == "!=": return fv.lower() != operand.lower()
    # Default fallback: contains
    return operand.lower() in fv.lower()


def parse_filter(expr: str):
    """
    Parse a filter expression. Returns (op, operand) or (None, raw_text).
    """
    if not expr:
        return None, ""
    m = OP_RE.match(expr.strip())
    if m:
        op = m.group(1).upper()
        operand = m.group(2).strip()
        if op in ("NULL","NOT NULL"):
            return op, ""
        return op, operand
    # Bare text → implicit LIKE
    return "LIKE", expr.strip()


def filter_field(row_val: str, expr: str) -> bool:
    """Return True if row_val satisfies filter expression."""
    op, operand = parse_filter(expr)
    if not op:
        return True
    return apply_op(op, row_val, operand)


def filter_age(dob_str: str, expr: str) -> bool:
    """Apply filter expression against computed age."""
    age = calc_age(dob_str)
    if age is None:
        op, _ = parse_filter(expr)
        return op in ("NULL", None)
    return filter_field(str(age), expr)


def filter_annees_veuvage(deces_str: str, expr: str) -> bool:
    """Years of widowhood."""
    years = years_since(deces_str)
    if years is None:
        return False
    return filter_field(str(years), expr)


def row_matches(r: dict, enfants_count: int, params: dict) -> bool:
    """
    Apply all active filters to an aramila row.
    params keys: q, nom, prenom, cin, nom_mari, prenom_mari,
                 adresse, telephone, notes,
                 age, date_naissance, date_deces_mari,
                 nb_enfants, annees_veuvage,
                 sexe_enfants (filter on children's sexe)
    """
    # Full-text search
    if params.get("q"):
        blob = " ".join(v for v in r.values() if v).lower()
        if params["q"].lower() not in blob:
            return False

    # Simple text fields
    for field in ("nom","prenom","cin","nom_mari","prenom_mari","adresse","telephone","notes"):
        val = params.get(field)
        if val and not filter_field(r.get(field,""), val):
            return False

    # Date fields
    if params.get("date_naissance") and not filter_field(r.get("date_naissance",""), params["date_naissance"]):
        return False
    if params.get("date_deces_mari") and not filter_field(r.get("date_deces_mari",""), params["date_deces_mari"]):
        return False

    # Computed: age
    if params.get("age") and not filter_age(r.get("date_naissance",""), params["age"]):
        return False

    # Computed: années de veuvage
    if params.get("annees_veuvage") and not filter_annees_veuvage(r.get("date_deces_mari",""), params["annees_veuvage"]):
        return False

    # Computed: nb_enfants
    if params.get("nb_enfants") and not filter_field(str(enfants_count), params["nb_enfants"]):
        return False

    return True

# ─── Pydantic models ───────────────────────────────────────

class AramilaIn(BaseModel):
    nom: str
    prenom: str
    date_naissance: Optional[str] = None
    cin: Optional[str] = None
    date_deces_mari: Optional[str] = None
    nom_mari: Optional[str] = None
    prenom_mari: Optional[str] = None
    adresse: Optional[str] = None
    telephone: Optional[str] = None
    notes: Optional[str] = None

class EnfantIn(BaseModel):
    nom: str
    prenom: str
    sexe: Optional[str] = None
    date_naissance: Optional[str] = None
    taille_vetements: Optional[str] = None
    taille_chaussures: Optional[str] = None

# ─── Filter schema endpoint (for frontend autocomplete) ────

@app.get("/filter-schema")
def filter_schema():
    """Returns the list of filterable fields with their types, for the UI."""
    return [
        {"key":"q",               "label":"Recherche globale",      "type":"text",    "ops":["LIKE"]},
        {"key":"nom",             "label":"Nom",                    "type":"text",    "ops":["LIKE","=","!=","NOT NULL","NULL"]},
        {"key":"prenom",          "label":"Prénom",                 "type":"text",    "ops":["LIKE","=","!=","NOT NULL","NULL"]},
        {"key":"cin",             "label":"CIN",                    "type":"text",    "ops":["=","LIKE","NOT NULL","NULL"]},
        {"key":"adresse",         "label":"Adresse",                "type":"text",    "ops":["LIKE","=","NOT NULL","NULL"]},
        {"key":"telephone",       "label":"Téléphone",              "type":"text",    "ops":["LIKE","=","NOT NULL","NULL"]},
        {"key":"nom_mari",        "label":"Nom du mari",            "type":"text",    "ops":["LIKE","=","!=","NOT NULL","NULL"]},
        {"key":"prenom_mari",     "label":"Prénom du mari",         "type":"text",    "ops":["LIKE","=","NOT NULL","NULL"]},
        {"key":"age",             "label":"Âge (aramila)",          "type":"number",  "ops":[">=","<=",">","<","=","BETWEEN"]},
        {"key":"date_naissance",  "label":"Date de naissance",      "type":"date",    "ops":[">=","<=","=","BETWEEN","NOT NULL","NULL"]},
        {"key":"date_deces_mari", "label":"Date décès du mari",     "type":"date",    "ops":[">=","<=","=","BETWEEN","NOT NULL","NULL"]},
        {"key":"annees_veuvage",  "label":"Années de veuvage",      "type":"number",  "ops":[">=","<=",">","<","=","BETWEEN"]},
        {"key":"nb_enfants",      "label":"Nombre d'enfants",       "type":"number",  "ops":[">=","<=",">","<","=","BETWEEN"]},
        {"key":"notes",           "label":"Notes",                  "type":"text",    "ops":["LIKE","NOT NULL","NULL"]},
    ]

# ─── ARAMILAT CRUD ─────────────────────────────────────────

def _list_aramilat(params: dict):
    rows    = read_csv(ARAMILAT_CSV)
    enfants = read_csv(ENFANTS_CSV)
    counts  = {}
    for e in enfants:
        counts[e["aramila_id"]] = counts.get(e["aramila_id"], 0) + 1

    result = []
    for r in rows:
        cnt = counts.get(r["id"], 0)
        if row_matches(r, cnt, params):
            r["nb_enfants"] = cnt
            result.append(r)
    return result

@app.get("/aramilat")
def list_aramilat(
    q:               Optional[str] = None,
    nom:             Optional[str] = None,
    prenom:          Optional[str] = None,
    cin:             Optional[str] = None,
    nom_mari:        Optional[str] = None,
    prenom_mari:     Optional[str] = None,
    adresse:         Optional[str] = None,
    telephone:       Optional[str] = None,
    notes:           Optional[str] = None,
    date_naissance:  Optional[str] = None,
    date_deces_mari: Optional[str] = None,
    age:             Optional[str] = None,
    annees_veuvage:  Optional[str] = None,
    nb_enfants:      Optional[str] = None,
):
    return _list_aramilat(locals())

@app.post("/aramilat", status_code=201)
def create_aramila(data: AramilaIn):
    rows = read_csv(ARAMILAT_CSV)
    row  = {"id": str(uuid.uuid4()), **data.model_dump()}
    rows.append(row); write_csv(ARAMILAT_CSV, A_FIELDS, rows)
    return row

@app.get("/aramilat/{id}")
def get_aramila(id: str):
    for r in read_csv(ARAMILAT_CSV):
        if r["id"] == id: return r
    raise HTTPException(404, "Non trouvée")

@app.put("/aramilat/{id}")
def update_aramila(id: str, data: AramilaIn):
    rows = read_csv(ARAMILAT_CSV)
    for i, r in enumerate(rows):
        if r["id"] == id:
            rows[i] = {"id": id, **data.model_dump()}
            write_csv(ARAMILAT_CSV, A_FIELDS, rows)
            return rows[i]
    raise HTTPException(404, "Non trouvée")

@app.delete("/aramilat/{id}")
def delete_aramila(id: str):
    rows = read_csv(ARAMILAT_CSV)
    new  = [r for r in rows if r["id"] != id]
    if len(new) == len(rows): raise HTTPException(404, "Non trouvée")
    write_csv(ARAMILAT_CSV, A_FIELDS, new)
    enfants = read_csv(ENFANTS_CSV)
    write_csv(ENFANTS_CSV, E_FIELDS, [e for e in enfants if e["aramila_id"] != id])
    return {"ok": True}

# ─── ENFANTS CRUD ──────────────────────────────────────────

@app.get("/aramilat/{aramila_id}/enfants")
def list_enfants(aramila_id: str):
    return [e for e in read_csv(ENFANTS_CSV) if e["aramila_id"] == aramila_id]

@app.post("/aramilat/{aramila_id}/enfants", status_code=201)
def create_enfant(aramila_id: str, data: EnfantIn):
    enfants = read_csv(ENFANTS_CSV)
    e = {"id": str(uuid.uuid4()), "aramila_id": aramila_id, **data.model_dump()}
    enfants.append(e); write_csv(ENFANTS_CSV, E_FIELDS, enfants)
    return e

@app.put("/enfants/{id}")
def update_enfant(id: str, data: EnfantIn):
    enfants = read_csv(ENFANTS_CSV)
    for i, e in enumerate(enfants):
        if e["id"] == id:
            enfants[i] = {"id": id, "aramila_id": e["aramila_id"], **data.model_dump()}
            write_csv(ENFANTS_CSV, E_FIELDS, enfants)
            return enfants[i]
    raise HTTPException(404, "Non trouvé")

@app.delete("/enfants/{id}")
def delete_enfant(id: str):
    enfants = read_csv(ENFANTS_CSV)
    new = [e for e in enfants if e["id"] != id]
    if len(new) == len(enfants): raise HTTPException(404, "Non trouvé")
    write_csv(ENFANTS_CSV, E_FIELDS, new)
    return {"ok": True}

# ─── STATS ─────────────────────────────────────────────────

@app.get("/stats")
def stats():
    aramilat = read_csv(ARAMILAT_CSV)
    enfants  = read_csv(ENFANTS_CSV)
    ids_with = set(e["aramila_id"] for e in enfants)
    return {
        "total_aramilat": len(aramilat),
        "total_enfants":  len(enfants),
        "avec_enfants":   len(ids_with),
        "sans_enfants":   len(aramilat) - len(ids_with),
    }

# ─── EXPORT EXCEL ──────────────────────────────────────────

@app.get("/export/excel")
def export_excel(
    q: Optional[str]=None, nom: Optional[str]=None, prenom: Optional[str]=None,
    cin: Optional[str]=None, nom_mari: Optional[str]=None, prenom_mari: Optional[str]=None,
    adresse: Optional[str]=None, telephone: Optional[str]=None, notes: Optional[str]=None,
    date_naissance: Optional[str]=None, date_deces_mari: Optional[str]=None,
    age: Optional[str]=None, annees_veuvage: Optional[str]=None, nb_enfants: Optional[str]=None,
):
    aramilat    = _list_aramilat(locals())
    all_enfants = read_csv(ENFANTS_CSV)

    wb = openpyxl.Workbook()
    rose_fill  = PatternFill("solid", fgColor="7D1D3F")
    green_fill = PatternFill("solid", fgColor="1A5C4E")
    odd_rose   = PatternFill("solid", fgColor="FDF0F5")
    odd_green  = PatternFill("solid", fgColor="F0FDF8")
    white_fill = PatternFill("solid", fgColor="FFFFFF")
    hdr_font   = Font(bold=True, color="FFFFFF", name="Calibri", size=11)
    body_font  = Font(name="Calibri", size=10)
    thin       = Border(*[Side(style="thin", color="DDDDDD")]*0,
                        left=Side(style="thin",color="DDDDDD"),
                        right=Side(style="thin",color="DDDDDD"),
                        top=Side(style="thin",color="DDDDDD"),
                        bottom=Side(style="thin",color="DDDDDD"))
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    left   = Alignment(horizontal="left",   vertical="center", wrap_text=True)

    def write_sheet(ws, headers, fill, rows_data, odd_fill, center_cols):
        ws.row_dimensions[1].height = 32
        for c, h in enumerate(headers, 1):
            cell = ws.cell(1, c, h)
            cell.fill = fill; cell.font = hdr_font
            cell.alignment = center; cell.border = thin
        for ri, vals in enumerate(rows_data, 2):
            ws.row_dimensions[ri].height = 20
            alt = odd_fill if (ri%2==0) else white_fill
            for c, val in enumerate(vals, 1):
                cell = ws.cell(ri, c, val or "")
                cell.fill = alt; cell.font = body_font; cell.border = thin
                cell.alignment = center if c in center_cols else left

    # Sheet 1
    ws1 = wb.active; ws1.title = "Aramilat"
    rows1 = [[i, a.get("nom",""), a.get("prenom",""), a.get("date_naissance",""),
              a.get("cin",""), a.get("date_deces_mari",""), a.get("nom_mari",""),
              a.get("prenom_mari",""), a.get("adresse",""), a.get("telephone",""),
              a.get("nb_enfants",0), a.get("notes","")]
             for i, a in enumerate(aramilat, 1)]
    write_sheet(ws1,
        ["N°","Nom","Prénom","Date Naissance","CIN","Date Décès Mari",
         "Nom Mari","Prénom Mari","Adresse","Téléphone","Nb Enfants","Notes"],
        rose_fill, rows1, odd_rose, {1,4,5,6,11})
    for c, w in enumerate([5,18,18,16,14,16,18,18,28,14,10,32], 1):
        ws1.column_dimensions[get_column_letter(c)].width = w
    ws1.freeze_panes = "A2"

    # Sheet 2
    ws2 = wb.create_sheet("Enfants")
    rows2 = []
    for a in aramilat:
        for e in [x for x in all_enfants if x["aramila_id"] == a["id"]]:
            rows2.append([len(rows2)+1, a.get("nom",""), a.get("prenom",""), a.get("cin",""),
                          e.get("nom",""), e.get("prenom",""), e.get("sexe",""),
                          e.get("date_naissance",""), e.get("taille_vetements",""), e.get("taille_chaussures","")])
    write_sheet(ws2,
        ["N°","Nom Aramila","Prénom Aramila","CIN Aramila",
         "Nom Enfant","Prénom Enfant","Sexe","Date Naissance","Taille Vêtements","Pointure EU"],
        green_fill, rows2, odd_green, {1,7,8,9,10})
    for c, w in enumerate([5,18,18,14,18,18,8,16,16,16], 1):
        ws2.column_dimensions[get_column_letter(c)].width = w
    ws2.freeze_panes = "A2"

    buf = io.BytesIO()
    wb.save(buf); buf.seek(0)
    return StreamingResponse(buf,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": "attachment; filename=aramilat_export.xlsx"})
