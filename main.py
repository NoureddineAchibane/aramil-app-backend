from fastapi import FastAPI, HTTPException, Query, Depends
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import StreamingResponse
from pydantic import BaseModel
from typing import Optional, List, Dict, Any
import io, uuid, os, re
from datetime import date, datetime
import openpyxl

# SQLAlchemy Imports
from sqlalchemy.ext.asyncio import create_async_engine, AsyncSession, async_sessionmaker
from sqlalchemy.orm import DeclarativeBase, Mapped, mapped_column, relationship
from sqlalchemy import String, Text, ForeignKey, select, delete, update, func, UUID, Date  # Added Date

# ─── DATABASE CONFIGURATION ────────────────────────────────
DB_URL = "postgresql+asyncpg://postgres.aauzabezhuyvkawvgidg:noureddine123@aws-1-eu-west-1.pooler.supabase.com:6543/postgres"

engine = create_async_engine(
    DB_URL,
    connect_args={
        "statement_cache_size": 0,
        "prepared_statement_cache_size": 0
    }
)

async_session = async_sessionmaker(engine, expire_on_commit=False)


class Base(DeclarativeBase):
    pass


# ─── MODELS ────────────────────────────────────────────────
class Aramila(Base):
    __tablename__ = "aramilat"
    id: Mapped[uuid.UUID] = mapped_column(UUID(as_uuid=True), primary_key=True)
    nom: Mapped[str] = mapped_column(String)
    prenom: Mapped[str] = mapped_column(String)
    # Changed to Date type
    date_naissance: Mapped[Optional[date]] = mapped_column(Date, nullable=True)
    cin: Mapped[Optional[str]] = mapped_column(String, nullable=True)
    # Changed to Date type
    date_deces_mari: Mapped[Optional[date]] = mapped_column(Date, nullable=True)
    nom_mari: Mapped[Optional[str]] = mapped_column(String, nullable=True)
    prenom_mari: Mapped[Optional[str]] = mapped_column(String, nullable=True)
    adresse: Mapped[Optional[str]] = mapped_column(Text, nullable=True)
    telephone: Mapped[Optional[str]] = mapped_column(String, nullable=True)
    notes: Mapped[Optional[str]] = mapped_column(Text, nullable=True)

    enfants = relationship("Enfant", back_populates="parent", cascade="all, delete-orphan", lazy="selectin")


class Enfant(Base):
    __tablename__ = "enfants"
    id: Mapped[uuid.UUID] = mapped_column(UUID(as_uuid=True), primary_key=True)
    aramila_id: Mapped[uuid.UUID] = mapped_column(UUID(as_uuid=True), ForeignKey("aramilat.id"))
    nom: Mapped[str] = mapped_column(String)
    prenom: Mapped[str] = mapped_column(String)
    sexe: Mapped[Optional[str]] = mapped_column(String, nullable=True)
    # Changed to Date type
    date_naissance: Mapped[Optional[date]] = mapped_column(Date, nullable=True)
    taille_vetements: Mapped[Optional[str]] = mapped_column(String, nullable=True)
    taille_chaussures: Mapped[Optional[str]] = mapped_column(String, nullable=True)

    parent = relationship("Aramila", back_populates="enfants")


# ─── APP SETUP ─────────────────────────────────────────────
app = FastAPI(title="أَرامِلات — Gestion Registry", version="3.0")
app.add_middleware(CORSMiddleware, allow_origins=["*"], allow_methods=["*"], allow_headers=["*"])


async def get_db():
    async with async_session() as session:
        yield session


# ─── DATE PARSER ───────────────────────────────────────────
def parse_date(s: Any) -> Optional[date]:
    if isinstance(s, date):
        return s
    if not s or not isinstance(s, str):
        return None
    try:
        return datetime.strptime(s.strip(), "%Y-%m-%d").date()
    except:
        return None


# ─── PYDANTIC MODELS ───────────────────────────────────────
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

    # Helper to convert strings to date objects for the database
    def to_db_dict(self):
        d = self.model_dump()
        d["date_naissance"] = parse_date(d.get("date_naissance"))
        d["date_deces_mari"] = parse_date(d.get("date_deces_mari"))
        return d


class EnfantIn(BaseModel):
    nom: str
    prenom: str
    sexe: Optional[str] = None
    date_naissance: Optional[str] = None
    taille_vetements: Optional[str] = None
    taille_chaussures: Optional[str] = None

    # Helper to convert strings to date objects for the database
    def to_db_dict(self):
        d = self.model_dump()
        d["date_naissance"] = parse_date(d.get("date_naissance"))
        return d


# ─── FILTER ENGINE ─────────────────────────────────────────

def calc_age(dob: Any) -> Optional[int]:
    d = parse_date(dob)
    if not d: return None
    t = date.today()
    return t.year - d.year - ((t.month, t.day) < (d.month, d.day))


def apply_op(op: str, fv: str, operand: str) -> bool:
    op = op.upper()
    fv = (fv or "").strip()
    if op == "NULL": return fv == ""
    if op == "NOT NULL": return fv != ""
    if op in ("LIKE", "ILIKE"): return operand.lower() in fv.lower()
    if op == "=": return fv.lower() == operand.lower()
    try:
        n_fv, n_op = float(fv), float(operand)
        if op == ">=": return n_fv >= n_op
        if op == "<=": return n_fv <= n_op
    except:
        pass
    return operand.lower() in fv.lower()


def row_matches(r: dict, cnt: int, params: dict) -> bool:
    if params.get("q"):
        if params["q"].lower() not in str(r.values()).lower(): return False
    if params.get("age"):
        age = calc_age(r.get("date_naissance"))
        val = params["age"].replace(">=", "").strip()
        if not apply_op(">=", str(age or 0), val): return False
    if params.get("nb_enfants"):
        val = params["nb_enfants"].replace(">=", "").strip()
        if not apply_op(">=", str(cnt), val): return False
    return True


# ─── API ENDPOINTS ─────────────────────────────────────────

@app.get("/aramilat")
async def list_aramilat(db: AsyncSession = Depends(get_db), q: Optional[str] = None, age: Optional[str] = None,
                        nb_enfants: Optional[str] = None):
    stmt = select(Aramila, func.count(Enfant.id)).outerjoin(Enfant).group_by(Aramila.id)
    result = await db.execute(stmt)

    final = []
    for row, count in result.all():
        d = {c.name: getattr(row, c.name) for c in row.__table__.columns}
        d["id"] = str(d["id"])
        # Format dates back to string for JSON output
        d["date_naissance"] = d["date_naissance"].isoformat() if d.get("date_naissance") else None
        d["date_deces_mari"] = d["date_deces_mari"].isoformat() if d.get("date_deces_mari") else None

        if row_matches(d, count, {"q": q, "age": age, "nb_enfants": nb_enfants}):
            d["nb_enfants"] = count
            final.append(d)
    return final


@app.post("/aramilat", status_code=201)
async def create_aramila(data: AramilaIn, db: AsyncSession = Depends(get_db)):
    new_id = uuid.uuid4()
    # Use to_db_dict() here instead of model_dump()
    obj = Aramila(id=new_id, **data.to_db_dict())
    db.add(obj)
    await db.commit()
    return {"id": str(new_id), **data.model_dump()}


@app.put("/aramilat/{id}")
async def update_aramila(id: str, data: AramilaIn, db: AsyncSession = Depends(get_db)):
    uid = uuid.UUID(id)
    # Use to_db_dict() here instead of model_dump()
    await db.execute(update(Aramila).where(Aramila.id == uid).values(**data.to_db_dict()))
    await db.commit()
    return {"id": id, **data.model_dump()}


@app.delete("/aramilat/{id}")
async def delete_aramila(id: str, db: AsyncSession = Depends(get_db)):
    uid = uuid.UUID(id)
    await db.execute(delete(Aramila).where(Aramila.id == uid))
    await db.commit()
    return {"ok": True}


@app.get("/aramilat/{aramila_id}/enfants")
async def list_enfants(aramila_id: str, db: AsyncSession = Depends(get_db)):
    uid = uuid.UUID(aramila_id)
    result = await db.execute(select(Enfant).where(Enfant.aramila_id == uid))
    enfants = []
    for e in result.scalars().all():
        d = {c.name: getattr(e, c.name) for c in e.__table__.columns}
        d["id"] = str(d["id"])
        d["aramila_id"] = str(d["aramila_id"])
        d["date_naissance"] = d["date_naissance"].isoformat() if d.get("date_naissance") else None
        enfants.append(d)
    return enfants


@app.post("/aramilat/{aramila_id}/enfants", status_code=201)
async def create_enfant(aramila_id: str, data: EnfantIn, db: AsyncSession = Depends(get_db)):
    new_id = uuid.uuid4()
    parent_uid = uuid.UUID(aramila_id)
    # Use to_db_dict() here
    obj = Enfant(id=new_id, aramila_id=parent_uid, **data.to_db_dict())
    db.add(obj)
    await db.commit()
    return {"id": str(new_id), "aramila_id": aramila_id, **data.model_dump()}


@app.put("/enfants/{id}")
async def update_enfant(id: str, data: EnfantIn, db: AsyncSession = Depends(get_db)):
    uid = uuid.UUID(id)
    # Use to_db_dict() here
    await db.execute(update(Enfant).where(Enfant.id == uid).values(**data.to_db_dict()))
    await db.commit()
    return {"id": id, **data.model_dump()}


@app.delete("/enfants/{id}")
async def delete_enfant(id: str, db: AsyncSession = Depends(get_db)):
    uid = uuid.UUID(id)
    await db.execute(delete(Enfant).where(Enfant.id == uid))
    await db.commit()
    return {"ok": True}


@app.get("/stats")
async def get_stats(db: AsyncSession = Depends(get_db)):
    total_a = await db.execute(select(func.count(Aramila.id)))
    total_e = await db.execute(select(func.count(Enfant.id)))
    return {
        "total_aramilat": total_a.scalar() or 0,
        "total_enfants": total_e.scalar() or 0
    }


@app.get("/export/excel")
async def export_excel(db: AsyncSession = Depends(get_db)):
    stmt = select(Aramila, func.count(Enfant.id)).outerjoin(Enfant).group_by(Aramila.id)
    res = await db.execute(stmt)

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Registry"
    ws.append(["ID", "Nom", "Prénom", "CIN", "Enfants"])

    for row, count in res.all():
        ws.append([str(row.id), row.nom, row.prenom, row.cin, count])

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return StreamingResponse(buf, media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                             headers={"Content-Disposition": "attachment; filename=export.xlsx"})