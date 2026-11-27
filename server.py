import os
import sqlite3
import io
import json
import re
import unicodedata
from pathlib import Path
from datetime import datetime, date
from typing import List, Optional
from fastapi import FastAPI, HTTPException, status
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import HTMLResponse, StreamingResponse, FileResponse
from pydantic import BaseModel
import openpyxl
from openpyxl.styles import Font, PatternFill

try:
    import psycopg2
    from psycopg2.extras import RealDictCursor, execute_values
    HAS_PSYCOPG2 = True
    DB_INTEGRITY_ERRORS = (sqlite3.IntegrityError, psycopg2.IntegrityError)
except ImportError:
    psycopg2 = None
    RealDictCursor = None
    execute_values = None
    HAS_PSYCOPG2 = False
    DB_INTEGRITY_ERRORS = (sqlite3.IntegrityError,)

BASE_DIR = Path(__file__).resolve().parent

app = FastAPI(title="SIGECAP | GDH-C&D-001")

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

DB_PATH = str(BASE_DIR / "gdh_real.db")
DATABASE_URL = os.environ.get("DATABASE_URL", "").strip()
USE_POSTGRES = DATABASE_URL.startswith(("postgres://", "postgresql://"))


def _normalizar_pg_url(url: str) -> str:
    url = (url or "").strip().strip('"').strip("'")
    if url.startswith("postgres://"):
        url = "postgresql://" + url[len("postgres://"):]
    # Quitar channel_binding=require que falla en algunas versiones de libpq en Windows
    url = re.sub(r"([?&])channel_binding=[^&]*&?", r"\1", url).rstrip("?&")
    if "sslmode=" not in url:
        sep = "&" if "?" in url else "?"
        url = f"{url}{sep}sslmode=require"
    return url


class _DBCursorWrapper:
    def __init__(self, cur, is_pg: bool):
        self._cur = cur
        self._is_pg = is_pg

    def execute(self, sql: str, params=()):
        if self._is_pg:
            sql = sql.replace("?", "%s")
        self._cur.execute(sql, params)
        return self

    def fetchone(self):
        return self._cur.fetchone()

    def fetchall(self):
        return self._cur.fetchall()

    @property
    def rowcount(self):
        return self._cur.rowcount

    @property
    def lastrowid(self):
        return getattr(self._cur, "lastrowid", None)

    def close(self):
        self._cur.close()


class _DBConnectionWrapper:
    def __init__(self, conn, is_pg: bool):
        self._conn = conn
        self.is_pg = is_pg

    def cursor(self):
        if self.is_pg:
            return _DBCursorWrapper(self._conn.cursor(cursor_factory=RealDictCursor), True)
        return _DBCursorWrapper(self._conn.cursor(), False)

    def execute(self, sql: str, params=()):
        cur = self.cursor()
        cur.execute(sql, params)
        return cur

    def commit(self):
        self._conn.commit()

    def rollback(self):
        self._conn.rollback()

    def close(self):
        self._conn.close()


def get_db():
    if USE_POSTGRES:
        if not HAS_PSYCOPG2:
            raise RuntimeError("Falta instalar 'psycopg2-binary' para conectar a PostgreSQL.")
        raw = psycopg2.connect(_normalizar_pg_url(DATABASE_URL))
        return _DBConnectionWrapper(raw, True)
    raw = sqlite3.connect(DB_PATH)
    raw.row_factory = sqlite3.Row
    return _DBConnectionWrapper(raw, False)


# --- Utilidades de Normalización (Empresa, Mes, Semana, Texto) ---
MESES_NOMBRES = {
    1: "Enero", 2: "Febrero", 3: "Marzo", 4: "Abril",
    5: "Mayo", 6: "Junio", 7: "Julio", "8": "Agosto", 8: "Agosto",
    9: "Setiembre", 10: "Octubre", 11: "Noviembre", 12: "Diciembre",
}

MESES_MAP = {
    "1": "Enero", "01": "Enero", "ene": "Enero", "enero": "Enero",
    "2": "Febrero", "02": "Febrero", "feb": "Febrero", "febrero": "Febrero",
    "3": "Marzo", "03": "Marzo", "mar": "Marzo", "marzo": "Marzo",
    "4": "Abril", "04": "Abril", "abr": "Abril", "abril": "Abril",
    "5": "Mayo", "05": "Mayo", "may": "Mayo", "mayo": "Mayo",
    "6": "Junio", "06": "Junio", "jun": "Junio", "junio": "Junio",
    "7": "Julio", "07": "Julio", "jul": "Julio", "julio": "Julio",
    "8": "Agosto", "08": "Agosto", "ago": "Agosto", "agosto": "Agosto",
    "9": "Setiembre", "09": "Setiembre", "set": "Setiembre", "sep": "Setiembre",
    "setiembre": "Setiembre", "septiembre": "Setiembre",
    "10": "Octubre", "oct": "Octubre", "octubre": "Octubre",
    "11": "Noviembre", "nov": "Noviembre", "noviembre": "Noviembre",
    "12": "Diciembre", "dic": "Diciembre", "diciembre": "Diciembre",
}


def normalizar_texto(texto: str) -> str:
    if not texto:
        return ""
    nfkd = unicodedata.normalize("NFD", str(texto).lower().strip())
    return "".join(ch for ch in nfkd if unicodedata.category(ch) != "Mn")


def normalizar_empresa(valor: Optional[str], fallback: str = "SUREXPORT") -> str:
    limpio = normalizar_texto(valor or "")
    if not limpio:
        limpio = normalizar_texto(fallback)
    if "surexport" in limpio or limpio == "srx" or limpio.startswith("srx"):
        return "SUREXPORT"
    if "pob" in limpio:
        return "POB"
    return (valor or fallback).strip().upper()


def normalizar_semana(valor) -> int:
    if valor is None:
        return 1
    if isinstance(valor, (int, float)):
        num = int(valor)
    else:
        match = re.search(r"\d+", str(valor))
        num = int(match.group()) if match else 1
    return min(52, max(1, num))


def obtener_semana_actual() -> int:
    return min(52, max(1, datetime.now().isocalendar()[1]))


def calcular_estado_programacion(estado_actual: Optional[str], semana: int) -> str:
    est = (estado_actual or "PENDIENTE").strip().upper()
    if est == "EJECUTADO":
        return "EJECUTADO"
    sem = normalizar_semana(semana)
    if sem < obtener_semana_actual():
        return "NO EJECUTADO"
    return "PENDIENTE"


def mes_desde_semana(semana: int, anio: Optional[int] = None) -> str:
    sem = normalizar_semana(semana)
    yr = anio if anio is not None else datetime.now().year
    d = date.fromisocalendar(yr, sem, 4)
    return MESES_NOMBRES[d.month]


def sincronizar_estados_programaciones(conn):
    sem_actual = obtener_semana_actual()
    yr = datetime.now().year
    conn.execute(
        "UPDATE programaciones SET estado = 'NO EJECUTADO' WHERE UPPER(estado) != 'EJECUTADO' AND semana < ?",
        (sem_actual,)
    )
    conn.execute(
        "UPDATE programaciones SET estado = 'PENDIENTE' WHERE UPPER(estado) != 'EJECUTADO' AND semana >= ?",
        (sem_actual,)
    )
    casos = " ".join(f"WHEN {s} THEN '{mes_desde_semana(s, yr)}'" for s in range(1, 53))
    conn.execute(f"UPDATE programaciones SET mes = CASE semana {casos} ELSE mes END WHERE semana BETWEEN 1 AND 52")


def normalizar_mes(valor: Optional[str], semana: Optional[int] = None) -> str:
    if semana is not None:
        return mes_desde_semana(semana)
    clave = normalizar_texto(valor or "")
    if clave in MESES_MAP:
        return MESES_MAP[clave]
    return mes_desde_semana(1)


def es_tema_duplicado(tema_nuevo: str, tema_existente: str) -> bool:
    a = normalizar_texto(tema_nuevo)
    b = normalizar_texto(tema_existente)
    if not a or not b:
        return False
    if a == b:
        return True
    if len(a) > 6 and len(b) > 6 and (a in b or b in a):
        return True
    return False


def init_db():
    conn = get_db()
    cur = conn.cursor()
    pk_auto = "SERIAL PRIMARY KEY" if conn.is_pg else "INTEGER PRIMARY KEY AUTOINCREMENT"
    cur.execute(f"""
        CREATE TABLE IF NOT EXISTS usuarios (
            id {pk_auto},
            username TEXT UNIQUE NOT NULL,
            password TEXT NOT NULL,
            nombre_completo TEXT NOT NULL,
            rol TEXT NOT NULL DEFAULT 'FACILITADOR',
            activo INTEGER DEFAULT 1
        )
    """)
    row_cnt = cur.execute("SELECT COUNT(*) AS cnt FROM usuarios").fetchone()
    if row_cnt["cnt"] == 0:
        cur.execute(
            "INSERT INTO usuarios (username, password, nombre_completo, rol) VALUES (?, ?, ?, ?)",
            ("admin", "Admin2026*", "Administrador GDH", "ADMIN")
        )
    cur.execute("""
        CREATE TABLE IF NOT EXISTS maestro_personal (
            dni TEXT PRIMARY KEY,
            nombres TEXT NOT NULL,
            cargo TEXT NOT NULL
        )
    """)
    cur.execute(f"""
        CREATE TABLE IF NOT EXISTS maestro_temas (
            id {pk_auto},
            tema TEXT NOT NULL,
            temario TEXT NOT NULL DEFAULT '',
            categoria TEXT NOT NULL DEFAULT '',
            area_responsable TEXT NOT NULL DEFAULT ''
        )
    """)
    if conn.is_pg:
        cur.execute("ALTER TABLE maestro_temas ADD COLUMN IF NOT EXISTS categoria TEXT NOT NULL DEFAULT ''")
        cur.execute("ALTER TABLE maestro_temas ADD COLUMN IF NOT EXISTS area_responsable TEXT NOT NULL DEFAULT ''")
    else:
        cols_temas = {row["name"] for row in cur.execute("PRAGMA table_info(maestro_temas)").fetchall()}
        if "categoria" not in cols_temas:
            cur.execute("ALTER TABLE maestro_temas ADD COLUMN categoria TEXT NOT NULL DEFAULT ''")
        if "area_responsable" not in cols_temas:
            cur.execute("ALTER TABLE maestro_temas ADD COLUMN area_responsable TEXT NOT NULL DEFAULT ''")
    cur.execute(f"""
        CREATE TABLE IF NOT EXISTS maestro_das (
            id {pk_auto},
            departamento TEXT NOT NULL,
            area TEXT NOT NULL,
            seccion TEXT NOT NULL
        )
    """)
    cur.execute(f"""
        CREATE TABLE IF NOT EXISTS programaciones (
            id {pk_auto},
            empresa TEXT NOT NULL,
            mes TEXT NOT NULL DEFAULT '',
            semana INTEGER NOT NULL,
            sede TEXT DEFAULT '',
            area TEXT DEFAULT '',
            tema TEXT NOT NULL,
            temario TEXT DEFAULT '',
            hora TEXT DEFAULT '08:00',
            motivo TEXT DEFAULT '',
            estado TEXT NOT NULL DEFAULT 'PENDIENTE',
            es_emergente INTEGER NOT NULL DEFAULT 0,
            creado_por TEXT DEFAULT 'sistema'
        )
    """)
    cur.execute(f"""
        CREATE TABLE IF NOT EXISTS registros (
            id {pk_auto},
            empresa TEXT NOT NULL,
            codigo_acta TEXT UNIQUE NOT NULL,
            tema TEXT NOT NULL,
            temario TEXT NOT NULL,
            actividad TEXT NOT NULL,
            accion_correctiva TEXT NOT NULL,
            modalidad TEXT NOT NULL,
            tipo TEXT NOT NULL,
            categorias TEXT NOT NULL,
            otros_cat TEXT,
            fecha TEXT NOT NULL,
            hora_inicio TEXT NOT NULL,
            hora_termino TEXT NOT NULL,
            total_horas TEXT NOT NULL,
            sede TEXT NOT NULL,
            departamento TEXT NOT NULL,
            area TEXT NOT NULL,
            seccion TEXT NOT NULL,
            zona TEXT NOT NULL,
            grupo_objetivo TEXT NOT NULL,
            cultivo TEXT NOT NULL,
            unidad TEXT NOT NULL,
            expositor_nombre TEXT NOT NULL,
            expositor_institucion TEXT NOT NULL,
            expositor_dni TEXT NOT NULL,
            expositor_cargo TEXT NOT NULL,
            expositor_firma TEXT NOT NULL,
            evidencia_foto TEXT NOT NULL,
            evidencia_timestamp TEXT NOT NULL,
            asistentes_json TEXT NOT NULL,
            total_capacitados INTEGER NOT NULL,
            creado_por TEXT NOT NULL,
            creado_en TEXT NOT NULL
        )
    """)
    sincronizar_estados_programaciones(conn)
    conn.commit()
    conn.close()


init_db()


# --- Modelos Pydantic ---
class LoginReq(BaseModel):
    username: str
    password: str


class UserCreateReq(BaseModel):
    admin_user: str
    username: str
    password: str
    nombre_completo: str
    rol: str


class PersonalItem(BaseModel):
    dni: str
    nombres: str
    cargo: str


class TemaItem(BaseModel):
    tema: str
    temario: Optional[str] = ""
    categoria: Optional[str] = ""
    area_responsable: Optional[str] = ""


class DasItem(BaseModel):
    departamento: str
    area: str
    seccion: str


class ProgramacionCreateReq(BaseModel):
    empresa: str
    mes: Optional[str] = ""
    semana: int
    sede: Optional[str] = ""
    area: Optional[str] = ""
    tema: str
    temario: Optional[str] = ""
    hora: Optional[str] = "08:00"
    motivo: Optional[str] = ""
    estado: Optional[str] = "PENDIENTE"
    es_emergente: Optional[bool] = True
    creado_por: Optional[str] = "sistema"


class ProgramacionBulkItem(BaseModel):
    empresa: str
    mes: Optional[str] = ""
    semana: int
    sede: Optional[str] = ""
    area: Optional[str] = ""
    tema: str
    temario: Optional[str] = ""
    hora: Optional[str] = "08:00"
    estado: Optional[str] = "PENDIENTE"
    es_emergente: Optional[bool] = False


class RegistroCreateReq(BaseModel):
    empresa: str
    programacion_id: Optional[int] = None
    codigo_acta: str
    tema: str
    temario: str
    actividad: str
    accion_correctiva: str
    modalidad: str
    tipo: str
    categorias: List[str]
    otros_cat: Optional[str] = ""
    fecha: str
    hora_inicio: str
    hora_termino: str
    total_horas: str
    sede: str
    departamento: str
    area: str
    seccion: str
    zona: str
    grupo_objetivo: str
    cultivo: str
    unidad: str
    expositor_nombre: str
    expositor_institucion: str
    expositor_dni: str
    expositor_cargo: str
    expositor_firma: str
    evidencia_foto: str
    evidencia_timestamp: str
    asistentes: list
    creado_por: str


class RegistroUpdateReq(BaseModel):
    admin_user: str
    empresa: Optional[str] = None
    codigo_acta: str
    tema: str
    temario: str
    actividad: str
    accion_correctiva: str
    modalidad: str
    tipo: str
    categorias: List[str]
    otros_cat: Optional[str] = ""
    fecha: str
    hora_inicio: str
    hora_termino: str
    total_horas: str
    sede: str
    departamento: str
    area: str
    seccion: str
    zona: str
    grupo_objetivo: str
    cultivo: str
    unidad: str
    expositor_nombre: str
    expositor_institucion: str
    expositor_dni: str
    expositor_cargo: str
    expositor_firma: Optional[str] = None
    evidencia_foto: Optional[str] = None
    evidencia_timestamp: Optional[str] = None
    asistentes: list


# --- Rutas Estáticas y Autenticación ---
@app.get("/health")
def health_check():
    return {"status": "ok", "db": "postgresql" if USE_POSTGRES else "sqlite"}


@app.get("/", response_class=HTMLResponse)
def serve_home():
    with open(BASE_DIR / "index.html", "r", encoding="utf-8") as f:
        return f.read()


@app.get("/surexport.png")
def serve_logo_surexport():
    return FileResponse(BASE_DIR / "surexport.png", media_type="image/png")


@app.get("/pob.png")
def serve_logo_pob():
    return FileResponse(BASE_DIR / "pob.png", media_type="image/png")


@app.get("/empresario_login.png")
def serve_empresario_login():
    return FileResponse(BASE_DIR / "empresario_login.png", media_type="image/png")


@app.get("/empresario.png")
def serve_empresario_original():
    return FileResponse(BASE_DIR / "empresario.png", media_type="image/png")


@app.get("/manifest.json")
def serve_manifest():
    return FileResponse(
        BASE_DIR / "manifest.json",
        media_type="application/manifest+json",
        headers={"Cache-Control": "no-cache"}
    )


@app.get("/sw.js")
def serve_service_worker():
    return FileResponse(
        BASE_DIR / "sw.js",
        media_type="application/javascript",
        headers={"Cache-Control": "no-cache", "Service-Worker-Allowed": "/"}
    )


@app.post("/api/login")
def login(req: LoginReq):
    conn = get_db()
    user = conn.execute(
        "SELECT id, username, nombre_completo, rol FROM usuarios WHERE username=? AND password=? AND activo=1",
        (req.username.strip(), req.password.strip())
    ).fetchone()
    conn.close()
    if not user:
        raise HTTPException(status_code=401, detail="Credenciales incorrectas o usuario inactivo")
    return dict(user)


@app.get("/api/usuarios")
def list_users():
    conn = get_db()
    rows = conn.execute("SELECT id, username, nombre_completo, rol, activo FROM usuarios").fetchall()
    conn.close()
    return [dict(r) for r in rows]


@app.post("/api/usuarios")
def create_user(req: UserCreateReq):
    conn = get_db()
    admin = conn.execute("SELECT rol FROM usuarios WHERE username=?", (req.admin_user,)).fetchone()
    if not admin or admin["rol"] != "ADMIN":
        conn.close()
        raise HTTPException(status_code=403, detail="Solo el administrador puede crear usuarios")
    try:
        conn.execute(
            "INSERT INTO usuarios (username, password, nombre_completo, rol) VALUES (?, ?, ?, ?)",
            (req.username.strip(), req.password.strip(), req.nombre_completo.strip(), req.rol)
        )
        conn.commit()
    except DB_INTEGRITY_ERRORS:
        conn.rollback()
        conn.close()
        raise HTTPException(status_code=400, detail="El nombre de usuario ya existe")
    conn.close()
    return {"ok": True}


@app.delete("/api/usuarios/{user_id}")
def delete_user(user_id: int):
    conn = get_db()
    conn.execute("DELETE FROM usuarios WHERE id=? AND username!='admin'", (user_id,))
    conn.commit()
    conn.close()
    return {"ok": True}


# --- Rutas de Maestros ---
@app.get("/api/maestros")
def get_maestros():
    conn = get_db()
    personal = [dict(r) for r in conn.execute("SELECT * FROM maestro_personal").fetchall()]
    temas = [dict(r) for r in conn.execute("SELECT * FROM maestro_temas").fetchall()]
    das = [dict(r) for r in conn.execute("SELECT * FROM maestro_das").fetchall()]
    conn.close()
    return {"personal": personal, "temas": temas, "das": das}


@app.post("/api/maestros/personal")
def add_personal(items: List[PersonalItem]):
    unicos = {}
    for it in items:
        dni = (it.dni or "").strip()
        if not dni:
            continue
        unicos[dni] = (dni, (it.nombres or "").strip(), (it.cargo or "").strip())

    lote = list(unicos.values())
    if not lote:
        return {"ok": True, "procesados": 0}

    conn = get_db()
    if conn.is_pg and execute_values is not None:
        raw_cur = conn._conn.cursor()
        execute_values(
            raw_cur,
            """INSERT INTO maestro_personal (dni, nombres, cargo) VALUES %s
               ON CONFLICT (dni) DO UPDATE SET nombres = EXCLUDED.nombres, cargo = EXCLUDED.cargo""",
            lote,
            page_size=300,
        )
        raw_cur.close()
    else:
        sql = (
            "INSERT INTO maestro_personal (dni, nombres, cargo) VALUES (?, ?, ?) "
            "ON CONFLICT (dni) DO UPDATE SET nombres = EXCLUDED.nombres, cargo = EXCLUDED.cargo"
            if conn.is_pg
            else "INSERT OR REPLACE INTO maestro_personal (dni, nombres, cargo) VALUES (?, ?, ?)"
        )
        for row in lote:
            conn.execute(sql, row)
    conn.commit()
    conn.close()
    return {"ok": True, "procesados": len(lote)}


@app.post("/api/maestros/temas")
def add_temas(items: List[TemaItem]):
    conn = get_db()
    cur = conn.cursor()
    insertados = 0
    actualizados = 0
    for it in items:
        tema = (it.tema or "").strip()
        temario = (it.temario or "").strip()
        categoria = (it.categoria or "").strip()
        area_resp = (it.area_responsable or "").strip()
        if not tema:
            continue
        existente = cur.execute(
            "SELECT id, temario, categoria, area_responsable FROM maestro_temas WHERE LOWER(TRIM(tema))=LOWER(?)",
            (tema,)
        ).fetchone()
        if existente:
            nuevo_temario = temario if temario else (existente["temario"] or "")
            nueva_cat = categoria if categoria else (existente["categoria"] or "")
            nueva_area = area_resp if area_resp else (existente["area_responsable"] or "")
            if (
                nuevo_temario != (existente["temario"] or "")
                or nueva_cat != (existente["categoria"] or "")
                or nueva_area != (existente["area_responsable"] or "")
            ):
                cur.execute(
                    "UPDATE maestro_temas SET temario=?, categoria=?, area_responsable=? WHERE id=?",
                    (nuevo_temario, nueva_cat, nueva_area, existente["id"])
                )
                actualizados += 1
            continue
        cur.execute(
            "INSERT INTO maestro_temas (tema, temario, categoria, area_responsable) VALUES (?, ?, ?, ?)",
            (tema, temario, categoria, area_resp)
        )
        insertados += 1
    conn.commit()
    conn.close()
    return {"ok": True, "insertados": insertados, "actualizados": actualizados}


@app.post("/api/maestros/das")
def add_das(items: List[DasItem]):
    conn = get_db()
    cur = conn.cursor()
    insertados = 0
    for it in items:
        dep = it.departamento.strip()
        area = it.area.strip()
        sec = it.seccion.strip()
        if not dep:
            continue
        existe = cur.execute(
            "SELECT id FROM maestro_das WHERE LOWER(departamento)=LOWER(?) AND LOWER(area)=LOWER(?) AND LOWER(seccion)=LOWER(?)",
            (dep, area, sec)
        ).fetchone()
        if existe:
            continue
        cur.execute(
            "INSERT INTO maestro_das (departamento, area, seccion) VALUES (?, ?, ?)",
            (dep, area, sec)
        )
        insertados += 1
    conn.commit()
    conn.close()
    return {"ok": True, "insertados": insertados}


# --- Rutas de Programación (Plan Anual + Capacitaciones Emergentes) ---
@app.get("/api/programacion")
def listar_programacion(
    empresa: Optional[str] = None,
    mes: Optional[str] = None,
    semana: Optional[int] = None,
    sede: Optional[str] = None
):
    conn = get_db()
    sincronizar_estados_programaciones(conn)
    conn.commit()

    query = "SELECT * FROM programaciones WHERE 1=1"
    params = []

    if empresa:
        query += " AND empresa = ?"
        params.append(normalizar_empresa(empresa))
    if semana is not None:
        query += " AND semana = ?"
        params.append(normalizar_semana(semana))
    if sede and sede.strip():
        query += " AND sede LIKE ?"
        params.append(f"%{sede.strip()}%")

    query += " ORDER BY semana ASC, id DESC"
    rows = conn.execute(query, params).fetchall()
    conn.close()

    items = []
    mes_filtro = normalizar_mes(mes, None) if (mes and mes.strip().upper() != "TODOS") else None

    for r in rows:
        sem_val = normalizar_semana(r["semana"])
        mes_val = normalizar_mes(r["mes"], sem_val)
        if mes_filtro and mes_val != mes_filtro:
            continue
        estado_val = calcular_estado_programacion(r["estado"], sem_val)
        items.append({
            "id": r["id"],
            "empresa": normalizar_empresa(r["empresa"]),
            "mes": mes_val,
            "semana": sem_val,
            "sede": r["sede"] or "",
            "area": r["area"] or "",
            "tema": r["tema"],
            "temario": r["temario"] or "",
            "hora": r["hora"] or "08:00",
            "motivo": r["motivo"] or "",
            "estado": estado_val,
            "es_emergente": bool(r["es_emergente"]),
            "creado_por": r["creado_por"] or "sistema",
        })
    return items


@app.post("/api/programacion", status_code=status.HTTP_201_CREATED)
def crear_programacion_emergente(datos: ProgramacionCreateReq):
    empresa_norm = normalizar_empresa(datos.empresa)
    semana_norm = normalizar_semana(datos.semana)
    mes_norm = normalizar_mes(datos.mes, semana_norm)
    estado_norm = calcular_estado_programacion(datos.estado, semana_norm)

    conn = get_db()
    candidatos = conn.execute(
        "SELECT id, tema, estado FROM programaciones WHERE empresa = ? AND semana = ?",
        (empresa_norm, semana_norm)
    ).fetchall()

    for c in candidatos:
        if es_tema_duplicado(datos.tema, c["tema"]):
            conn.close()
            raise HTTPException(
                status_code=status.HTTP_409_CONFLICT,
                detail=f"Ya existe '{c['tema']}' en {empresa_norm} para la Semana {semana_norm} (Estado: {c['estado']})."
            )

    cur = conn.cursor()
    params_insert = (
        empresa_norm,
        mes_norm,
        semana_norm,
        (datos.sede or "").strip(),
        (datos.area or "").strip(),
        datos.tema.strip(),
        (datos.temario or "").strip(),
        (datos.hora or "08:00").strip(),
        (datos.motivo or "").strip(),
        estado_norm,
        1 if datos.es_emergente else 0,
        (datos.creado_por or "sistema").strip(),
    )
    if conn.is_pg:
        cur.execute("""
            INSERT INTO programaciones (
                empresa, mes, semana, sede, area, tema, temario, hora, motivo, estado, es_emergente, creado_por
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?) RETURNING id
        """, params_insert)
        nuevo_id = cur.fetchone()["id"]
    else:
        cur.execute("""
            INSERT INTO programaciones (
                empresa, mes, semana, sede, area, tema, temario, hora, motivo, estado, es_emergente, creado_por
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        """, params_insert)
        nuevo_id = cur.lastrowid
    conn.commit()
    conn.close()

    return {
        "id": nuevo_id,
        "empresa": empresa_norm,
        "mes": mes_norm,
        "semana": semana_norm,
        "sede": (datos.sede or "").strip(),
        "area": (datos.area or "").strip(),
        "tema": datos.tema.strip(),
        "temario": (datos.temario or "").strip(),
        "hora": (datos.hora or "08:00").strip(),
        "motivo": (datos.motivo or "").strip(),
        "estado": estado_norm,
        "es_emergente": bool(datos.es_emergente),
        "creado_por": (datos.creado_por or "sistema").strip(),
    }


@app.post("/api/programacion/bulk", status_code=status.HTTP_201_CREATED)
def importar_programacion_masiva(items: List[ProgramacionBulkItem], admin_user: str = ""):
    conn = get_db()
    try:
        verificar_admin(conn, admin_user)
    except HTTPException:
        conn.close()
        raise
    cur = conn.cursor()
    insertados = 0

    for row in items:
        emp = normalizar_empresa(row.empresa)
        sem = normalizar_semana(row.semana)
        mes_str = normalizar_mes(row.mes, sem)
        sede_str = (row.sede or "").strip()
        area_str = (row.area or "").strip()
        tema_str = (row.tema or "").strip()
        temario_str = (row.temario or "").strip()
        if not emp or not tema_str:
            continue

        existe = cur.execute(
            "SELECT id FROM programaciones WHERE empresa=? AND semana=? AND tema=? AND area=? AND sede=?",
            (emp, sem, tema_str, area_str, sede_str)
        ).fetchone()
        if existe:
            continue

        estado_limpio = calcular_estado_programacion(row.estado, sem)

        cur.execute("""
            INSERT INTO programaciones (
                empresa, mes, semana, sede, area, tema, temario, hora, estado, es_emergente, creado_por
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        """, (
            emp,
            mes_str,
            sem,
            sede_str,
            area_str,
            tema_str,
            temario_str,
            (row.hora or "08:00").strip(),
            estado_limpio,
            1 if row.es_emergente else 0,
            "plan_anual_excel"
        ))
        insertados += 1

    conn.commit()
    conn.close()
    return {"insertados": insertados}


@app.patch("/api/programacion/{prog_id}/ejecutar")
def marcar_programacion_ejecutada(prog_id: int):
    conn = get_db()
    cur = conn.cursor()
    cur.execute("UPDATE programaciones SET estado='EJECUTADO' WHERE id=?", (prog_id,))
    if cur.rowcount == 0:
        conn.close()
        raise HTTPException(status_code=404, detail="Programación no encontrada")
    conn.commit()
    conn.close()
    return {"id": prog_id, "estado": "EJECUTADO"}


@app.delete("/api/programacion/{prog_id}")
@app.post("/api/programacion/{prog_id}/eliminar")
def eliminar_programacion(prog_id: int, admin_user: str = ""):
    conn = get_db()
    try:
        verificar_admin(conn, admin_user)
        cur = conn.cursor()
        cur.execute("DELETE FROM programaciones WHERE id=?", (prog_id,))
        if cur.rowcount == 0:
            raise HTTPException(status_code=404, detail="Programación no encontrada")
        conn.commit()
    except HTTPException:
        conn.close()
        raise
    conn.close()
    return {"ok": True, "id": prog_id}


# --- Rutas de Registros Reales ---
@app.get("/api/registros")
def get_registros():
    conn = get_db()
    rows = conn.execute("SELECT * FROM registros ORDER BY id DESC").fetchall()
    conn.close()
    result = []
    for r in rows:
        d = dict(r)
        d["categorias"] = json.loads(d["categorias"])
        d["asistentes"] = json.loads(d["asistentes_json"])
        result.append(d)
    return result


@app.post("/api/registros")
def create_registro(req: RegistroCreateReq):
    conn = get_db()
    try:
        conn.execute("""
            INSERT INTO registros (
                empresa, codigo_acta, tema, temario, actividad, accion_correctiva,
                modalidad, tipo, categorias, otros_cat, fecha, hora_inicio,
                hora_termino, total_horas, sede, departamento, area, seccion,
                zona, grupo_objetivo, cultivo, unidad, expositor_nombre,
                expositor_institucion, expositor_dni, expositor_cargo,
                expositor_firma, evidencia_foto, evidencia_timestamp,
                asistentes_json, total_capacitados, creado_por, creado_en
            ) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)
        """, (
            normalizar_empresa(req.empresa), req.codigo_acta, req.tema, req.temario, req.actividad,
            req.accion_correctiva, req.modalidad, req.tipo, json.dumps(req.categorias),
            req.otros_cat, req.fecha, req.hora_inicio, req.hora_termino, req.total_horas,
            req.sede, req.departamento, req.area, req.seccion, req.zona,
            req.grupo_objetivo, req.cultivo, req.unidad, req.expositor_nombre,
            req.expositor_institucion, req.expositor_dni, req.expositor_cargo,
            req.expositor_firma, req.evidencia_foto, req.evidencia_timestamp,
            json.dumps(req.asistentes), len(req.asistentes), req.creado_por,
            datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        ))
        if req.programacion_id:
            conn.execute("UPDATE programaciones SET estado='EJECUTADO' WHERE id=?", (req.programacion_id,))
        conn.commit()
    except DB_INTEGRITY_ERRORS:
        conn.rollback()
        conn.close()
        raise HTTPException(status_code=400, detail="El Código de Acta ya existe en el servidor")
    conn.close()
    return {"ok": True}


def verificar_admin(conn, username: str):
    user = conn.execute(
        "SELECT rol FROM usuarios WHERE username=? AND activo=1",
        ((username or "").strip(),)
    ).fetchone()
    if not user or user["rol"] != "ADMIN":
        raise HTTPException(status_code=403, detail="Solo el administrador tiene permisos para esta acción")


@app.put("/api/registros/{registro_id}")
def update_registro(registro_id: int, req: RegistroUpdateReq):
    conn = get_db()
    try:
        verificar_admin(conn, req.admin_user)
        existente = conn.execute("SELECT * FROM registros WHERE id=?", (registro_id,)).fetchone()
        if not existente:
            raise HTTPException(status_code=404, detail="Registro no encontrado")

        empresa_val = normalizar_empresa(req.empresa) if req.empresa else existente["empresa"]
        firma_val = req.expositor_firma if req.expositor_firma else existente["expositor_firma"]
        foto_val = req.evidencia_foto if req.evidencia_foto else existente["evidencia_foto"]
        ts_val = req.evidencia_timestamp if req.evidencia_timestamp is not None else existente["evidencia_timestamp"]

        conn.execute("""
            UPDATE registros SET
                empresa=?, codigo_acta=?, tema=?, temario=?, actividad=?, accion_correctiva=?,
                modalidad=?, tipo=?, categorias=?, otros_cat=?, fecha=?, hora_inicio=?,
                hora_termino=?, total_horas=?, sede=?, departamento=?, area=?, seccion=?,
                zona=?, grupo_objetivo=?, cultivo=?, unidad=?, expositor_nombre=?,
                expositor_institucion=?, expositor_dni=?, expositor_cargo=?,
                expositor_firma=?, evidencia_foto=?, evidencia_timestamp=?,
                asistentes_json=?, total_capacitados=?
            WHERE id=?
        """, (
            empresa_val, req.codigo_acta, req.tema, req.temario, req.actividad,
            req.accion_correctiva, req.modalidad, req.tipo, json.dumps(req.categorias),
            req.otros_cat, req.fecha, req.hora_inicio, req.hora_termino, req.total_horas,
            req.sede, req.departamento, req.area, req.seccion, req.zona,
            req.grupo_objetivo, req.cultivo, req.unidad, req.expositor_nombre,
            req.expositor_institucion, req.expositor_dni, req.expositor_cargo,
            firma_val, foto_val, ts_val,
            json.dumps(req.asistentes), len(req.asistentes),
            registro_id
        ))
        conn.commit()
    except DB_INTEGRITY_ERRORS:
        conn.rollback()
        conn.close()
        raise HTTPException(status_code=400, detail="El Código de Acta ya existe en otro registro")
    except HTTPException:
        conn.close()
        raise
    conn.close()
    return {"ok": True, "id": registro_id}


@app.delete("/api/registros/{registro_id}")
@app.post("/api/registros/{registro_id}/eliminar")
def delete_registro(registro_id: int, admin_user: str = ""):
    conn = get_db()
    try:
        verificar_admin(conn, admin_user)
        cur = conn.cursor()
        cur.execute("DELETE FROM registros WHERE id=?", (registro_id,))
        if cur.rowcount == 0:
            raise HTTPException(status_code=404, detail="Registro no encontrado")
        conn.commit()
    except HTTPException:
        conn.close()
        raise
    conn.close()
    return {"ok": True, "id": registro_id}


@app.get("/api/exportar-excel")
def exportar_excel():
    conn = get_db()
    rows = conn.execute("SELECT * FROM registros ORDER BY id DESC").fetchall()
    conn.close()

    wb = openpyxl.Workbook()
    ws_resumen = wb.active
    ws_resumen.title = "Consolidado Capacitaciones"
    ws_detalle = wb.create_sheet("Detalle Participantes")

    header_fill = PatternFill(start_color="1B4332", end_color="1B4332", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True)

    headers_res = [
        "ID", "Empresa", "Código Acta", "Fecha", "Hora Inicio", "Hora Término",
        "Total Horas", "Tema", "Temario", "Actividad", "Acción Correctiva",
        "Modalidad", "Tipo", "Categorías", "Sede", "Departamento", "Área",
        "Sección", "Zona", "Grupo Objetivo", "Cultivo", "Unidad",
        "Expositor", "Institución", "DNI Expositor", "Cargo Expositor",
        "Total Capacitados", "Registrado Por", "Fecha Registro"
    ]
    ws_resumen.append(headers_res)
    for col in range(1, len(headers_res) + 1):
        cell = ws_resumen.cell(row=1, column=col)
        cell.fill = header_fill
        cell.font = header_font

    headers_det = [
        "Empresa", "Código Acta", "Fecha", "Tema", "Departamento", "Área",
        "Sección", "N°", "DNI Participante", "Apellidos y Nombres", "Área/Cargo"
    ]
    ws_detalle.append(headers_det)
    for col in range(1, len(headers_det) + 1):
        cell = ws_detalle.cell(row=1, column=col)
        cell.fill = header_fill
        cell.font = header_font

    for r in rows:
        cats = ", ".join(json.loads(r["categorias"]))
        ws_resumen.append([
            r["id"], r["empresa"], r["codigo_acta"], r["fecha"], r["hora_inicio"],
            r["hora_termino"], r["total_horas"], r["tema"], r["temario"],
            r["actividad"], r["accion_correctiva"], r["modalidad"], r["tipo"],
            cats, r["sede"], r["departamento"], r["area"], r["seccion"],
            r["zona"], r["grupo_objetivo"], r["cultivo"], r["unidad"],
            r["expositor_nombre"], r["expositor_institucion"], r["expositor_dni"],
            r["expositor_cargo"], r["total_capacitados"], r["creado_por"], r["creado_en"]
        ])
        asistentes = json.loads(r["asistentes_json"])
        for idx, a in enumerate(asistentes, 1):
            ws_detalle.append([
                r["empresa"], r["codigo_acta"], r["fecha"], r["tema"],
                r["departamento"], r["area"], r["seccion"],
                idx, a.get("dni", ""), a.get("nombres", ""), a.get("cargo", "")
            ])

    stream = io.BytesIO()
    wb.save(stream)
    stream.seek(0)
    filename = f"Reporte_GDH_Capacitaciones_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"
    return StreamingResponse(
        stream,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f"attachment; filename={filename}"}
    )


if __name__ == "__main__":
    import uvicorn
    port = int(os.environ.get("PORT", "8000"))
    is_render = bool(os.environ.get("RENDER"))
    uvicorn.run("server:app", host="0.0.0.0", port=port, reload=not is_render)