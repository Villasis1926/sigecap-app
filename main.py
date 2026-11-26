from fastapi import FastAPI, Depends, HTTPException, status
from fastapi.middleware.cors import CORSMiddleware
from sqlalchemy import create_engine, Column, Integer, String, Boolean, Text
from sqlalchemy.orm import sessionmaker, Session
from pydantic import BaseModel
from typing import List, Optional
from datetime import datetime, date
import unicodedata
import re
import models

SQLALCHEMY_DATABASE_URL = "sqlite:///./gdh_database.db"

engine = create_engine(SQLALCHEMY_DATABASE_URL, connect_args={"check_same_thread": False})
SessionLocal = sessionmaker(autocommit=False, autoflush=False, bind=engine)

models.Base.metadata.create_all(bind=engine)

app = FastAPI(title="Sistema GDH - Capacitaciones SUREXPORT | POB")

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)


def get_db():
    db = SessionLocal()
    try:
        yield db
    finally:
        db.close()


# --- Modelo de Programación / Plan Anual / Emergentes ---
class Programacion(models.Base):
    __tablename__ = "programaciones"

    id = Column(Integer, primary_key=True, index=True)
    empresa = Column(String(50), index=True, nullable=False)       # SUREXPORT | POB
    mes = Column(String(20), index=True, default="")               # Enero..Diciembre
    semana = Column(Integer, index=True, nullable=False)           # 1..52
    sede = Column(String(120), default="")                         # Dinámico desde Excel / Emergente
    area = Column(String(120), default="")
    tema = Column(String(255), nullable=False)
    temario = Column(Text, default="")
    hora = Column(String(20), default="08:00")
    motivo = Column(String(255), default="")
    estado = Column(String(30), default="PENDIENTE")               # PENDIENTE | EJECUTADO | NO EJECUTADO
    es_emergente = Column(Boolean, default=False)
    creado_por = Column(String(100), default="sistema")


models.Base.metadata.create_all(bind=engine)


# --- Esquemas Pydantic ---
class AsistenteCreate(BaseModel):
    trabajador_dni: str
    apellidos_nombres: str
    area_cargo: str
    firma_trabajador_base64: str


class CapacitacionCreate(BaseModel):
    empresa: str
    programacion_id: Optional[int] = None
    sede: str
    area_responsable: str
    tema: str
    temario: Optional[str] = ""
    actividad: str
    accion_correctiva: bool = False
    modalidad: str
    tipo: str
    categoria: str
    categoria_otros: Optional[str] = ""
    fecha: str  # YYYY-MM-DD
    hora_inicio: str  # HH:MM
    hora_termino: str  # HH:MM
    total_horas: float
    departamento: Optional[str] = ""
    area: Optional[str] = ""
    seccion: Optional[str] = ""
    zona: Optional[str] = ""
    grupo_objetivo: Optional[str] = ""
    cultivo: Optional[str] = ""
    unidad: Optional[str] = ""
    expositor_nombre: str
    expositor_dni: Optional[str] = ""
    institucion_procedencia: Optional[str] = ""
    firma_expositor_base64: str
    asistentes: List[AsistenteCreate]


class ProgramacionCreate(BaseModel):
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


# --- Utilidades de Normalización y Validación ---
MESES_NOMBRES = {
    1: "Enero", 2: "Febrero", 3: "Marzo", 4: "Abril",
    5: "Mayo", 6: "Junio", 7: "Julio", 8: "Agosto",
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


def _normalizar_texto(texto: str) -> str:
    if not texto:
        return ""
    nfkd = unicodedata.normalize("NFD", str(texto).lower().strip())
    return "".join(ch for ch in nfkd if unicodedata.category(ch) != "Mn")


def normalizar_empresa(valor: Optional[str], fallback: str = "SUREXPORT") -> str:
    limpio = _normalizar_texto(valor or "")
    if not limpio:
        limpio = _normalizar_texto(fallback)
    if "surexport" in limpio or limpio == "srx" or limpio.startswith("srx"):
        return "SUREXPORT"
    if "pob" in limpio:
        return "POB"
    return (valor or fallback).strip().upper()


def mes_desde_semana(semana: int, anio: Optional[int] = None) -> str:
    sem = normalizar_semana(semana)
    yr = anio if anio is not None else datetime.now().year
    d = date.fromisocalendar(yr, sem, 4)
    return MESES_NOMBRES[d.month]


def normalizar_mes(valor: Optional[str], semana: Optional[int] = None) -> str:
    if semana is not None:
        return mes_desde_semana(semana)
    clave = _normalizar_texto(valor or "")
    if clave in MESES_MAP:
        return MESES_MAP[clave]
    return mes_desde_semana(1)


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


def _es_tema_duplicado(tema_nuevo: str, tema_existente: str) -> bool:
    a = _normalizar_texto(tema_nuevo)
    b = _normalizar_texto(tema_existente)
    if not a or not b:
        return False
    if a == b:
        return True
    if len(a) > 6 and len(b) > 6 and (a in b or b in a):
        return True
    return False


# --- Rutas de la API ---
@app.get("/")
def root():
    return {"status": "API GDH activa y conectada"}


@app.get("/api/personal/{dni}")
def buscar_personal(dni: str, db: Session = Depends(get_db)):
    persona = db.query(models.Personal).filter(
        models.Personal.dni == dni,
        models.Personal.estado == "ACTIVO"
    ).first()

    if not persona:
        raise HTTPException(status_code=404, detail="Trabajador no encontrado o cesado")

    return {
        "dni": persona.dni,
        "apellidos_nombres": persona.apellidos_nombres,
        "area": persona.area,
        "cargo": persona.cargo,
        "area_cargo": f"{persona.area} / {persona.cargo}"
    }


@app.post("/api/capacitaciones/", status_code=status.HTTP_201_CREATED)
def crear_capacitacion(datos: CapacitacionCreate, db: Session = Depends(get_db)):
    try:
        conteo = db.query(models.Capacitacion).count() + 1
        codigo_acta = f"ACTA-{datetime.now().strftime('%Y%m%d')}-{conteo:04d}"

        fecha_obj = datetime.strptime(datos.fecha, "%Y-%m-%d").date()
        h_inicio_obj = datetime.strptime(datos.hora_inicio, "%H:%M").time()
        h_fin_obj = datetime.strptime(datos.hora_termino, "%H:%M").time()

        empresa_oficial = normalizar_empresa(datos.empresa)

        nueva_capacitacion = models.Capacitacion(
            codigo_acta=codigo_acta,
            razon_social=empresa_oficial,
            sede=datos.sede,
            tema=datos.tema,
            temario=datos.temario,
            actividad=datos.actividad,
            accion_correctiva=datos.accion_correctiva,
            modalidad=datos.modalidad,
            tipo=datos.tipo,
            categoria=datos.categoria,
            categoria_otros=datos.categoria_otros,
            fecha=fecha_obj,
            hora_inicio=h_inicio_obj,
            hora_termino=h_fin_obj,
            total_horas=datos.total_horas,
            departamento=datos.departamento,
            area=datos.area,
            seccion=datos.seccion,
            zona=datos.zona,
            grupo_objetivo=datos.grupo_objetivo,
            cultivo=datos.cultivo,
            unidad=datos.unidad,
            expositor_nombre=datos.expositor_nombre,
            expositor_dni=datos.expositor_dni,
            institucion_procedencia=datos.institucion_procedencia,
            firma_expositor_base64=datos.firma_expositor_base64,
            vbo_estado="PENDIENTE"
        )

        db.add(nueva_capacitacion)
        db.flush()

        for ast in datos.asistentes:
            asistencia = models.CapacitacionAsistencia(
                capacitacion_id=nueva_capacitacion.id,
                trabajador_dni=ast.trabajador_dni,
                apellidos_nombres=ast.apellidos_nombres,
                area_cargo=ast.area_cargo,
                firma_trabajador_base64=ast.firma_trabajador_base64
            )
            db.add(asistencia)

        if datos.programacion_id:
            prog = db.query(Programacion).filter(Programacion.id == datos.programacion_id).first()
            if prog:
                prog.estado = "EJECUTADO"

        db.commit()

        return {
            "mensaje": "Capacitación registrada exitosamente",
            "id": nueva_capacitacion.id,
            "codigo_acta": codigo_acta
        }

    except Exception as e:
        db.rollback()
        raise HTTPException(status_code=500, detail=f"Error al guardar la capacitación: {str(e)}")


@app.get("/api/capacitaciones/")
def listar_capacitaciones(db: Session = Depends(get_db)):
    capacitaciones = db.query(models.Capacitacion).all()
    resultado = []
    for c in capacitaciones:
        total_asistentes = db.query(models.CapacitacionAsistencia).filter(
            models.CapacitacionAsistencia.capacitacion_id == c.id
        ).count()

        resultado.append({
            "id": c.id,
            "codigo_acta": c.codigo_acta,
            "fecha": str(c.fecha),
            "empresa": normalizar_empresa(c.razon_social),
            "sede": c.sede,
            "area": c.area,
            "tema": c.tema,
            "categoria": c.categoria,
            "expositor": c.expositor_nombre,
            "total_asistentes": total_asistentes,
            "vbo_estado": c.vbo_estado
        })
    return resultado


# --- Endpoints de Programación (por Mes y Semana 1-52, con Sede y Área) ---
@app.get("/api/programacion")
def listar_programacion(
    empresa: Optional[str] = None,
    mes: Optional[str] = None,
    semana: Optional[int] = None,
    sede: Optional[str] = None,
    db: Session = Depends(get_db)
):
    query = db.query(Programacion)
    if empresa:
        query = query.filter(Programacion.empresa == normalizar_empresa(empresa))
    if semana is not None:
        query = query.filter(Programacion.semana == normalizar_semana(semana))
    if sede and sede.strip():
        query = query.filter(Programacion.sede.ilike(f"%{sede.strip()}%"))

    items = query.order_by(Programacion.semana.asc(), Programacion.id.desc()).all()

    if mes and mes.strip().upper() != "TODOS":
        mes_filtro = normalizar_mes(mes, 1)
        items = [p for p in items if normalizar_mes(p.mes, p.semana) == mes_filtro]

    return [
        {
            "id": p.id,
            "empresa": normalizar_empresa(p.empresa),
            "mes": normalizar_mes(p.mes, p.semana),
            "semana": normalizar_semana(p.semana),
            "sede": p.sede or "",
            "area": p.area or "",
            "tema": p.tema,
            "temario": p.temario or "",
            "hora": p.hora or "08:00",
            "motivo": p.motivo or "",
            "estado": calcular_estado_programacion(p.estado, p.semana),
            "es_emergente": p.es_emergente,
            "creado_por": p.creado_por,
        }
        for p in items
    ]


@app.post("/api/programacion", status_code=status.HTTP_201_CREATED)
def crear_programacion_emergente(datos: ProgramacionCreate, db: Session = Depends(get_db)):
    empresa_norm = normalizar_empresa(datos.empresa)
    semana_norm = normalizar_semana(datos.semana)
    mes_norm = normalizar_mes(datos.mes, semana_norm)
    estado_norm = calcular_estado_programacion(datos.estado, semana_norm)

    candidatos = db.query(Programacion).filter(
        Programacion.empresa == empresa_norm,
        Programacion.semana == semana_norm
    ).all()

    for c in candidatos:
        if _es_tema_duplicado(datos.tema, c.tema):
            raise HTTPException(
                status_code=status.HTTP_409_CONFLICT,
                detail=f"Ya existe '{c.tema}' en {empresa_norm} para la Semana {semana_norm} (Estado: {calcular_estado_programacion(c.estado, c.semana)})."
            )

    nuevo = Programacion(
        empresa=empresa_norm,
        mes=mes_norm,
        semana=semana_norm,
        sede=(datos.sede or "").strip(),
        area=(datos.area or "").strip(),
        tema=datos.tema.strip(),
        temario=(datos.temario or "").strip(),
        hora=(datos.hora or "08:00").strip(),
        motivo=(datos.motivo or "").strip(),
        estado=estado_norm,
        es_emergente=bool(datos.es_emergente),
        creado_por=(datos.creado_por or "sistema").strip(),
    )
    db.add(nuevo)
    db.commit()
    db.refresh(nuevo)

    return {
        "id": nuevo.id,
        "empresa": nuevo.empresa,
        "mes": nuevo.mes,
        "semana": nuevo.semana,
        "sede": nuevo.sede,
        "area": nuevo.area,
        "tema": nuevo.tema,
        "temario": nuevo.temario,
        "hora": nuevo.hora,
        "motivo": nuevo.motivo,
        "estado": nuevo.estado,
        "es_emergente": nuevo.es_emergente,
        "creado_por": nuevo.creado_por,
    }


@app.post("/api/programacion/bulk", status_code=status.HTTP_201_CREATED)
def importar_programacion_masiva(items: List[ProgramacionBulkItem], db: Session = Depends(get_db)):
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

        ya_existe = db.query(Programacion).filter(
            Programacion.empresa == emp,
            Programacion.semana == sem,
            Programacion.tema == tema_str,
            Programacion.area == area_str
        ).first()
        if ya_existe:
            continue

        estado_limpio = calcular_estado_programacion(row.estado, sem)

        db.add(Programacion(
            empresa=emp,
            mes=mes_str,
            semana=sem,
            sede=sede_str,
            area=area_str,
            tema=tema_str,
            temario=temario_str,
            hora=(row.hora or "08:00").strip(),
            estado=estado_limpio,
            es_emergente=bool(row.es_emergente),
            creado_por="plan_anual_excel"
        ))
        insertados += 1

    db.commit()
    return {"insertados": insertados}


@app.patch("/api/programacion/{prog_id}/ejecutar")
def marcar_programacion_ejecutada(prog_id: int, db: Session = Depends(get_db)):
    prog = db.query(Programacion).filter(Programacion.id == prog_id).first()
    if not prog:
        raise HTTPException(status_code=404, detail="Programación no encontrada")
    prog.estado = "EJECUTADO"
    db.commit()
    return {"id": prog.id, "estado": prog.estado}


@app.delete("/api/programacion/{prog_id}")
def eliminar_programacion(prog_id: int, db: Session = Depends(get_db)):
    prog = db.query(Programacion).filter(Programacion.id == prog_id).first()
    if not prog:
        raise HTTPException(status_code=404, detail="Programación no encontrada")
    db.delete(prog)
    db.commit()
    return {"ok": True, "id": prog_id}