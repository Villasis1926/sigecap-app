from sqlalchemy import Column, Integer, String, Boolean, Date, Time, Numeric, ForeignKey, DateTime, Text
from sqlalchemy.orm import declarative_base, relationship
from datetime import datetime

# Definición de Base para SQLAlchemy
Base = declarative_base()

class Personal(Base):
    __tablename__ = "personal"

    dni = Column(String(15), primary_key=True, index=True)
    apellidos_nombres = Column(String(150), nullable=False)
    departamento = Column(String(100))
    area = Column(String(100))
    cargo = Column(String(100))
    estado = Column(String(20), default="ACTIVO")  # ACTIVO / CESADO

class Capacitacion(Base):
    __tablename__ = "capacitaciones"

    id = Column(Integer, primary_key=True, index=True)
    codigo_acta = Column(String(50), unique=True, index=True)
    
    # Empresa y Control
    razon_social = Column(String(150), default="SUREXPORT")
    ruc = Column(String(20))
    direccion = Column(String(200))
    actividad_empresa = Column(String(150))
    
    # Datos de Sesión
    tema = Column(String(200), nullable=False)
    temario = Column(Text)
    actividad = Column(String(50))      # Inducción, Capacitación, Entrenamiento, Simulacro, Charla
    accion_correctiva = Column(Boolean, default=False)
    modalidad = Column(String(30))      # Interna / Inhouse
    tipo = Column(String(50))           # Auditoría, Técnica, Habilidades blandas, Otros
    categoria = Column(String(50))      # SST, BRCGS, GLOBALG.A.P., FSMA, HACCP, etc.
    categoria_otros = Column(String(100))
    
    # Tiempos y Ubicación
    fecha = Column(Date, nullable=False)
    hora_inicio = Column(Time, nullable=False)
    hora_termino = Column(Time, nullable=False)
    total_horas = Column(Numeric(4, 2))
    
    sede = Column(String(80))
    departamento = Column(String(80))
    area = Column(String(80))
    seccion = Column(String(80))
    zona = Column(String(80))
    grupo_objetivo = Column(String(100))
    cultivo = Column(String(50))        # Arándano, etc.
    unidad = Column(String(20))         # Campo / Packing
    
    # Expositor
    expositor_nombre = Column(String(150), nullable=False)
    expositor_dni = Column(String(15))
    institucion_procedencia = Column(String(150))
    firma_expositor_base64 = Column(Text)  # Imagen de la firma
    
    # V°B° C&D (Aprobación)
    vbo_firma_base64 = Column(Text)        # Sello y firma del jefe
    vbo_estado = Column(String(20), default="PENDIENTE") # PENDIENTE / APROBADO
    
    creado_en = Column(DateTime, default=datetime.utcnow)

    # Relación con la lista de participantes
    asistentes = relationship("CapacitacionAsistencia", back_populates="capacitacion")

class CapacitacionAsistencia(Base):
    __tablename__ = "capacitacion_asistencia"

    id = Column(Integer, primary_key=True, index=True)
    capacitacion_id = Column(Integer, ForeignKey("capacitaciones.id", ondelete="CASCADE"))
    trabajador_dni = Column(String(15), ForeignKey("personal.dni"))
    
    # Snapshot de datos al momento de firmar
    apellidos_nombres = Column(String(150))
    area_cargo = Column(String(150))
    firma_trabajador_base64 = Column(Text, nullable=False)
    fecha_registro = Column(DateTime, default=datetime.utcnow)

    capacitacion = relationship("Capacitacion", back_populates="asistentes")
    trabajador = relationship("Personal")