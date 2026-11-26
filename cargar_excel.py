import pandas as pd
from sqlalchemy.orm import Session
from main import SessionLocal
import models

def cargar_personal_desde_excel(ruta_excel: str):
    db: Session = SessionLocal()
    
    try:
        # Leer archivo Excel
        df = pd.read_excel(ruta_excel)
        
        # NOTA: Reemplaza los nombres entre comillas si en tu Excel se llaman diferente
        # Ejemplo: df['DNI'], df['NOMBRES'], df['AREA'], df['CARGO'], df['ESTADO']
        
        registros_procesados = 0
        
        for index, row in df.iterrows():
            dni_str = str(row['DNI']).strip()
            
            # Buscar si el trabajador ya existe en la base de datos
            persona = db.query(models.Personal).filter(models.Personal.dni == dni_str).first()
            
            if not persona:
                # Crear nuevo registro
                persona = models.Personal(
                    dni=dni_str,
                    apellidos_nombres=str(row['NOMBRES_APELLIDOS']).strip(),
                    departamento=str(row.get('DEPARTAMENTO', '')),
                    area=str(row.get('AREA', '')),
                    cargo=str(row.get('CARGO', '')),
                    estado=str(row.get('ESTADO', 'ACTIVO')).upper()
                )
                db.add(persona)
            else:
                # Actualizar datos existentes
                persona.apellidos_nombres = str(row['NOMBRES_APELLIDOS']).strip()
                persona.departamento = str(row.get('DEPARTAMENTO', ''))
                persona.area = str(row.get('AREA', ''))
                persona.cargo = str(row.get('CARGO', ''))
                persona.estado = str(row.get('ESTADO', 'ACTIVO')).upper()
            
            registros_procesados += 1
        
        db.commit()
        print(f"✅ ¡Éxito! Se procesaron {registros_procesados} trabajadores en la base de datos.")
        
    except Exception as e:
        db.rollback()
        print(f"❌ Error al procesar el archivo Excel: {e}")
    finally:
        db.close()

if __name__ == "__main__":
    # Cambia 'personal.xlsx' por el nombre o ruta exacta de tu archivo Excel
    cargar_personal_desde_excel("personal.xlsx")