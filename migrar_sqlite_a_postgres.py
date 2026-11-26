"""
Migra los datos locales de gdh_real.db (SQLite) hacia PostgreSQL (Neon / Supabase).

Uso en PowerShell (sin problemas de comillas ni '&'):
    python migrar_sqlite_a_postgres.py
(y cuando lo pida, pega la URL de Neon y presiona Enter)
"""
import os
import sys
import sqlite3
from pathlib import Path

DATABASE_URL = os.environ.get("DATABASE_URL", "").strip()
if not DATABASE_URL and len(sys.argv) > 1:
    DATABASE_URL = sys.argv[1].strip()
if not DATABASE_URL:
    DATABASE_URL = input("Pega tu DATABASE_URL de Neon/Supabase y presiona Enter:\n> ").strip()

DATABASE_URL = DATABASE_URL.strip('"').strip("'")
if not DATABASE_URL.startswith(("postgres://", "postgresql://")):
    raise SystemExit("❌ La URL debe empezar con postgresql:// o postgres://")

os.environ["DATABASE_URL"] = DATABASE_URL

try:
    import psycopg2
    from psycopg2.extras import execute_values
except ImportError:
    raise SystemExit("❌ Falta instalar psycopg2-binary. Ejecuta: pip install psycopg2-binary")

import server  # Inicializa las tablas en PostgreSQL automáticamente

SQLITE_PATH = Path(__file__).resolve().parent / "gdh_real.db"
if not SQLITE_PATH.exists():
    raise SystemExit(f"❌ No se encontró el archivo local: {SQLITE_PATH}")


def migrar():
    print("🔄 Conectando a PostgreSQL y leyendo gdh_real.db...")
    src = sqlite3.connect(str(SQLITE_PATH))
    src.row_factory = sqlite3.Row
    dst = server.get_db()
    if not dst.is_pg:
        raise SystemExit("❌ server.py no detectó PostgreSQL. Verifique DATABASE_URL.")

    raw_cur = dst._conn.cursor()
    cur = dst.cursor()

    # 1. Usuarios
    usuarios = src.execute("SELECT username, password, nombre_completo, rol, activo FROM usuarios").fetchall()
    if usuarios:
        execute_values(
            raw_cur,
            """INSERT INTO usuarios (username, password, nombre_completo, rol, activo)
               VALUES %s
               ON CONFLICT (username) DO UPDATE SET
                 password = EXCLUDED.password,
                 nombre_completo = EXCLUDED.nombre_completo,
                 rol = EXCLUDED.rol,
                 activo = EXCLUDED.activo""",
            [(u["username"], u["password"], u["nombre_completo"], u["rol"], u["activo"]) for u in usuarios],
            page_size=200,
        )
    print(f"  ✔ Usuarios sincronizados: {len(usuarios)}")

    # 2. Maestro Personal
    personal = src.execute("SELECT dni, nombres, cargo FROM maestro_personal").fetchall()
    if personal:
        execute_values(
            raw_cur,
            """INSERT INTO maestro_personal (dni, nombres, cargo)
               VALUES %s
               ON CONFLICT (dni) DO UPDATE SET
                 nombres = EXCLUDED.nombres,
                 cargo = EXCLUDED.cargo""",
            [(p["dni"], p["nombres"], p["cargo"]) for p in personal],
            page_size=500,
        )
    print(f"  ✔ Personal sincronizado: {len(personal)}")

    # 3. Maestro Temas
    temas = src.execute("SELECT tema, temario, categoria, area_responsable FROM maestro_temas").fetchall()
    exist_temas = {
        (r["tema"] or "").strip().lower(): r["id"]
        for r in cur.execute("SELECT id, tema FROM maestro_temas").fetchall()
    }
    nuevos_temas = []
    t_upd = 0
    for t in temas:
        k = (t["tema"] or "").strip().lower()
        if not k:
            continue
        if k in exist_temas:
            cur.execute(
                "UPDATE maestro_temas SET temario=?, categoria=?, area_responsable=? WHERE id=?",
                (t["temario"] or "", t["categoria"] or "", t["area_responsable"] or "", exist_temas[k]),
            )
            t_upd += 1
        else:
            nuevos_temas.append((t["tema"] or "", t["temario"] or "", t["categoria"] or "", t["area_responsable"] or ""))
            exist_temas[k] = -1
    if nuevos_temas:
        execute_values(
            raw_cur,
            "INSERT INTO maestro_temas (tema, temario, categoria, area_responsable) VALUES %s",
            nuevos_temas,
            page_size=200,
        )
    print(f"  ✔ Temas: {len(nuevos_temas)} nuevos, {t_upd} actualizados")

    # 4. Maestro DAS
    das_rows = src.execute("SELECT departamento, area, seccion FROM maestro_das").fetchall()
    exist_das = {
        ((r["departamento"] or "").lower(), (r["area"] or "").lower(), (r["seccion"] or "").lower())
        for r in cur.execute("SELECT departamento, area, seccion FROM maestro_das").fetchall()
    }
    nuevos_das = []
    for d in das_rows:
        key = ((d["departamento"] or "").lower(), (d["area"] or "").lower(), (d["seccion"] or "").lower())
        if key not in exist_das:
            exist_das.add(key)
            nuevos_das.append((d["departamento"], d["area"], d["seccion"]))
    if nuevos_das:
        execute_values(
            raw_cur,
            "INSERT INTO maestro_das (departamento, area, seccion) VALUES %s",
            nuevos_das,
            page_size=500,
        )
    print(f"  ✔ DAS nuevos: {len(nuevos_das)} (de {len(das_rows)})")

    # 5. Programaciones (en bloque rápido)
    progs = src.execute(
        "SELECT empresa, mes, semana, sede, area, tema, temario, hora, motivo, estado, es_emergente, creado_por FROM programaciones"
    ).fetchall()
    exist_progs = {
        (r["empresa"], r["semana"], r["tema"], r["area"], r["sede"])
        for r in cur.execute("SELECT empresa, semana, tema, area, sede FROM programaciones").fetchall()
    }
    nuevas_progs = []
    for pr in progs:
        key = (pr["empresa"], pr["semana"], pr["tema"], pr["area"], pr["sede"])
        if key not in exist_progs:
            exist_progs.add(key)
            nuevas_progs.append((
                pr["empresa"], pr["mes"], pr["semana"], pr["sede"], pr["area"],
                pr["tema"], pr["temario"], pr["hora"], pr["motivo"],
                pr["estado"], pr["es_emergente"], pr["creado_por"],
            ))
    if nuevas_progs:
        execute_values(
            raw_cur,
            """INSERT INTO programaciones (
                empresa, mes, semana, sede, area, tema, temario, hora, motivo, estado, es_emergente, creado_por
            ) VALUES %s""",
            nuevas_progs,
            page_size=300,
        )
    print(f"  ✔ Programaciones nuevas: {len(nuevas_progs)} (de {len(progs)})")

    # 6. Registros (Actas)
    regs = src.execute("SELECT * FROM registros").fetchall()
    exist_regs = {r["codigo_acta"] for r in cur.execute("SELECT codigo_acta FROM registros").fetchall()}
    nuevos_regs = []
    for r in regs:
        if r["codigo_acta"] not in exist_regs:
            exist_regs.add(r["codigo_acta"])
            nuevos_regs.append((
                r["empresa"], r["codigo_acta"], r["tema"], r["temario"], r["actividad"],
                r["accion_correctiva"], r["modalidad"], r["tipo"], r["categorias"],
                r["otros_cat"], r["fecha"], r["hora_inicio"], r["hora_termino"],
                r["total_horas"], r["sede"], r["departamento"], r["area"], r["seccion"],
                r["zona"], r["grupo_objetivo"], r["cultivo"], r["unidad"],
                r["expositor_nombre"], r["expositor_institucion"], r["expositor_dni"],
                r["expositor_cargo"], r["expositor_firma"], r["evidencia_foto"],
                r["evidencia_timestamp"], r["asistentes_json"], r["total_capacitados"],
                r["creado_por"], r["creado_en"],
            ))
    if nuevos_regs:
        execute_values(
            raw_cur,
            """INSERT INTO registros (
                empresa, codigo_acta, tema, temario, actividad, accion_correctiva,
                modalidad, tipo, categorias, otros_cat, fecha, hora_inicio,
                hora_termino, total_horas, sede, departamento, area, seccion,
                zona, grupo_objetivo, cultivo, unidad, expositor_nombre,
                expositor_institucion, expositor_dni, expositor_cargo,
                expositor_firma, evidencia_foto, evidencia_timestamp,
                asistentes_json, total_capacitados, creado_por, creado_en
            ) VALUES %s""",
            nuevos_regs,
            page_size=50,
        )
    print(f"  ✔ Actas nuevas: {len(nuevos_regs)} (de {len(regs)})")

    server.sincronizar_estados_programaciones(dst)
    dst.commit()
    raw_cur.close()
    dst.close()
    src.close()
    print("✅ ¡Migración a PostgreSQL completada con éxito!")


if __name__ == "__main__":
    migrar()
