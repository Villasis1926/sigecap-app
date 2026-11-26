"""
Migra los datos locales de gdh_real.db (SQLite) hacia PostgreSQL (Neon / Supabase)
usando la variable de entorno DATABASE_URL.

Uso en PowerShell:
    $env:DATABASE_URL="postgresql://usuario:clave@host/neondb?sslmode=require"
    python migrar_sqlite_a_postgres.py
"""
import os
import sqlite3
from pathlib import Path

DATABASE_URL = os.environ.get("DATABASE_URL", "").strip()
if not DATABASE_URL.startswith(("postgres://", "postgresql://")):
    raise SystemExit(
        "❌ Defina primero DATABASE_URL con su cadena de conexión de Neon/Supabase.\n"
        '   Ejemplo: $env:DATABASE_URL="postgresql://user:pass@host/neondb?sslmode=require"'
    )

import server  # Inicializa tablas en PostgreSQL automáticamente vía init_db()

SQLITE_PATH = Path(__file__).resolve().parent / "gdh_real.db"
if not SQLITE_PATH.exists():
    raise SystemExit(f"❌ No se encontró el archivo local: {SQLITE_PATH}")


def migrar():
    src = sqlite3.connect(str(SQLITE_PATH))
    src.row_factory = sqlite3.Row
    dst = server.get_db()
    if not dst.is_pg:
        raise SystemExit("❌ server.py no detectó PostgreSQL. Verifique DATABASE_URL.")

    cur = dst.cursor()

    # 1. Usuarios
    usuarios = src.execute("SELECT username, password, nombre_completo, rol, activo FROM usuarios").fetchall()
    u_ok = 0
    for u in usuarios:
        cur.execute(
            """INSERT INTO usuarios (username, password, nombre_completo, rol, activo)
               VALUES (?, ?, ?, ?, ?)
               ON CONFLICT (username) DO UPDATE SET
                 password = EXCLUDED.password,
                 nombre_completo = EXCLUDED.nombre_completo,
                 rol = EXCLUDED.rol,
                 activo = EXCLUDED.activo""",
            (u["username"], u["password"], u["nombre_completo"], u["rol"], u["activo"]),
        )
        u_ok += 1

    # 2. Maestro Personal
    personal = src.execute("SELECT dni, nombres, cargo FROM maestro_personal").fetchall()
    for p in personal:
        cur.execute(
            """INSERT INTO maestro_personal (dni, nombres, cargo)
               VALUES (?, ?, ?)
               ON CONFLICT (dni) DO UPDATE SET
                 nombres = EXCLUDED.nombres,
                 cargo = EXCLUDED.cargo""",
            (p["dni"], p["nombres"], p["cargo"]),
        )

    # 3. Maestro Temas
    temas = src.execute("SELECT tema, temario, categoria, area_responsable FROM maestro_temas").fetchall()
    t_ins = 0
    for t in temas:
        existe = cur.execute(
            "SELECT id FROM maestro_temas WHERE LOWER(TRIM(tema)) = LOWER(?)",
            ((t["tema"] or "").strip(),),
        ).fetchone()
        if existe:
            cur.execute(
                "UPDATE maestro_temas SET temario=?, categoria=?, area_responsable=? WHERE id=?",
                (t["temario"] or "", t["categoria"] or "", t["area_responsable"] or "", existe["id"]),
            )
        else:
            cur.execute(
                "INSERT INTO maestro_temas (tema, temario, categoria, area_responsable) VALUES (?, ?, ?, ?)",
                (t["tema"] or "", t["temario"] or "", t["categoria"] or "", t["area_responsable"] or ""),
            )
            t_ins += 1

    # 4. Maestro DAS
    das_rows = src.execute("SELECT departamento, area, seccion FROM maestro_das").fetchall()
    d_ins = 0
    for d in das_rows:
        existe = cur.execute(
            "SELECT id FROM maestro_das WHERE LOWER(departamento)=LOWER(?) AND LOWER(area)=LOWER(?) AND LOWER(seccion)=LOWER(?)",
            (d["departamento"], d["area"], d["seccion"]),
        ).fetchone()
        if not existe:
            cur.execute(
                "INSERT INTO maestro_das (departamento, area, seccion) VALUES (?, ?, ?)",
                (d["departamento"], d["area"], d["seccion"]),
            )
            d_ins += 1

    # 5. Programaciones
    progs = src.execute(
        "SELECT empresa, mes, semana, sede, area, tema, temario, hora, motivo, estado, es_emergente, creado_por FROM programaciones"
    ).fetchall()
    p_ins = 0
    for pr in progs:
        existe = cur.execute(
            "SELECT id FROM programaciones WHERE empresa=? AND semana=? AND tema=? AND area=? AND sede=?",
            (pr["empresa"], pr["semana"], pr["tema"], pr["area"], pr["sede"]),
        ).fetchone()
        if not existe:
            cur.execute(
                """INSERT INTO programaciones (
                    empresa, mes, semana, sede, area, tema, temario, hora, motivo, estado, es_emergente, creado_por
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)""",
                (
                    pr["empresa"], pr["mes"], pr["semana"], pr["sede"], pr["area"],
                    pr["tema"], pr["temario"], pr["hora"], pr["motivo"],
                    pr["estado"], pr["es_emergente"], pr["creado_por"],
                ),
            )
            p_ins += 1

    # 6. Registros (Actas)
    regs = src.execute("SELECT * FROM registros").fetchall()
    r_ins = 0
    for r in regs:
        existe = cur.execute("SELECT id FROM registros WHERE codigo_acta=?", (r["codigo_acta"],)).fetchone()
        if not existe:
            cur.execute(
                """INSERT INTO registros (
                    empresa, codigo_acta, tema, temario, actividad, accion_correctiva,
                    modalidad, tipo, categorias, otros_cat, fecha, hora_inicio,
                    hora_termino, total_horas, sede, departamento, area, seccion,
                    zona, grupo_objetivo, cultivo, unidad, expositor_nombre,
                    expositor_institucion, expositor_dni, expositor_cargo,
                    expositor_firma, evidencia_foto, evidencia_timestamp,
                    asistentes_json, total_capacitados, creado_por, creado_en
                ) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
                (
                    r["empresa"], r["codigo_acta"], r["tema"], r["temario"], r["actividad"],
                    r["accion_correctiva"], r["modalidad"], r["tipo"], r["categorias"],
                    r["otros_cat"], r["fecha"], r["hora_inicio"], r["hora_termino"],
                    r["total_horas"], r["sede"], r["departamento"], r["area"], r["seccion"],
                    r["zona"], r["grupo_objetivo"], r["cultivo"], r["unidad"],
                    r["expositor_nombre"], r["expositor_institucion"], r["expositor_dni"],
                    r["expositor_cargo"], r["expositor_firma"], r["evidencia_foto"],
                    r["evidencia_timestamp"], r["asistentes_json"], r["total_capacitados"],
                    r["creado_por"], r["creado_en"],
                ),
            )
            r_ins += 1

    server.sincronizar_estados_programaciones(dst)
    dst.commit()
    dst.close()
    src.close()

    print(
        f"✅ Migración a PostgreSQL completada:\n"
        f"   - Usuarios sincronizados: {u_ok}\n"
        f"   - Personal sincronizado: {len(personal)}\n"
        f"   - Temas nuevos: {t_ins} (de {len(temas)})\n"
        f"   - DAS nuevos: {d_ins} (de {len(das_rows)})\n"
        f"   - Programaciones nuevas: {p_ins} (de {len(progs)})\n"
        f"   - Actas nuevas: {r_ins} (de {len(regs)})"
    )


if __name__ == "__main__":
    migrar()
