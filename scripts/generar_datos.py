#!/usr/bin/env python3
"""Genera datos.json (cifrado) a partir del Excel de calificaciones.

Uso:
    python3 scripts/generar_datos.py

Lee (nunca se suben al repositorio, están en .gitignore):
    privado/Calificaciones_DLA.xlsx   Excel de notas, guardado desde Excel
    privado/correos.csv               CEDULA,NOMBRE,EMAIL
    privado/semestral.csv             CEDULA,PARTE1,PARTE2,PARTE3,TALLER (opcional)

Escribe:
    datos.json   Una ficha cifrada por estudiante. Solo se descifra con la
                 cédula y el correo UTP de ese estudiante.

Cifrado: PBKDF2-SHA256 (cédula|correo, sal aleatoria) -> 512 bits.
Los primeros 256 bits son la clave AES-256-GCM; los últimos 256 bits,
pasados por SHA-256, forman el identificador público del registro.
La página (index.html) hace exactamente lo mismo en el navegador.
"""

import base64
import csv
import hashlib
import json
import os
import re
import sys
from datetime import date, datetime, timezone
from pathlib import Path

import openpyxl
from cryptography.hazmat.primitives.ciphers.aead import AESGCM

RAIZ = Path(__file__).resolve().parent.parent
PRIVADO = RAIZ / "privado"
EXCEL = PRIVADO / "Calificaciones_DLA.xlsx"
CORREOS = PRIVADO / "correos.csv"
SEMESTRAL = PRIVADO / "semestral.csv"
SALIDA = RAIZ / "datos.json"

ITERACIONES = 250_000
AVISOS = []  # avisos que se acumulan mientras se generan las fichas
FILA_INICIO, FILA_FIN = 9, 108  # filas de estudiantes en todas las hojas

# Puntos máximos del desglose del semestral.
SEMESTRAL_PARTES = [("Parte 1", 30), ("Parte 2", 10), ("Parte 3", 60)]
TALLER_MAX = 20


# ---------------------------------------------------------------- utilidades
def normalizar_cedula(texto: str) -> str:
    """'08-0123-004567', '8-123-4567' y '8 123 4567' dan lo mismo."""
    partes = re.split(r"[\s\-]+", str(texto).strip().upper())
    partes = [p for p in partes if p]
    return "-".join(p.lstrip("0") or "0" if p.isdigit() else p for p in partes)


def normalizar_correo(texto: str) -> str:
    correo = str(texto).strip().lower()
    if correo and "@" not in correo:
        correo += "@utp.ac.pa"
    return correo


def b64(datos: bytes) -> str:
    return base64.b64encode(datos).decode()


def numero(valor):
    return valor if isinstance(valor, (int, float)) and not isinstance(valor, bool) else None


def redondear(valor, decimales=2):
    n = numero(valor)
    return None if n is None else round(n, decimales)


def texto(valor):
    return "" if valor is None else str(valor).strip()


def col(letras: str) -> int:
    return openpyxl.utils.column_index_from_string(letras)


def fecha_txt(valor):
    if isinstance(valor, (datetime, date)):
        return valor.strftime("%Y-%m-%d")
    return texto(valor)


# ------------------------------------------------------------- lectura Excel
def leer_libro():
    if not EXCEL.exists():
        sys.exit(f"No encuentro el Excel en {EXCEL}")
    libro = openpyxl.load_workbook(EXCEL, data_only=True)
    ficha = libro["Calculos"]
    if ficha.cell(FILA_INICIO, col("BH")).value is None:
        sys.exit("El Excel no tiene valores calculados. Ábrelo en Excel, guárdalo y vuelve a intentar.")
    return libro


def leer_configuracion(libro):
    conf = libro["Configuracion"]
    categorias = []  # (id, nombre, peso) en el orden de Configuracion D5:F16
    for fila in range(5, 17):
        cid, nombre, peso = (conf.cell(fila, c).value for c in (4, 5, 6))
        categorias.append((texto(cid), texto(nombre), numero(peso) or 0))
    return {
        "asignatura": texto(conf["B4"].value),
        "grupo": texto(conf["B5"].value),
        "semestre": texto(conf["B6"].value),
        "profesor": texto(conf["B7"].value),
        "categorias": categorias,
    }


def leer_actividades(libro, categorias):
    hoja = libro["Actividades"]
    nombres_cat = {cid: nombre for cid, nombre, _ in categorias}
    actividades = []
    for fila in range(9, 49):
        aid, nombre, cid, fecha, maximo, _peso = (hoja.cell(fila, c).value for c in range(1, 7))
        if not texto(nombre):
            continue
        actividades.append({
            "id": texto(aid),
            "nombre": texto(nombre),
            "cid": texto(cid),
            "categoria": nombres_cat.get(texto(cid), texto(cid)),
            "fecha": fecha_txt(fecha),
            "maximo": numero(maximo),
        })
    return actividades


def indexar_por_id(hoja):
    return {
        texto(hoja.cell(f, 1).value): f
        for f in range(FILA_INICIO, FILA_FIN + 1)
        if texto(hoja.cell(f, 1).value)
    }


def leer_csv(ruta, obligatorio=True):
    if not ruta.exists():
        if obligatorio:
            sys.exit(f"No encuentro {ruta}")
        return {}
    with open(ruta, newline="", encoding="utf-8-sig") as f:
        filas = list(csv.DictReader(f))
    return {normalizar_cedula(f["CEDULA"]): f for f in filas if texto(f.get("CEDULA"))}


# ------------------------------------------------------------- ficha alumno
def ficha_estudiante(libro, conf, actividades, est_id, filas, sem_csv):
    est = libro["Estudiantes"]
    calc = libro["Calculos"]
    notas = libro["Notas"]
    asis = libro["Asistencia"]
    fe, fc, fn, fa = (filas[h].get(est_id) for h in ("Estudiantes", "Calculos", "Notas", "Asistencia"))

    def c(hoja, fila, letras):
        return hoja.cell(fila, col(letras)).value if fila else None

    especial_txt = texto(c(est, fe, "G"))
    especial = None
    if especial_txt:
        letra, _, desc = especial_txt.partition("-")
        especial = {"letra": letra.strip(), "descripcion": desc.strip() or especial_txt}

    # Rendimiento por categoría (igual que la hoja Ficha).
    categorias = []
    for i, (cid, nombre, peso) in enumerate(conf["categorias"]):
        if not nombre or not peso:
            continue
        if cid == "ASIST.":
            puntos = numero(c(calc, fc, "BG"))
            pct = numero(c(asis, fa, "AX"))
            promedio = None if pct is None else pct * 100
        else:
            puntos = numero(calc.cell(fc, col("AU") + i).value) if fc else None
            promedio = numero(calc.cell(fc, col("DF") + i).value) if fc else None
        categorias.append({
            "nombre": nombre,
            "peso": peso,
            "puntos": redondear(puntos or 0),
            "posibles": round(peso * 100, 2),
            "promedio": redondear(promedio),
        })

    # Detalle de actividades (hoja Notas, fila 8 tiene los ID ACT###).
    col_por_act = {texto(notas.cell(8, k).value): k for k in range(3, notas.max_column + 1)}
    detalle = []
    nota_semestral_excel = None
    for act in actividades:
        valor = notas.cell(fn, col_por_act[act["id"]]).value if fn and act["id"] in col_por_act else None
        maximo = act["maximo"]
        if valor is None or texto(valor) == "":
            puntos, nota, estado = None, None, "Pendiente"
        elif texto(valor).upper() == "NE":
            puntos, nota, estado = "NE", 0, "No entregado"
        elif numero(valor) is not None and maximo and 0 <= valor <= maximo:
            puntos, nota, estado = redondear(valor), redondear(valor / maximo * 100), "Calificado"
        else:
            puntos, nota, estado = texto(valor), None, "En revisión"
        detalle.append({**{k: act[k] for k in ("nombre", "categoria", "fecha", "maximo")},
                        "puntos": puntos, "nota": nota, "estado": estado})
        if act["cid"] == "SEMEST.":
            nota_semestral_excel = nota

    # Registro de asistencia por sesión.
    registro = []
    for k in range(col("C"), col("AP") + 1):
        fecha = asis.cell(4, k).value
        if isinstance(fecha, (datetime, date)):
            registro.append([fecha_txt(fecha), texto(asis.cell(fa, k).value).upper() if fa else ""])

    # Desglose del semestral (dato adicional, no está en el Excel).
    semestral = None
    if sem_csv:
        partes = [{"nombre": n, "maximo": m, "puntos": numero(_num(sem_csv.get(f"PARTE{i}")))}
                  for i, (n, m) in enumerate(SEMESTRAL_PARTES, start=1)]
        taller = numero(_num(sem_csv.get("TALLER")))
        suma = sum(p["puntos"] or 0 for p in partes) + (taller or 0)
        semestral = {
            "partes": partes,
            "taller": {"puntos": taller, "maximo": TALLER_MAX},
            "total": round(min(100, suma), 2),
        }
        if nota_semestral_excel is not None and abs(semestral["total"] - nota_semestral_excel) > 0.01:
            AVISOS.append(f"Semestral no cuadra para {texto(c(est, fe, 'C'))}: desglose {semestral['total']}"
                          f" vs. Excel {nota_semestral_excel}")

    return {
        "nombre": texto(c(est, fe, "C")),
        "notaFinal": redondear(c(calc, fc, "BL")),
        "letraFinal": texto(c(calc, fc, "BO")),
        "notaAcademica": redondear(c(calc, fc, "BI")),
        "letraAcademica": texto(c(calc, fc, "BM")),
        "acumulado": redondear(c(calc, fc, "BH")),
        "estado": texto(c(calc, fc, "BP")),
        "pendientes": numero(c(calc, fc, "AT")) or 0,
        "letraEspecial": especial,
        "observacion": texto(c(est, fe, "E")),
        "asistencia": {
            "sesiones": numero(c(asis, fa, "AQ")),
            "presentes": numero(c(asis, fa, "AR")),
            "faltas": numero(c(asis, fa, "AS")),
            "tardanzas": numero(c(asis, fa, "AT")),
            "justificadas": numero(c(asis, fa, "AU")),
            "porcentaje": redondear(c(asis, fa, "AX"), 4),
            "ausencias": redondear(c(asis, fa, "AY"), 4),
            "registro": registro,
        },
        "categorias": categorias,
        "actividades": detalle,
        "semestral": semestral,
    }


def _num(valor):
    try:
        return float(str(valor).replace(",", ".")) if texto(valor) != "" else None
    except ValueError:
        return None


# ------------------------------------------------------------------ cifrado
def cifrar(ficha: dict, cedula: str, correo: str, sal: bytes):
    secreto = f"{normalizar_cedula(cedula)}|{normalizar_correo(correo)}".encode()
    bits = hashlib.pbkdf2_hmac("sha256", secreto, sal, ITERACIONES, dklen=64)
    clave, extra = bits[:32], bits[32:]
    ident = hashlib.sha256(extra).hexdigest()[:32]
    iv = os.urandom(12)
    datos = json.dumps(ficha, ensure_ascii=False, separators=(",", ":")).encode()
    return ident, {"iv": b64(iv), "datos": b64(AESGCM(clave).encrypt(iv, datos, None))}


# --------------------------------------------------------------------- main
def main():
    libro = leer_libro()
    conf = leer_configuracion(libro)
    actividades = leer_actividades(libro, conf["categorias"])
    filas = {h: indexar_por_id(libro[h]) for h in ("Estudiantes", "Calculos", "Notas", "Asistencia")}
    correos = leer_csv(CORREOS)
    semestral = leer_csv(SEMESTRAL, obligatorio=False)

    sal = os.urandom(16)
    registros, avisos = {}, AVISOS
    est = libro["Estudiantes"]
    for est_id, fila in filas["Estudiantes"].items():
        nombre, cedula = texto(est.cell(fila, 3).value), texto(est.cell(fila, 2).value)
        if not nombre:
            continue
        ced = normalizar_cedula(cedula)
        if ced not in correos:
            avisos.append(f"Sin correo: {nombre}")
            continue
        if semestral and ced not in semestral:
            avisos.append(f"Sin desglose de semestral: {nombre}")
        ficha = ficha_estudiante(libro, conf, actividades, est_id, filas, semestral.get(ced))
        ident, cifrado = cifrar(ficha, cedula, correos[ced]["EMAIL"], sal)
        registros[ident] = cifrado

    sobrantes = set(correos) - {normalizar_cedula(est.cell(f, 2).value) for f in filas["Estudiantes"].values()}
    avisos += [f"Cédula en correos.csv que no está en el Excel: {c}" for c in sorted(sobrantes)]

    salida = {
        "version": 1,
        "curso": {k: conf[k] for k in ("asignatura", "grupo", "semestre", "profesor")},
        "actualizado": datetime.now(timezone.utc).isoformat(timespec="minutes"),
        "kdf": {"algoritmo": "PBKDF2-SHA256", "iteraciones": ITERACIONES, "sal": b64(sal)},
        "registros": dict(sorted(registros.items())),
    }
    SALIDA.write_text(json.dumps(salida, ensure_ascii=False, indent=1) + "\n", encoding="utf-8")
    print(f"Listo: {len(registros)} fichas cifradas en {SALIDA.name}")
    for aviso in avisos:
        print("  Aviso:", aviso)


if __name__ == "__main__":
    main()
