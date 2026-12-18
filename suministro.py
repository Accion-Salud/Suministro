"""Hoja de Administracion de Medicamentos (Suministro de Articulos) - generador por lotes.

Nucleo (datos, reglas, PDF). La ventana esta en app.py.
  python app.py          -> abrir la aplicacion
  python suministro.py   -> autoprueba
"""
import calendar
import datetime as dt
import sqlite3
import sys
from pathlib import Path

import openpyxl
from reportlab.lib.colors import Color
from reportlab.lib.pagesizes import landscape, letter
from reportlab.lib.styles import ParagraphStyle
from reportlab.platypus import (BaseDocTemplate, Frame, Image, NextPageTemplate,
                                PageTemplate, Paragraph, Table, TableStyle)

if getattr(sys, "frozen", False):  # .exe de PyInstaller: datos junto al .exe, imagenes dentro del paquete
    BASE, ASSETS = Path(sys.executable).resolve().parent, Path(sys._MEIPASS) / "assets"
else:
    BASE = Path(__file__).resolve().parent
    ASSETS = BASE / "assets"
DB = BASE / "suministro.db"
ENTRADA, SALIDA = BASE / "entrada", BASE / "salida"

SCHEMA = """
CREATE TABLE IF NOT EXISTS sede (
  id INTEGER PRIMARY KEY, nombre TEXT UNIQUE NOT NULL,
  direccion1 TEXT NOT NULL, direccion2 TEXT NOT NULL, telefono TEXT NOT NULL, email TEXT NOT NULL,
  logo TEXT NOT NULL, responsable TEXT NOT NULL, firma TEXT NOT NULL, convenio TEXT NOT NULL);
CREATE TABLE IF NOT EXISTS articulo (
  codigo TEXT PRIMARY KEY, nombre TEXT NOT NULL, dosis TEXT NOT NULL,
  medida TEXT NOT NULL, via TEXT NOT NULL DEFAULT 'Oral');
CREATE TABLE IF NOT EXISTS plantilla (id INTEGER PRIMARY KEY, nombre TEXT UNIQUE NOT NULL);
CREATE TABLE IF NOT EXISTS plantilla_linea (
  id INTEGER PRIMARY KEY, plantilla_id INTEGER NOT NULL REFERENCES plantilla(id),
  codigo TEXT NOT NULL REFERENCES articulo(codigo), cant INTEGER NOT NULL,
  dosis TEXT NOT NULL, medida TEXT NOT NULL, via TEXT NOT NULL, hora TEXT NOT NULL,
  obs TEXT NOT NULL, obs_casa TEXT NOT NULL);
CREATE TABLE IF NOT EXISTS generacion (
  id INTEGER PRIMARY KEY, lote TEXT NOT NULL, excel TEXT NOT NULL, sede TEXT NOT NULL,
  mes TEXT NOT NULL, documento TEXT NOT NULL, nombre TEXT NOT NULL, plantilla TEXT NOT NULL,
  no_ingreso TEXT NOT NULL, filas INTEGER NOT NULL, pdf TEXT NOT NULL);
CREATE TABLE IF NOT EXISTS paciente (documento TEXT PRIMARY KEY, nombre TEXT NOT NULL, no_ingreso INTEGER NOT NULL);
"""

SEDES = [
    ("MONTERIA", "CORDOBA - MONTERÍA - CARRERA 14 NRO 32- 43", "BARRIO LA CEIBA", "3336025534",
     "centrorehabilitacioncreas@gmail.com", "creas_logo.png", "ERBIS JUDITH DONADO MURLASCO",
     "monteria_firma.png", "HOSPITAL DIA ACCION SALUD 22892 SUBSIDIADO"),
    ("SAHAGUN", "CORDOBA - SAHAGÚN - CARRERA 12 #15-10", "BARRIO CENTRO", "3336025534",
     "citas@accionsalud.com.co", "accionsalud_logo.png", "LUISA FERNANDA SANCHEZ MIELES",
     "sahagun_firma.png", "HOSPITAL DIA ACCION SALUD 22892 SUBSIDIADO"),
    ("LORICA", "CORDOBA - LORICA - La esperanza Cr 26 17-19",
     "frente al hospital vicente de paul, al lado de sumo", "3336025534",
     "centrorehabilitacioncreas@gmail.com", "creas_logo.png", "ONAISIS PAYARES LAMBERTINO",
     "lorica_firma.png", "MUTUAL SER- INTEGRAL POR GRUPO DE RIESGO EN SALUD MENTAL- SUBSIDIADO 22130"),
]

# Catalogo sacado de los PDF de muestra en docs/format/.
ARTICULOS = [
    ("M00014", "FLUOXETINA 20 MG TABLETA", "20 mg", "Miligramos"),
    ("M00673", "LEVOMEPROMAZINA 25MG TABLETA", "25 mg", "Miligramos"),
    ("M01293", "CARBAMAZEPINA TABLETA 200 MG", "200 mg", "Miligramos"),
    ("M02548", "CLOZAPINA 100MG TABLETA", "100 mg", "Miligramos"),
    ("M02600", "ACIDO VALPROICO 250MG - FERBIN CAPSULA BLANDA", "250 mg", "Miligramos"),
    ("M03134", "CLONAZEPAM COQUAN GOTAS 2.5MG/ML (CTRL)", "3 Gotas", "Gotas"),
    ("M03356", "BIPERIDENO 2 MG TABLETAS", "2 mg", "Miligramos"),
    ("M03457", "CARBONATO DE LITIO 300MG TABLETA", "300 mg", "Miligramos"),
    ("M03605", "TRAZODONA 50 MG TABLETA - BUSSIÉ", "50 mg", "Miligramos"),
    ("M03931", "RISPERIDONA 1MG TABLETA (ZYRISP 1)", "1 mg", "Miligramos"),
    ("M04374", "QUETIAPINA 100 MG TABLETA - GENFAR", "100 mg", "Miligramos"),
    ("M04606", "SERTRALINA 50 MG TABLETAS RECUBIERTAS - GENFAR", "50 mg", "Miligramos"),
    ("M04640", "LEVOMEPROMAZINA GOTAS 4MG X 20 ML FCO - HUMAX", "7 Gotas", "Gotas"),
    ("M06052", "ESCITALOPRAM 10 MG TAB - HETERO", "10 mg", "Miligramos"),
    ("M06271", "CLOZAPINA 25MG TABLETA", "25 mg", "Miligramos"),
    ("M08149", "OLANZAPINA 10 MG TABLETA", "10 mg", "Miligramos"),
    ("M09400", "VALCOTE ER (DIVALPROATO SODICO 500MG) CAJ X 30 TABLETA", "500 mg", "Miligramos"),
    ("M11831", "RISPERIDONA 2MG TABLETA (ZYRISP 2)", "2 mg", "Miligramos"),
    ("M14045", "FLUVOXAMINA (R) TABLETA 100 MG", "100 mg", "Miligramos"),
    ("M17156", "OLANZAPINA 5 MG TABLETA", "5 mg", "Miligramos"),
    ("M17838", "QUETIAPINA 25MG TABLETA", "25 mg", "Miligramos"),
    ("M22316", "DIVALPROATO SODICO 250MG (VALCOTE) CAJ X 30 TABLETA", "250 mg", "Miligramos"),
    ("M22636", "ARIPIPRAZOL 15 MG TABLETA", "15 mg", "Miligramos"),
]


def conectar():
    con = sqlite3.connect(DB)
    con.row_factory = sqlite3.Row
    con.execute("PRAGMA foreign_keys = ON")
    con.executescript(SCHEMA)
    con.executemany("INSERT OR IGNORE INTO sede (nombre, direccion1, direccion2, telefono, email, logo,"
                    " responsable, firma, convenio) VALUES (?,?,?,?,?,?,?,?,?)", SEDES)
    con.executemany("INSERT OR IGNORE INTO articulo (codigo, nombre, dosis, medida) VALUES (?,?,?,?)", ARTICULOS)
    con.commit()
    return con


# ---------- festivos Colombia (Ley 51 de 1983 / Ley Emiliani) ----------
def pascua(y):
    a, b, c = y % 19, y // 100, y % 100
    d, e = b // 4, b % 4
    g = (8 * b + 13) // 25
    h = (19 * a + b - d - g + 15) % 30
    i, k = c // 4, c % 4
    l = (32 + 2 * e + 2 * i - h - k) % 7
    m = (a + 11 * h + 19 * l) // 433
    mes = (h + l - 7 * m + 90) // 25
    return dt.date(y, mes, (h + l - 7 * m + 33 * mes + 19) % 32)


def festivos(y):
    lunes = lambda d: d + dt.timedelta(days=(7 - d.weekday()) % 7)
    p, D = pascua(y), dt.date
    fijos = [D(y, 1, 1), D(y, 5, 1), D(y, 7, 20), D(y, 8, 7), D(y, 12, 8), D(y, 12, 25),
             p - dt.timedelta(3), p - dt.timedelta(2)]
    movibles = [D(y, 1, 6), D(y, 3, 19), D(y, 6, 29), D(y, 8, 15), D(y, 10, 12), D(y, 11, 1), D(y, 11, 11),
                p + dt.timedelta(39), p + dt.timedelta(60), p + dt.timedelta(68)]
    return set(fijos) | {lunes(d) for d in movibles}


def en_casa(d):
    return d.weekday() >= 5 or d in festivos(d.year)


# ---------- Excel ----------
def leer_excel(ruta):
    ws = openpyxl.load_workbook(ruta).worksheets[0]
    enc = {str(c.value).strip().upper(): c.column - 1 for c in ws[1] if c.value}
    col = lambda *nombres: next(enc[k] for k in enc if any(k.startswith(n) for n in nombres))
    i_ti, i_doc = col("TI"), col("DOCUMENTO")
    i_nom = [col("1 NOMBRE"), col("2 NOMBRE"), col("1 APELLIDO"), col("2 AP")]
    i_ing, i_egr, i_reg = col("FECHA INGRESO"), col("FECHA EGRESO"), col("REGIMEN")
    pacientes = []
    for fila in ws.iter_rows(min_row=2):
        doc = fila[i_doc].value
        if doc is None:
            continue
        pacientes.append({
            "ti": (fila[i_ti].value or "CC").strip(),
            "documento": str(doc).strip(),
            "nombre": " ".join(str(fila[i].value).strip() for i in i_nom if fila[i].value),
            "ingreso": fila[i_ing].value if isinstance(fila[i_ing].value, dt.datetime) else None,
            "egreso": fila[i_egr].value if isinstance(fila[i_egr].value, dt.datetime) else None,
            "regimen": str(fila[i_reg].value or "").strip().title(),
        })
    return pacientes


# ---------- filas ----------
def hora_12(h):
    return dt.datetime.strptime(h, "%H:%M:%S").strftime("%I:%M %p").lstrip("0")


def dias_del_mes(mes, ingreso=None, egreso=None, desde=1, hasta=31):
    """Dias del mes entre el dia desde y el dia hasta (31 = fin de mes), recortados por ingreso/egreso."""
    y, m = map(int, mes.split("-"))
    ini, fin = dt.date(y, m, desde), dt.date(y, m, min(hasta, calendar.monthrange(y, m)[1]))
    if ingreso:
        ini = max(ini, ingreso.date())
    if egreso:
        fin = min(fin, egreso.date())
    return [ini + dt.timedelta(n) for n in range((fin - ini).days + 1)]


def filas_paciente(lineas, dias):
    filas = []
    for ln in sorted(lineas, key=lambda l: (l["nombre"], l["hora"])):
        for d in dias:
            obs = ln["obs_casa"] if en_casa(d) else ln["obs"]
            filas.append(["Hospitalización", ln["codigo"], ln["nombre"], str(ln["cant"]), ln["dosis"],
                          ln["medida"], ln["via"], "Administrar", d.strftime("%d/%m/%Y"), ln["hora"], obs])
    return filas


# ---------- PDF ----------
GRIS = Color(0.827, 0.827, 0.827)
ANCHOS = [62.1, 51.5, 70.9, 36.7, 36.8, 51.9, 49.1, 52.4, 55.9, 64.5, 86.3, 85.1, 76.9]
TITULOS = ["AMBITO", "CODIGO", "ARTICULO", "CANT.", "DOSIS", "MEDIDA", "VIA", "GESTION", "FECHA",
           "HORA", "RESPONSABLE", "OBSERVACIÓN", "FIRMA"]
P_C = ParagraphStyle("c", fontName="Helvetica", fontSize=7, leading=8.3, alignment=1)
P_L = ParagraphStyle("l", parent=P_C, alignment=0)
P_H = ParagraphStyle("h", parent=P_C, fontName="Helvetica-Bold", fontSize=8)


def cabecera(sede, pac, enc):
    def dibujar(c, doc):
        W, H = landscape(letter)
        y = lambda top: H - top
        c.drawImage(str(ASSETS / sede["logo"]), 16, y(64), width=117, height=53,
                    preserveAspectRatio=True, anchor="nw", mask="auto")
        c.setFont("Helvetica-Bold", 10)
        c.drawCentredString(257, y(23), "ACCION SALUD PARA TODOS IPS")
        c.setFont("Helvetica", 8)
        c.drawCentredString(257, y(32), "Nit: 900966241-9")
        c.drawCentredString(257, y(47), f"Direccion: {sede['direccion1']}")
        c.drawCentredString(257, y(56), sede["direccion2"])
        c.drawCentredString(257, y(73), f"Tel: {sede['telefono']} Email:{sede['email']}")
        c.setFont("Helvetica-Bold", 18)
        c.drawCentredString(465, y(38), "Suministro de")
        c.drawCentredString(465, y(58), "Articulos")
        c.setFont("Helvetica-Bold", 10)
        c.drawCentredString(271, y(93), "HOJA DE ADMINISTRACION DE MEDICAMENTOS")
        c.setDash(7, 4)
        c.line(16.4, y(102), 525.3, y(102))
        c.line(16.4, y(160), 525.3, y(160))
        c.setDash()
        c.setFont("Helvetica-Bold", 8)
        c.drawString(18.4, y(111), "DATOS DEL PACIENTE")
        c.drawString(18.4, y(126), f"{pac['ti']} {pac['documento']}")
        c.drawString(141, y(126), pac["nombre"])
        c.drawString(423.4, y(126), f"Regimen: {pac['regimen']}")
        c.drawString(18.4, y(140), f"No. Ingreso: {enc['no_ingreso']}")
        c.drawString(143, y(140), f"Fecha Ingreso {enc['fecha']}")
        c.drawString(276.6, y(140), f"Hora: {enc['hora']}")
        egreso = pac["egreso"].strftime("%d/%m/%Y") if pac["egreso"] else ""
        c.drawString(349.4, y(140), f"Fecha Egreso: {egreso}")
        c.drawString(18.4, y(153), f"Convenio: {enc['convenio']}")
    return dibujar


def generar_pdf(ruta, sede, pac, enc, filas):
    W, H = landscape(letter)
    doc = BaseDocTemplate(str(ruta), pagesize=(W, H), leftMargin=7.75, rightMargin=4, topMargin=0, bottomMargin=8,
                          title=f"Suministro de Articulos {pac['documento']}")
    ancho = sum(ANCHOS)
    doc.addPageTemplates([
        PageTemplate("primera", [Frame(7.75, 8, ancho, H - 165 - 8, 0, 0, 0, 0)], onPage=cabecera(sede, pac, enc)),
        PageTemplate("resto", [Frame(7.75, 8, ancho, H - 16, 0, 0, 0, 0)]),
    ])
    firma = ASSETS / sede["firma"]
    datos = [[Paragraph(t, P_H) for t in TITULOS]]
    for f in filas:
        celdas = [Paragraph(v, P_C) for v in f[:10]] + [Paragraph(sede["responsable"], P_C), Paragraph(f[10], P_L)]
        datos.append(celdas + [Image(str(firma), width=72, height=34, kind="proportional")])
    t = Table(datos, colWidths=ANCHOS, repeatRows=0)
    t.setStyle(TableStyle([
        ("GRID", (0, 0), (-1, 0), 0.75, GRIS),
        ("GRID", (0, 1), (-2, -1), 0.75, GRIS),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("LEFTPADDING", (0, 0), (-1, -1), 2), ("RIGHTPADDING", (0, 0), (-1, -1), 2),
        ("TOPPADDING", (0, 0), (-1, -1), 1), ("BOTTOMPADDING", (0, 0), (-1, -1), 1),
    ]))
    doc.build([NextPageTemplate("resto"), t])


# ---------- operaciones (las usa app.py) ----------
def lineas_de(con, plantilla_id):
    return con.execute("SELECT pl.*, a.nombre FROM plantilla_linea pl JOIN articulo a USING (codigo)"
                       " WHERE plantilla_id = ? ORDER BY pl.id", (plantilla_id,)).fetchall()


def obs_defecto(nombre, via, hora):
    h12 = hora_12(hora)
    return (f"SE ADMINISTRA {nombre} VIA {via.upper()} HORA: {h12}",
            f"PACIENTE SE ADMINISTRA DESDE SU CASA {nombre} VIA {via.upper()} HORA: {h12}")


def guardar_plantilla(con, nombre, lineas):
    """lineas: tuplas (codigo, cant, dosis, medida, via, hora HH:MM:SS, obs, obs_casa)."""
    pid = con.execute("INSERT INTO plantilla (nombre) VALUES (?)", (nombre,)).lastrowid
    con.executemany("INSERT INTO plantilla_linea (plantilla_id, codigo, cant, dosis, medida, via, hora, obs,"
                    " obs_casa) VALUES (?,?,?,?,?,?,?,?,?)", [(pid, *l) for l in lineas])
    con.commit()


def nombre_pdf(documento, sufijo=""):
    """sufijo '' = mes completo; '_01-15' = periodo, para no pisar el PDF de otro periodo del mismo mes."""
    return f"{documento}{sufijo}.pdf"


def generar_paciente(con, *, lote, excel, sede, mes, pac, plantilla, enc, no_ingreso, sufijo=""):
    """Hace el PDF de un paciente y lo registra en el historial. Devuelve la ruta."""
    filas = filas_paciente(lineas_de(con, plantilla["id"]), pac["dias"])
    carpeta = SALIDA / sede["nombre"] / mes
    carpeta.mkdir(parents=True, exist_ok=True)
    ruta = carpeta / nombre_pdf(pac["documento"], sufijo)
    fecha = (pac["ingreso"] or dt.datetime.now()).strftime("%d/%m/%Y")
    generar_pdf(ruta, sede, pac, {**enc, "fecha": fecha, "no_ingreso": no_ingreso}, filas)
    con.execute("INSERT INTO generacion (lote, excel, sede, mes, documento, nombre, plantilla, no_ingreso,"
                " filas, pdf) VALUES (?,?,?,?,?,?,?,?,?,?)",
                (lote, excel, sede["nombre"], mes + sufijo.replace("_", " "), pac["documento"], pac["nombre"], plantilla["nombre"],
                 str(no_ingreso), len(filas), str(ruta.relative_to(BASE))))
    con.execute("INSERT OR REPLACE INTO paciente (documento, nombre, no_ingreso) VALUES (?,?,?)",
                (pac["documento"], pac["nombre"], no_ingreso))
    con.commit()
    return ruta


def autotest():
    f26 = sorted(festivos(2026))
    assert f26 == [dt.date(2026, m, d) for m, d in [(1, 1), (1, 12), (3, 23), (4, 2), (4, 3), (5, 1), (5, 18), (6, 8),
                   (6, 15), (6, 29), (7, 20), (8, 7), (8, 17), (10, 12), (11, 2), (11, 16), (12, 8), (12, 25)]], f26
    assert en_casa(dt.date(2026, 11, 1)) and en_casa(dt.date(2026, 11, 2)) and not en_casa(dt.date(2026, 11, 3))
    assert len(dias_del_mes("2026-11")) == 30
    assert dias_del_mes("2026-11", egreso=dt.datetime(2026, 10, 23)) == []
    assert dias_del_mes("2026-11", ingreso=dt.datetime(2026, 11, 25))[0] == dt.date(2026, 11, 25)
    p = dias_del_mes("2026-11", desde=10, hasta=15)
    assert (p[0], p[-1], len(p)) == (dt.date(2026, 11, 10), dt.date(2026, 11, 15), 6)
    assert len(dias_del_mes("2026-11", desde=16)) == 15
    assert dias_del_mes("2026-11", egreso=dt.datetime(2026, 11, 5), desde=10) == []
    ln = {"codigo": "M1", "nombre": "X", "cant": 1, "dosis": "1 mg", "medida": "Miligramos", "via": "Oral",
          "hora": "20:00:00", "obs": "clinica", "obs_casa": "casa"}
    filas = filas_paciente([ln], dias_del_mes("2026-11", ingreso=dt.datetime(2026, 11, 6))[:3])
    assert [f[10] for f in filas] == ["clinica", "casa", "casa"]  # viernes 6, sábado 7, domingo 8 and hora_12("20:00:00") == "8:00 PM"
    print("autotest OK")


if __name__ == "__main__":
    autotest()
