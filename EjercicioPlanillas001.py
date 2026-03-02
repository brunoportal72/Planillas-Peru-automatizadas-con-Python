from pathlib import Path
import pandas as pd
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from datetime import date
from Function_5taCategoria import calcular_5ta_categoria
#Parametros fijos
UIT             = 5500
AFP_TASA        = 0.1161
ONP_TASA        = 0.13
ESSALUD_TASA    = 0.09
VACACIONES_TASA = 0.0833
CORTE           = date(2026, 1, 31)
CTS_SEM_INICIO  = date(2025, 11, 1)
CTS_SEM_FIN     = date(2026, 4, 30)
GRATI_INICIO    = date(2026, 1, 1)
GRATI_FIN       = date(2026, 6, 30)

BASE_DIR = Path(__file__).parent
INPUT = BASE_DIR.parent / "Planilla Enero.xlsx" #Acá está la base de datos para los errores de output e input
OUTPUT   = BASE_DIR / "Planilla_Enero_2026_02.xlsx"
#Colores a usar ya en todos me fijé la paleta NO MUEVAS NADA BRUNO NI UN CLIC ACÁ
NAVY  = "0B1F3A"
TEAL  = "0D6E6E"
GOLD  = "C9A84C"
GREEN = "1A6B4A"
WHITE = "FFFFFF"
LGRAY = "F2F5F8"
MGRAY = "E0E7EF"
RED   = "C0392B"

def borde():
    s = Side(style="thin", color="D0D7E2")
    return Border(left=s, right=s, top=s, bottom=s)

def celda(cell, valor, align="center", bold=False, fg=None,
          bg=None, size=10, fmt=None, italic=False):
    cell.value = valor
    cell.font  = Font(name="Arial", bold=bold, color=fg or "1C2B3A",
                      size=size, italic=italic)
    cell.alignment = Alignment(horizontal=align, vertical="center",
                               wrap_text=True)
    cell.border = borde()
    if bg:
        cell.fill = PatternFill(fill_type="solid", start_color=bg, end_color=bg)
    if fmt:
        cell.number_format = fmt

def calcular_cts(sueldo, fecha_ingreso):
    inicio = max(fecha_ingreso, CTS_SEM_INICIO)
    if inicio > CORTE:
        return 0.0
    dias  = (CORTE - inicio).days + 1
    total = (CTS_SEM_FIN - CTS_SEM_INICIO).days + 1
    return round(max((sueldo / 6) * (dias / total), 0), 2)

def calcular_grati(sueldo, fecha_ingreso):
    inicio = max(fecha_ingreso, GRATI_INICIO)
    if inicio > CORTE:
        return 0.0
    dias  = (CORTE - inicio).days + 1
    total = (GRATI_FIN - GRATI_INICIO).days + 1
    return round(max((sueldo / 6) * (dias / total), 0), 2)

df = pd.read_excel(INPUT, sheet_name="Trabajadores", header=1)
df["Nombre Completo"]  = (df["Nombre"] + " " + df["Apellido Paterno"] + " " + df["Apellido Materno"]) #Prueba 014
df["Fecha Ingreso DT"] = pd.to_datetime(df["Fecha Ingreso"], format="%d/%m/%Y", errors="coerce").dt.date #esté funcionó en la anterior. no lo muevas

rows = []
for _, w in df.iterrows():
    s       = float(w["Sueldo Bruto"])
    regimen = str(w["Régimen"]).strip().upper()
    fi      = w["Fecha Ingreso DT"]
    if pd.isna(fi):
        fi = CTS_SEM_INICIO

    pension      = round(s * (AFP_TASA if regimen == "AFP" else ONP_TASA), 2)
    quinta       = calcular_5ta_categoria(s)
    neto         = round(max(s - pension - quinta, 0), 2)
    essalud      = round(s * ESSALUD_TASA, 2)
    cts          = calcular_cts(s, fi)
    grati        = calcular_grati(s, fi)
    vac          = round(s * VACACIONES_TASA, 2)
    costo        = round(s + essalud + cts + grati + vac, 2)
    renta_bruta  = round(s * 14, 2)
    renta_neta   = round(max(renta_bruta - 7 * UIT, 0), 2)
    quinta_anual = round(quinta * 12, 2)

    rows.append({
        "ID": w["ID"], "Nombre Completo": w["Nombre Completo"],
        "Área": w["Área"], "Puesto": w["Puesto"], "Régimen": regimen,
        "Sueldo Bruto": s, "AFP/ONP": pension, "5ta Cat. Mensual": quinta,
        "Sueldo Neto": neto, "ESSALUD": essalud, "CTS": cts,
        "Gratificación": grati, "Vacaciones": vac, "Costo Total Emp": costo,
        "Renta Bruta Anual": renta_bruta, "Renta Neta Anual": renta_neta,
        "5ta Cat. Anual": quinta_anual,
    })

pl = pd.DataFrame(rows)
wb = openpyxl.Workbook()

COLS = [
    ("ID","center",10),("Nombre Completo","left",32),("Área","left",20),
    ("Puesto","left",28),("Régimen","center",10),("Sueldo Bruto","right",14),
    ("AFP/ONP","right",12),("5ta Cat. Mensual","right",14),("Sueldo Neto","right",14),
    ("ESSALUD","right",12),("CTS","right",12),("Gratificación","right",13),
    ("Vacaciones","right",12),("Costo Total Emp","right",15),
    ("Renta Bruta Anual","right",16),("Renta Neta Anual","right",15),
    ("5ta Cat. Anual","right",14),
]
NCOLS = len(COLS)
MONEY = {6,7,8,9,10,11,12,13,14,15,16,17}

ws1 = wb.active
ws1.title = "Resumen Planilla" #Título hoja 1
ws1.sheet_view.showGridLines = False

ws1.merge_cells(f"A1:{get_column_letter(NCOLS)}1")
t = ws1["A1"]
t.value = "EMPRESA DEMO S.A.C. — PLANILLA ENERO 2026"
t.font  = Font(name="Arial", bold=True, size=14, color=WHITE) 
t.fill  = PatternFill(fill_type="solid", start_color=NAVY, end_color=NAVY)
t.alignment = Alignment(horizontal="center", vertical="center")
ws1.row_dimensions[1].height = 30

ws1.row_dimensions[2].height = 32
for col,(h,_,w) in enumerate(COLS,1):
    celda(ws1.cell(2,col), h, align="center", bold=True, fg=WHITE, bg=TEAL, size=10)
    ws1.column_dimensions[get_column_letter(col)].width = w

ws1.row_dimensions[3].height = 18
for col in range(1, NCOLS+1):
    celda(ws1.cell(3,col), "" if col < 6 else "Cuenta PCGE",
          align="center", fg=GOLD, bg="132D4F", size=9, italic=True)

for ri,(_,row) in enumerate(pl.iterrows(),4):
    bg = LGRAY if ri%2==0 else WHITE
    ws1.row_dimensions[ri].height = 18
    for col,(hdr,align,_) in enumerate(COLS,1):
        val  = row[hdr]
        fmt  = "#,##0.00" if col in MONEY else None
        bold = False
        fg   = None
        if hdr == "Régimen":
            fg, bold = (GOLD,True) if val=="AFP" else (RED,True)
        elif hdr == "Sueldo Neto":
            fg, bold = "0B6E4F", True
        elif hdr == "Costo Total Emp":
            fg, bold = NAVY, True
        celda(ws1.cell(ri,col), val, align=align, bold=bold, fg=fg, bg=bg, fmt=fmt)

tot = len(pl)+4
ws1.row_dimensions[tot].height = 22
ws1.merge_cells(f"A{tot}:E{tot}")
celda(ws1.cell(tot,1), "TOTALES", align="center", bold=True, fg=WHITE, bg=NAVY, size=11)#Revisar si el tamaño está bien. Este es chiquito
for col in range(6, NCOLS+1):
    cl = get_column_letter(col)
    celda(ws1.cell(tot,col), f"=SUM({cl}4:{cl}{tot-1})",
          align="right", bold=True, fg=WHITE, bg=TEAL, fmt="#,##0.00")
ws1.freeze_panes = "A4"
#ACÁ TERMINA HOJA UNO. CUALQUIER PROBLEMA EN HOJA UNO FIJARSE ACÁ.

# acá empieza hoja 2
ws2 = wb.create_sheet("Boletas") #SON CIEN BOLETAS. hay margen de error pero fresh creo. Igual si una falla acá es
ws2.sheet_view.showGridLines = False
for col,w in zip([1,2,3,4],[22,28,18,14]):
    ws2.column_dimensions[get_column_letter(col)].width = w

cr = 1
for _,w in pl.iterrows():
    ws2.merge_cells(f"A{cr}:D{cr}")
    celda(ws2.cell(cr,1), "EMPRESA DEMO S.A.C. — BOLETA DE PAGO ENERO 2026",
          bold=True, fg=WHITE, bg=NAVY, size=11)
    ws2.row_dimensions[cr].height = 22
    cr += 1

    for col,(lbl,val) in enumerate([("ID",w["ID"]),("Nombre",w["Nombre Completo"]),
                                     ("Área",w["Área"]),("Puesto",w["Puesto"])],1):
        celda(ws2.cell(cr,col*2-1), lbl, bold=True, fg=WHITE, bg=TEAL, size=9)
        celda(ws2.cell(cr,col*2),   val, align="left", bg=LGRAY, size=9)
    ws2.row_dimensions[cr].height = 16
    cr += 1

    celda(ws2.cell(cr,1), "Régimen", bold=True, fg=WHITE, bg=TEAL, size=9)
    celda(ws2.cell(cr,2), w["Régimen"],
          bold=True, fg=GOLD if w["Régimen"]=="AFP" else RED, bg=LGRAY, size=9)
    ws2.row_dimensions[cr].height = 16
    cr += 1

    for col,h in enumerate(["Concepto","Monto","",""],1):
        celda(ws2.cell(cr,col), h, bold=True, fg=WHITE, bg=TEAL, size=9)
    ws2.row_dimensions[cr].height = 16
    cr += 1
# En teoría esto está perfecto, no deberían fallar los montos en ninguno
    qm = w["5ta Cat. Mensual"]
    conceptos = [
        ("(+) Sueldo Bruto",          w["Sueldo Bruto"],     False),
        (f"(-) {w['Régimen']}",       -w["AFP/ONP"],         False),
        ("(-) 5ta Categoría",         -qm,                   False),
        ("(=) SUELDO NETO",            w["Sueldo Neto"],      True),
        ("",None,False),
        ("COSTOS EMPLEADOR",None,True),
        ("    ESSALUD (9%)",           w["ESSALUD"],          False),
        ("    CTS (proporcional)",     w["CTS"],              False),
        ("    Gratificación (prop.)",  w["Gratificación"],    False),
        ("    Vacaciones (8.33%)",     w["Vacaciones"],       False),
        ("(=) COSTO TOTAL EMPLEADOR",  w["Costo Total Emp"],  True),
        ("",None,False),
        ("RENTA 5TA CATEGORÍA",None,True),
        ("    Renta Bruta Anual",      w["Renta Bruta Anual"],False),
        ("    Renta Neta Anual",       w["Renta Neta Anual"], False),
        ("    Retención Anual *",      w["5ta Cat. Anual"],   False),
        ("    Retención Mensual",      qm,                    False),
    ]

    for lbl,val,sub in conceptos:
        bg   = MGRAY if sub else WHITE
        bold = sub
        fg   = NAVY if sub else "1C2B3A"
        ws2.merge_cells(f"A{cr}:C{cr}")
        celda(ws2.cell(cr,1), lbl, align="left", bold=bold, fg=fg, bg=bg, size=9)
        c = ws2.cell(cr,4)
        if isinstance(val,(int,float)) and val != 0:
            celda(c, val, align="right", bold=bold, fg=fg, bg=bg, fmt="#,##0.00", size=9)
        else:
            celda(c, "", bg=bg)
        ws2.row_dimensions[cr].height = 15
        cr += 1
    cr += 2
# HOJA 3. hay q orar por la dos
ws3 = wb.create_sheet("Asientos PCGE")
ws3.sheet_view.showGridLines = False
for col,w in zip([1,2,3,4],[14,40,16,16]):
    ws3.column_dimensions[get_column_letter(col)].width = w

ws3.merge_cells("A1:D1")
t3 = ws3["A1"]
t3.value = "EMPRESA DEMO S.A.C. — ASIENTO CONTABLE PLANILLA ENERO 2026"
t3.font  = Font(name="Arial", bold=True, size=13, color=WHITE)
t3.fill  = PatternFill(fill_type="solid", start_color=NAVY, end_color=NAVY)
t3.alignment = Alignment(horizontal="center", vertical="center")
ws3.row_dimensions[1].height = 28

for col,h in enumerate(["Cuenta PCGE","Descripción","Debe","Haber"],1):
    celda(ws3.cell(2,col), h, bold=True, fg=WHITE, bg=TEAL)
ws3.row_dimensions[2].height = 22

tot = pl[["AFP/ONP","5ta Cat. Mensual","Sueldo Neto",
          "ESSALUD","CTS","Gratificación","Vacaciones","Sueldo Bruto"]].sum()
#si falla la suma en debe y haber es pq falló algo en hoja dos. fijarse uno por uno cada boleta. 
asientos = [
    ("Remuneraciones — sueldos brutos", tot["Sueldo Bruto"],      0),
    ("ESSALUD — aporte empleador",      tot["ESSALUD"],           0),
    ("CTS — provisión proporcional",    tot["CTS"],               0),
    ("Gratificaciones — provisión",     tot["Gratificación"],     0),
    ("Vacaciones — provisión",          tot["Vacaciones"],        0),
    ("AFP / ONP por pagar",             0, tot["AFP/ONP"]),
    ("5ta Categoría por pagar",         0, tot["5ta Cat. Mensual"]),
    ("ESSALUD por pagar",               0, tot["ESSALUD"]),
    ("CTS por pagar",                   0, tot["CTS"]),
    ("Gratificaciones por pagar",       0, tot["Gratificación"]),
    ("Remuneraciones por pagar — neto", 0, tot["Sueldo Neto"]),
    ("Vacaciones por pagar",            0, tot["Vacaciones"]),
]

for ri,(desc,debe,haber) in enumerate(asientos,3):
    bg = LGRAY if ri%2==0 else WHITE
    ws3.row_dimensions[ri].height = 18
    celda(ws3.cell(ri,1), "", bg=bg)
    celda(ws3.cell(ri,2), desc, align="left", bg=bg)
    if debe > 0:
        celda(ws3.cell(ri,3), debe,  align="right", bold=True, fg=GREEN, bg=bg, fmt="#,##0.00")
        celda(ws3.cell(ri,4), "",    bg=bg)
    else:
        celda(ws3.cell(ri,3), "",    bg=bg)
        celda(ws3.cell(ri,4), haber, align="right", bold=True, fg=RED,   bg=bg, fmt="#,##0.00")

vrow = len(asientos)+4
ws3.merge_cells(f"A{vrow}:B{vrow}")
celda(ws3.cell(vrow,1), "VERIFICACIÓN  Debe = Haber", bold=True, fg=WHITE, bg=NAVY)
celda(ws3.cell(vrow,3), f"=SUM(C3:C{vrow-1})", align="right", bold=True, fg=WHITE, bg=TEAL, fmt="#,##0.00")
celda(ws3.cell(vrow,4), f"=SUM(D3:D{vrow-1})", align="right", bold=True, fg=WHITE, bg=TEAL, fmt="#,##0.00")
ws3.row_dimensions[vrow].height = 22

wb.save(OUTPUT) #Se va a vs code como carpeta. Verificar ahí
print(f"Generado            : {OUTPUT}")
print(f"Trabajadores        : {len(pl)}")
print(f"Con 5ta cat. > 0    : {(pl['5ta Cat. Mensual'] > 0).sum()}")
print(f"Total neto a pagar  : S/ {pl['Sueldo Neto'].sum():,.2f}")
print(f"Total costo emp.    : S/ {pl['Costo Total Emp'].sum():,.2f}")
print(f"Total ESSALUD       : S/ {pl['ESSALUD'].sum():,.2f}")
print(f"Total CTS           : S/ {pl['CTS'].sum():,.2f}")