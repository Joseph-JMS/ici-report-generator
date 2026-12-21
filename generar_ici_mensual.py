import os
import re
import pymupdf
import pandas as pd
import openpyxl
from openpyxl.styles import Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.drawing.image import Image as XLImage
from openpyxl.drawing.spreadsheet_drawing import OneCellAnchor, AnchorMarker
from openpyxl.drawing.xdr import XDRPositiveSize2D
from openpyxl.utils.units import pixels_to_EMU

# ==============================================================================
# CONFIGURACIÓN DE LOGOS (coloca los nombres exactos de tus archivos en la carpeta)
# ==============================================================================
LOGO_MINSA = "logo_minsa.png"  # Logo izquierdo (PERÚ | Ministerio de Salud)
LOGO_SISMED = "logo_sismed.png"  # Logo derecho (SISMED)


def insertar_imagen_centrada(ws, ruta_img, col_idx_0based, row_idx_0based, max_w_px, max_h_px, offset_x_px=0,
                             offset_y_px=0):
    img = XLImage(ruta_img)
    ratio = min(max_w_px / img.width, max_h_px / img.height)
    w_px = int(img.width * ratio)
    h_px = int(img.height * ratio)
    img.width = w_px
    img.height = h_px

    marker = AnchorMarker(
        col=col_idx_0based,
        colOff=pixels_to_EMU(offset_x_px),
        row=row_idx_0based,
        rowOff=pixels_to_EMU(offset_y_px),
    )
    size = XDRPositiveSize2D(pixels_to_EMU(w_px), pixels_to_EMU(h_px))
    img.anchor = OneCellAnchor(_from=marker, ext=size)
    ws.add_image(img)


# 1. Cargar diccionario SISMED -> SIGA desde tu Excel
df_eq = pd.read_excel("equivalencias.xlsx", sheet_name=0, usecols=[0, 1], dtype=str)
df_eq.columns = ["codigo_med", "descripcion_siga_med"]
df_eq = df_eq.dropna(subset=["codigo_med"])
df_eq["codigo_med"] = df_eq["codigo_med"].str.strip().str.zfill(5)
df_eq["descripcion_siga_med"] = df_eq["descripcion_siga_med"].fillna("").astype(str).str.strip()
diccionario_siga = dict(zip(df_eq["codigo_med"], df_eq["descripcion_siga_med"]))

doc = pymupdf.open("ici_original.pdf")

# Extraer fecha y hora exactas impresas en el pie de página del PDF original
fecha_hora_pdf = "08/12/2026  10:03PM"
texto_pag_1 = doc[0].get_text("text")
match_fecha = re.search(r"Fecha\s+(\d{2}/\d{2}/\d{4})\s+(\d{1,2}:\d{2}\s*(?:AM|PM|am|pm)?)", texto_pag_1)
if match_fecha:
    fecha_hora_pdf = f"{match_fecha.group(1)}  {match_fecha.group(2).strip()}"

# 2. Intervalos exactos (Y_min, Y_max) en Rot=90
LIMITES_COLUMNAS_Y = [
    ("ITEM", 811.5, 835.0),  # Col 0 (A): N° ítem
    ("A_COD", 787.5, 811.5),  # Col 1 (B): CODIGO (A)
    ("B_DESC", 700.5, 787.5),  # Col 2 (C): DESCRIPCION (B)
    ("C_UNID", 674.5, 700.5),  # Col 3 (D): UNIDAD (C)
    ("D_PREC", 641.5, 674.5),  # Col 4 (E): PRECIO (D)
    ("E_SANT", 602.5, 641.5),  # Col 5 (F): SALDO MES ANTERIOR (E)
    ("F_INGR", 566.5, 602.5),  # Col 6 (G): INGRESOS (F)
    ("G_VENT", 530.0, 566.5),  # Col 7 (H): VENTAS (G)
    ("H_SIS", 492.0, 530.0),  # Col 8 (I): SIS (H)
    ("I_INTV", 456.0, 492.0),  # Col 9 (J): INTERV. SANITAR. (I)
    ("J_FPER", 428.0, 456.0),  # Col 10 (K): F. PERDIDA (J)
    ("K_DEFN", 402.0, 428.0),  # Col 11 (L): DEFENSA NACIONAL (K)
    ("L_EXON", 362.0, 402.0),  # Col 12 (M): EXONERACION (L)
    ("M_SOAT", 347.0, 362.0),  # Col 13 (N): SOAT (M)
    ("N_CRED", 313.0, 347.0),  # Col 14 (O): CREDITO HOSP. (N)
    ("O_OTRC", 277.0, 313.0),  # Col 15 (P): OTROS CONVEN. (O)
    ("P_DEVO", 247.0, 277.0),  # Col 16 (Q): DEVOLUCION (P)
    ("Q_VENC", 217.0, 247.0),  # Col 17 (R): VENCIDOS (Q)
    ("R_MERM", 188.0, 217.0),  # Col 18 (S): MERMA (R)
    ("OTR_SAL", 137.0, 188.0),  # Col 19 (T): OTR. SAL
    ("S_TOTS", 109.0, 137.0),  # Col 20 (U): TOTAL SALIDAS (S)
    ("T_SFIN", 79.0, 109.0),  # Col 21 (V): SALDO FIN. DISPONIBLE (T)
    ("U_FEXP", 49.0, 79.0),  # Col 22 (W): FECHA DE EXPIRAC. (U)
    ("V_REQU", 0.0, 49.0),  # Col 23 (X): REQUERIMIENTO MES SGTE. (V)
]


def ubicar_columna(y_centro):
    for idx, (_, y_min, y_max) in enumerate(LIMITES_COLUMNAS_Y):
        if y_min <= y_centro < y_max:
            return idx
    return -1


# 3. Extraer automáticamente los 15 montos del cuadro resumen de la última página
resumen_valores = {
    "Saldo Ant.": "13,972,488.74",
    "Ingresos": "1,991,343.49",
    "Ventas": "68,264.21",
    "S.I.S.": "2,038,357.22",
    "Intv.Sanit.": "1,576,357.06",
    "Fac.Pérdida": "0.00",
    "Def.Nac.": "0.00",
    "Exon.": "261.09",
    "SOAT": "28,036.84",
    "Cred. Hosp.": "256.46",
    "Otr.Conv.": "5,151.24",
    "Vencim.": "90,586.96",
    "Merma": "0.00",
    "Otras Sal.": "77,258.87",
    "Stk Total": "12,282,635.65",
}

palabras_ultima = doc[-1].get_text("words")
palabras_firma = [w for w in palabras_ultima if "FIRMA" in w[4].strip()]
if palabras_firma:
    x_firma = palabras_firma[0][0]
    montos_pie = [
        w for w in palabras_ultima
        if w[0] > x_firma + 10 and "." in w[4] and any(c.isdigit() for c in w[4])
    ]
    if len(montos_pie) >= 15:
        x_medio = (min(w[0] for w in montos_pie) + max(w[0] for w in montos_pie)) / 2
        f1_w = sorted([w for w in montos_pie if w[0] < x_medio], key=lambda w: -w[1])
        f2_w = sorted([w for w in montos_pie if w[0] >= x_medio], key=lambda w: -w[1])
        claves_f1 = ["Saldo Ant.", "Ingresos", "Ventas", "S.I.S.", "Intv.Sanit.", "Fac.Pérdida", "Def.Nac."]
        claves_f2 = ["Exon.", "SOAT", "Cred. Hosp.", "Otr.Conv.", "Vencim.", "Merma", "Otras Sal.", "Stk Total"]
        if len(f1_w) == 7:
            for k, w in zip(claves_f1, f1_w):
                resumen_valores[k] = w[4].strip()
        if len(f2_w) == 8:
            for k, w in zip(claves_f2, f2_w):
                resumen_valores[k] = w[4].strip()

def_nac_es_cero = (resumen_valores.get("Def.Nac.", "").replace(",", "") in ("0.00", "0", ""))
merma_es_cero = (resumen_valores.get("Merma", "").replace(",", "") in ("0.00", "0", ""))

# 4. Extraer las 1,420 filas exactas y Nro. Recetas
filas_medicamentos = []
fila_recetas = [""] * 24
sin_equivalencia = set()

for num_pag, pagina in enumerate(doc):
    palabras = pagina.get_text("words")

    if num_pag == 0:
        for w in palabras:
            if w[4].strip() == "Recetas":
                x_recetas = w[0]
                palabras_rec = [pw for pw in palabras if abs(pw[0] - x_recetas) <= 3.5]
                palabras_rec.sort(key=lambda pw: -pw[1])
                nums_rec = [pw[4].strip() for pw in palabras_rec if pw[4].strip().isdigit()]
                if len(nums_rec) == 6:
                    fila_recetas[7] = nums_rec[0]  # VENTAS
                    fila_recetas[8] = nums_rec[1]  # SIS
                    fila_recetas[9] = nums_rec[2]  # INTERV. SANITAR.
                    fila_recetas[13] = nums_rec[3]  # SOAT
                    fila_recetas[14] = nums_rec[4]  # CREDITO HOSP.
                    fila_recetas[15] = nums_rec[5]  # OTROS CONVEN.
                else:
                    for pw in palabras_rec:
                        y_ref = pw[1] + 2.0 if (pw[3] - pw[1]) > 4 else (pw[1] + pw[3]) / 2
                        col_idx = ubicar_columna(y_ref)
                        if col_idx >= 7:
                            fila_recetas[col_idx] = (fila_recetas[col_idx] + " " + pw[4].strip()).strip()
                break

    filas_x = []
    for w in palabras:
        txt = w[4].strip()
        x0, y0, x1, y1 = w[0], w[1], w[2], w[3]
        if x0 > 160 and ubicar_columna((y0 + y1) / 2) == 1 and txt.isdigit() and len(txt) == 5:
            filas_x.append((x0, txt))

    filas_x.sort(key=lambda item: item[0])

    for x_fila, cod_sismed in filas_x:
        registro = [""] * 24
        palabras_fila = [w for w in palabras if abs(w[0] - x_fila) <= 3.5]
        palabras_fila.sort(key=lambda w: -w[1])

        for w in palabras_fila:
            y_centro = (w[1] + w[3]) / 2
            if y_centro < 675:
                y_ref = w[1] + min(2.2, (w[3] - w[1]) * 0.35)
            else:
                y_ref = y_centro

            col_idx = ubicar_columna(y_ref)
            if col_idx != -1:
                registro[col_idx] = (registro[col_idx] + " " + w[4].strip()).strip()

        if def_nac_es_cero and registro[11] and not registro[12]:
            registro[12], registro[11] = registro[11], ""

        if merma_es_cero and registro[18] and not registro[19]:
            registro[19], registro[18] = registro[18], ""

        if "/" in registro[23] and not registro[22]:
            registro[22], registro[23] = registro[23], ""

        registro[0] = str(len(filas_medicamentos) + 1)
        registro[1] = cod_sismed
        if cod_sismed in diccionario_siga:
            registro[2] = diccionario_siga[cod_sismed]
        else:
            sin_equivalencia.add(cod_sismed)

        filas_medicamentos.append(registro)

doc.close()

# Auditoría de seguridad
celdas_con_espacio = []
for idx_f, med in enumerate(filas_medicamentos, start=1):
    for idx_c in range(4, 24):
        if " " in med[idx_c]:
            celdas_con_espacio.append((idx_f, med[1], idx_c, med[idx_c]))

# 5. Construir el libro de Excel con las 24 columnas exactas (A..X) y logos institucionales
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "ICI_SIGA"

f_titulo = Font(name="Arial", size=9, bold=True)
f_subtitulo = Font(name="Arial", size=8, bold=True)
f_meta_lbl = Font(name="Arial", size=7, bold=True)
f_meta_val = Font(name="Arial", size=7, bold=False)
f_th = Font(name="Arial", size=6, bold=False)  # Encabezados generales sin negrita
f_th_bold = Font(name="Arial", size=6, bold=True)  # Solo SALIDAS DE MEDICAMENTOS, CONSUMOS y OTRAS SALIDAS
f_dato = Font(name="Arial", size=6.5, bold=False)
f_dato_bold = Font(name="Arial", size=6.5, bold=True)
f_firma = Font(name="Arial", size=6.5, bold=True)
f_res_val = Font(name="Arial", size=7.5, bold=False)
f_res_total = Font(name="Arial", size=8, bold=True)

borde_fino = Side(border_style="thin", color="000000")
borde_medio = Side(border_style="medium", color="000000")
borde_doble = Side(border_style="double", color="000000")


def obtener_borde_celda(col_idx, top=borde_fino, bottom=borde_fino):
    b_izq = borde_doble if col_idx in (8, 22) else borde_fino
    b_der = borde_doble if col_idx in (7, 21) else borde_fino
    return Border(left=b_izq, right=b_der, top=top, bottom=bottom)


grid_cell = Border(left=borde_fino, right=borde_fino, top=borde_fino, bottom=borde_fino)

# Ajustar alturas de las filas superiores (incluyendo fila 5 de separación debajo de Noviembre 2026)
ws.row_dimensions[1].height = 17
ws.row_dimensions[2].height = 17
ws.row_dimensions[3].height = 20
ws.row_dimensions[4].height = 15
ws.row_dimensions[5].height = 6

# Logo MINSA: alineado exactamente al borde izquierdo de la columna B (donde empieza CODIGO)
ws.merge_cells("B1:C4")
if os.path.exists(LOGO_MINSA):
    insertar_imagen_centrada(
        ws,
        LOGO_MINSA,
        col_idx_0based=1,  # Columna B (recta exacta del comienzo de CODIGO)
        row_idx_0based=0,  # Fila 1
        max_w_px=245,
        max_h_px=58,
        offset_x_px=0,
        offset_y_px=14
    )
else:
    ws["B1"] = "PERÚ | Ministerio de Salud"
    ws["B1"].font = f_subtitulo
    ws["B1"].alignment = Alignment(horizontal="center", vertical="center")
    print(f"Aviso: No se encontró '{LOGO_MINSA}' en la carpeta; se usó texto de respaldo.")

# Cuadro RED / MICRORED / ESTABLECIMIENTO (columnas E a P)
ws.merge_cells("E1:F1")
ws["E1"] = "RED"
ws.merge_cells("G1:P1")
ws["G1"] = "NO PERTENECE A NINGUNA RED"

ws.merge_cells("E2:F2")
ws["E2"] = "MICRORED"
ws.merge_cells("G2:P2")
ws["G2"] = "NO PERTENECE A NINGUNA MICRORED"

ws.merge_cells("E3:F3")
ws["E3"] = "ESTABLECIMIENTO"
ws.merge_cells("G3:P3")
ws["G3"] = "[01232F01] HOSP. GOYENECHE"

for r in range(1, 4):
    ws[f"E{r}"].font = f_meta_lbl
    ws[f"E{r}"].alignment = Alignment(vertical="center")
    ws[f"G{r}"].font = f_meta_val
    ws[f"G{r}"].alignment = Alignment(vertical="center")
    for c in range(5, 17):
        ws.cell(row=r, column=c).border = grid_cell

# Logo SISMED: centrado sobre el bloque U1:X2
if os.path.exists(LOGO_SISMED):
    insertar_imagen_centrada(
        ws,
        LOGO_SISMED,
        col_idx_0based=20,  # Columna U
        row_idx_0based=0,  # Fila 1
        max_w_px=195,
        max_h_px=42,
        offset_x_px=58,
        offset_y_px=2
    )
else:
    print(f"Aviso: No se encontró '{LOGO_SISMED}' en la carpeta.")

ws.merge_cells("U3:X3")
ws["U3"] = "INFORME DE CONSUMO INTEGRADO\nICI - SISMED"
ws["U3"].font = f_subtitulo
ws["U3"].alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

ws.merge_cells("U4:X4")
ws["U4"] = "Noviembre 2026"
ws["U4"].font = f_meta_val
ws["U4"].alignment = Alignment(horizontal="center", vertical="center")
for c in range(21, 25):
    ws.cell(row=4, column=c).border = grid_cell

# Encabezado de la tabla (Filas 6 a 9, dejando fila 5 como separación) -> A..X (24 columnas)
ws.merge_cells("B6:D6")
ws["B6"] = "PRODUCTO FARMACEUTICO"

ws.merge_cells("E6:E8")
ws["E6"] = "PRECIO\nOPERAC"

ws.merge_cells("F6:F8")
ws["F6"] = "SALDO\nMES\nANTERIOR"

ws.merge_cells("G6:G8")
ws["G6"] = "INGRE\nSOS"

ws.merge_cells("H6:U6")
ws["H6"] = "SALIDAS DE MEDICAMENTOS"

ws.merge_cells("H7:P7")
ws["H7"] = "CONSUMOS"

ws.merge_cells("Q7:T7")
ws["Q7"] = "OTRAS SALIDAS"

ws.merge_cells("U7:U8")
ws["U7"] = "TOTAL\nSALIDAS\nSUM(G..Q)"

ws.merge_cells("V6:V8")
ws["V6"] = "SALDO FIN.\nDISPONIBLE\n\n(E+F)-R"

ws.merge_cells("W6:W8")
ws["W6"] = "FECHA DE\nEXPIRAC.\nMAS\nPROXIMA"

ws.merge_cells("X6:X8")
ws["X6"] = "REQUE-\nRIMIENTO\nMES\nSGTE."

ws.merge_cells("B7:B8")
ws["B7"] = "CODIGO"
ws.merge_cells("C7:C8")
ws["C7"] = "DESCRIPCION"
ws.merge_cells("D7:D8")
ws["D7"] = "UNIDAD\nCONSU\nMO"

sub_cols = {
    "H8": "VENTAS", "I8": "SIS", "J8": "INTERV.\nSANITAR.", "K8": "F. PERDIDA\n(I. Zoonosis)",
    "L8": "DEFENSA\nNACIONAL", "M8": "EXONERA\nCION", "N8": "SOAT", "O8": "CREDITO\nHOSP.",
    "P8": "OTROS\nCONVEN.", "Q8": "DEVOLU\nCION", "R8": "VENCIDOS", "S8": "MERMA",
    "T8": "OTR.\nSAL"
}
for celda_ref, texto in sub_cols.items():
    ws[celda_ref] = texto

letras_ici = [
    "", "A", "B", "C", "D", "E", "F", "G", "H", "I", "J", "K",
    "L", "M", "N", "O", "P", "Q", "R", "", "S", "T", "U", "V"
]
for col_idx, letra in enumerate(letras_ici, start=1):
    ws.cell(row=9, column=col_idx, value=letra)

for r in range(6, 10):
    ws.row_dimensions[r].height = 14 if r != 8 else 24
    for col_idx in range(2, 25):
        cell = ws.cell(row=r, column=col_idx)
        cell.font = f_th
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = obtener_borde_celda(col_idx)

# Aplicar negrita exclusivamente a SALIDAS DE MEDICAMENTOS, CONSUMOS y OTRAS SALIDAS
ws["H6"].font = f_th_bold
ws["H7"].font = f_th_bold
ws["Q7"].font = f_th_bold

# Fila 10: Nro. Recetas (en F10:G10, justo a la izquierda de VENTAS y la doble línea)
ws.merge_cells("F10:G10")
ws["F10"] = "Nro. Recetas"
ws["F10"].font = f_dato_bold
ws["F10"].alignment = Alignment(horizontal="right", vertical="center")

for col_idx in range(2, 25):
    c = ws.cell(row=10, column=col_idx)
    if col_idx >= 8:
        c.value = fila_recetas[col_idx - 1]
        c.font = f_dato
        c.alignment = Alignment(horizontal="right", vertical="center")
    if col_idx in (7, 21):
        c.border = Border(right=borde_doble, bottom=borde_fino)
    elif col_idx in (8, 22):
        c.border = Border(left=borde_doble, bottom=borde_fino)
    else:
        c.border = Border(bottom=borde_fino)

# 6. Volcar las 1,420 filas de medicamentos desde la Fila 11
#    Columnas VENTAS (8) hasta OTR. SAL (20) centradas
fila_actual = 11
for med in filas_medicamentos:
    for col_idx, valor in enumerate(med, start=1):
        c = ws.cell(row=fila_actual, column=col_idx, value=valor)
        c.font = f_dato
        if col_idx >= 2:
            c.border = obtener_borde_celda(col_idx)

        if col_idx in (1, 2, 4, 23) or (8 <= col_idx <= 20):
            c.alignment = Alignment(horizontal="center", vertical="center")
        elif col_idx == 3:
            c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        else:
            c.alignment = Alignment(horizontal="right", vertical="center")

    desc_len = len(med[2])
    if desc_len <= 42:
        ws.row_dimensions[fila_actual].height = 13
    elif desc_len <= 84:
        ws.row_dimensions[fila_actual].height = 22
    elif desc_len <= 126:
        ws.row_dimensions[fila_actual].height = 31
    else:
        ws.row_dimensions[fila_actual].height = 40
    fila_actual += 1

# 7. BLOQUE FINAL: Firmas, Sellos y Cuadro Resumen Valorizado
fila_firma = fila_actual + 3
ws.row_dimensions[fila_actual].height = 12
ws.row_dimensions[fila_actual + 1].height = 14
ws.row_dimensions[fila_actual + 2].height = 14
ws.row_dimensions[fila_firma].height = 16

# Firma izquierda: columnas B a E (2 a 5)
ws.merge_cells(start_row=fila_firma, start_column=2, end_row=fila_firma, end_column=5)
ws.cell(row=fila_firma, column=2, value="FIRMA Y SELLO DEL JEFE O DIRECTOR DEL ESTABLECIMIENTO")
for col_f in range(2, 6):
    cell_f = ws.cell(row=fila_firma, column=col_f)
    cell_f.font = f_firma
    cell_f.alignment = Alignment(horizontal="center", vertical="top")
    cell_f.border = Border(top=borde_fino)

# Firma derecha: columnas R a X (18 a 24)
ws.merge_cells(start_row=fila_firma, start_column=18, end_row=fila_firma, end_column=24)
ws.cell(row=fila_firma, column=18, value="FIRMA Y SELLO DEL RESPONSABLE O JEFE DE FARMACIA")
for col_f in range(18, 25):
    cell_f = ws.cell(row=fila_firma, column=col_f)
    cell_f.font = f_firma
    cell_f.alignment = Alignment(horizontal="center", vertical="top")
    cell_f.border = Border(top=borde_fino)

fila_res_1 = fila_firma + 2
fila_res_2 = fila_firma + 3
ws.row_dimensions[fila_firma + 1].height = 8
ws.row_dimensions[fila_res_1].height = 24
ws.row_dimensions[fila_res_2].height = 24

bloques_fila_1 = [
    ("Saldo Ant.", resumen_valores["Saldo Ant."]),
    ("Ingresos", resumen_valores["Ingresos"]),
    ("Ventas", resumen_valores["Ventas"]),
    ("S.I.S.", resumen_valores["S.I.S."]),
    ("Intv.Sanit.", resumen_valores["Intv.Sanit."]),
    ("Fac.Pérdida", resumen_valores["Fac.Pérdida"]),
    ("Def.Nac.", resumen_valores["Def.Nac."]),
    ("", ""),
]

bloques_fila_2 = [
    ("Exon.", resumen_valores["Exon."]),
    ("SOAT", resumen_valores["SOAT"]),
    ("Cred. Hosp.", resumen_valores["Cred. Hosp."]),
    ("Otr.Conv.", resumen_valores["Otr.Conv."]),
    ("Vencim.", resumen_valores["Vencim."]),
    ("Merma", resumen_valores["Merma"]),
    ("Otras Sal.", resumen_valores["Otras Sal."]),
    ("Stk Total", resumen_valores["Stk Total"]),
]


def dibujar_fila_resumen(num_fila, lista_bloques, es_fila_inferior=False):
    col_inicio = 4
    for idx, (etiqueta, monto) in enumerate(lista_bloques):
        col_fin = col_inicio + 1
        ws.merge_cells(start_row=num_fila, start_column=col_inicio, end_row=num_fila, end_column=col_fin)
        celda = ws.cell(row=num_fila, column=col_inicio)
        celda.value = f"{etiqueta}\n{monto}" if etiqueta else ""
        es_stk_total = (es_fila_inferior and idx == 7)
        celda.font = f_res_total if es_stk_total else f_res_val
        celda.alignment = Alignment(horizontal="right", vertical="center", wrap_text=True)
        for c_i in range(col_inicio, col_fin + 1):
            b_top = borde_medio if not es_fila_inferior else borde_fino
            b_bot = borde_medio if es_fila_inferior else borde_fino
            b_lef = borde_medio if idx == 0 and c_i == col_inicio else (borde_fino if c_i == col_inicio else None)
            b_rig = borde_medio if idx == 7 and c_i == col_fin else (borde_fino if c_i == col_fin else None)
            ws.cell(row=num_fila, column=c_i).border = Border(
                top=b_top, bottom=b_bot, left=b_lef, right=b_rig
            )
        col_inicio += 2


dibujar_fila_resumen(fila_res_1, bloques_fila_1, es_fila_inferior=False)
dibujar_fila_resumen(fila_res_2, bloques_fila_2, es_fila_inferior=True)

# 8. Redistribuir anchos de las 24 columnas (A..X)
anchos = {
    1: 3.8,  # Col A (numeración)
    2: 6.2,  # Col B (CODIGO)
    3: 35.0,  # Col C (DESCRIPCION)
    4: 6.0,  # Col D (UNIDAD CONSUMO)
    5: 6.5,  # Col E (PRECIO OPERAC)
    6: 9.5,  # Col F (SALDO MES ANTERIOR / ESTABLECIMIENTO)
    7: 7.0,  # Col G (INGRESOS)
    8: 6.5,  # Col H (VENTAS)
    9: 7.0,  # Col I (SIS)
    10: 6.5,  # Col J (INTERV. SANITAR.)
    11: 7.2,  # Col K (F. PERDIDA (I. Zoonosis))
    12: 7.2,  # Col L (DEFENSA NACIONAL)
    13: 6.0,  # Col M (EXONERACION)
    14: 5.5,  # Col N (SOAT)
    15: 6.0,  # Col O (CREDITO HOSP.)
    16: 6.0,  # Col P (OTROS CONVEN.)
    17: 6.0,  # Col Q (DEVOLUCION)
    18: 6.0,  # Col R (VENCIDOS)
    19: 5.5,  # Col S (MERMA)
    20: 5.5,  # Col T (OTR. SAL)
    21: 7.5,  # Col U (TOTAL SALIDAS)
    22: 8.0,  # Col V (SALDO FIN. DISPONIBLE)
    23: 8.0,  # Col W (FECHA DE EXPIRAC.)
    24: 7.0,  # Col X (REQUERIMIENTO MES SGTE.)
}
for col_idx, ancho in anchos.items():
    ws.column_dimensions[get_column_letter(col_idx)].width = ancho

# 9. Encabezado fijo, márgenes optimizados para bordes y Pie de Página de impresión
ws.freeze_panes = "A11"
ws.print_title_rows = "1:10"
ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
ws.page_setup.paperSize = ws.PAPERSIZE_A4
ws.sheet_properties.pageSetUpPr.fitToPage = True
ws.page_setup.fitToWidth = 1
ws.page_setup.fitToHeight = 0

ws.page_margins.left = 0.20
ws.page_margins.right = 0.20
ws.page_margins.top = 0.25
ws.page_margins.bottom = 0.45
ws.page_margins.footer = 0.18

tramo_linea = "─" * 58
ws.oddFooter.left.text = f"{tramo_linea}\nFecha  {fecha_hora_pdf}"
ws.oddFooter.left.size = 7
ws.oddFooter.left.font = "Arial,Bold"

ws.oddFooter.right.text = f"{tramo_linea}\nPag. &P / &N"
ws.oddFooter.right.size = 7
ws.oddFooter.right.font = "Arial,Bold"

wb.save("ICI_HOSP_GOYENECHE_SIGA.xlsx")
print(f"Excel generado con éxito: ICI_HOSP_GOYENECHE_SIGA.xlsx ({len(filas_medicamentos)} medicamentos).")
print(f"Fecha aplicada en pie de página: {fecha_hora_pdf}")
print(f"Auditoría de celdas compuestas: {len(celdas_con_espacio)}")
if sin_equivalencia:
    print(f"Códigos sin equivalencia en Excel ({len(sin_equivalencia)}):", sorted(sin_equivalencia))