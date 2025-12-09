import os
import openpyxl
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from datetime import datetime, date

EXCEL_DIR = 'excels_usuarios'
os.makedirs(EXCEL_DIR, exist_ok=True)

CATEGORIAS_BASE = [
    "Autos","Camionetas","Micro Bus","Mini Bus","Bus","Omnibus",
    "Camiones de 1 Eje","Camiones de 2 Ejes","Camiones 3 Ejes o más",
    "Motos","Jeeps","Bicicletas","Peatones","V.A","V.C",
    "Tracción Animal","Rickshaw"
]


def estilizar_hoja(ws):
    header_font = Font(bold=True, color="000000")
    header_fill = PatternFill(start_color="D9D9D9", fill_type="solid")
    thin_border = Border(left=Side(border_style="thin"), right=Side(border_style="thin"),
                         top=Side(border_style="thin"), bottom=Side(border_style="thin"))
    for cell in ws[1]:
        cell.font = header_font
        cell.fill = header_fill
        cell.border = thin_border
        cell.alignment = Alignment(horizontal="center")
    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.border = thin_border
    for col in ws.columns:
        max_len = 0
        col_letter = col[0].column_letter
        for cell in col:
            try: max_len = max(max_len, len(str(cell.value)))
            except: pass
        ws.column_dimensions[col_letter].width = max_len + 2


def crear_excel_usuario(usuario):
    safe_name = usuario.replace(' ', '_')
    ruta_archivo = os.path.join(EXCEL_DIR, f"{safe_name}.xlsx")
    if not os.path.exists(ruta_archivo):
        wb = openpyxl.Workbook()
        conteo = wb.active
        conteo.title = "Conteo"
        conteo.append(["Categoría", "Conteo", "Fecha", "Ruta"])
        for c in CATEGORIAS_BASE:
            conteo.append([c, 0, "", ""])
        historial = wb.create_sheet("Historial")
        historial.append(["Fecha", "Hora", "Ruta", "Usuario", "Categoría", "Cantidad", "N° Vehículos"])
        estilizar_hoja(conteo)
        estilizar_hoja(historial)
        wb.save(ruta_archivo)
    return ruta_archivo


def actualizar_excel(usuario, ruta, categoria, cantidad):
    archivo = crear_excel_usuario(usuario)
    wb = openpyxl.load_workbook(archivo)
    fecha = date.today().strftime("%d-%m-%Y")
    hora = datetime.now().strftime("%H:%M:%S")
    conteo = wb["Conteo"]
    historial = wb["Historial"]

    encontrada = False
    for fila in conteo.iter_rows(min_row=2):
        if fila[0].value == categoria:
            fila[1].value = (fila[1].value or 0) + cantidad
            fila[2].value = fecha
            fila[3].value = ruta
            encontrada = True
            break
    if not encontrada:
        conteo.append([categoria, cantidad, fecha, ruta])

    # Calcular total de vehículos (excluyendo la fila "Número de Vehículos")
    total = 0
    for fila in conteo.iter_rows(min_row=2, values_only=True):
        if fila[0] != "Número de Vehículos":
            total += (fila[1] or 0)

    historial.append([fecha, hora, ruta, usuario, categoria, cantidad, total])

    # Eliminar filas antiguas "Número de Vehículos"
    borrar = []
    for i, fila in enumerate(conteo.iter_rows(min_row=2), start=2):
        if fila[0].value == "Número de Vehículos":
            borrar.append(i)
    for i in reversed(borrar):
        conteo.delete_rows(i)

    conteo.append(["Número de Vehículos", total, fecha, ruta])

    estilizar_hoja(conteo)
    estilizar_hoja(historial)
    wb.save(archivo)