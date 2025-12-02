"""
Módulo de utilidades para el sistema de asistencia.
Contiene funciones auxiliares para manejo de datos y formato.
"""

from datetime import datetime
from openpyxl.styles import Font, PatternFill, Alignment
import openpyxl


def formatear_encabezados(sheet, headers):
    """
    Formatea los encabezados de una hoja de Excel.
    
    Args:
        sheet: Hoja de Excel a formatear
        headers (list): Lista de nombres de encabezados
    """
    for col in range(1, len(headers) + 1):
        cell = sheet.cell(row=1, column=col)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
        cell.alignment = Alignment(horizontal="center")
        sheet.column_dimensions[openpyxl.utils.get_column_letter(col)].width = 15


def crear_archivo_inicial(archivo, headers):
    """
    Crea un archivo Excel con la estructura inicial.
    
    Args:
        archivo (str): Ruta del archivo a crear
        headers (list): Lista de encabezados para la hoja
    """
    wb = openpyxl.Workbook()
    sheet = wb.active
    sheet.title = "Asistencia"
    
    sheet.append(headers)
    formatear_encabezados(sheet, headers)
    
    wb.save(archivo)


def calcular_duracion(hora_entrada, hora_salida):
    """
    Calcula la duración en horas entre dos horarios.
    
    Args:
        hora_entrada (str): Hora de entrada (formato HH:MM)
        hora_salida (str): Hora de salida (formato HH:MM)
        
    Returns:
        float: Duración en horas
    """
    try:
        entrada = datetime.strptime(hora_entrada, "%H:%M")
        salida = datetime.strptime(hora_salida, "%H:%M")
        duracion = (salida - entrada).total_seconds() / 3600
        return round(duracion, 2)
    except ValueError:
        return 0


def validar_entrada(nombre, fecha, hora_entrada, hora_salida):
    """
    Valida que los datos ingresados sean correctos.
    
    Args:
        nombre (str): Nombre de la persona
        fecha (str): Fecha en formato YYYY-MM-DD
        hora_entrada (str): Hora de entrada en formato HH:MM
        hora_salida (str): Hora de salida en formato HH:MM
        
    Returns:
        tuple: (es_valido, mensaje_error)
    """
    if not nombre or not nombre.strip():
        return False, "El nombre no puede estar vacío"
    
    try:
        datetime.strptime(fecha, "%Y-%m-%d")
    except ValueError:
        return False, "Formato de fecha inválido (use YYYY-MM-DD)"
    
    try:
        datetime.strptime(hora_entrada, "%H:%M")
        datetime.strptime(hora_salida, "%H:%M")
    except ValueError:
        return False, "Formato de hora inválido (use HH:MM)"
    
    return True, ""
