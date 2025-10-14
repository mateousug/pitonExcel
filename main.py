import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
import pandas as pd
import matplotlib.pyplot as plt
from datetime import datetime
import os
import subprocess

class SistemaAsistencia:
    def __init__(self, archivo="asistencia.xlsx"):
        self.archivo = archivo
        # Verificar si el archivo existe, si no, crearlo con la estructura inicial
        if not os.path.exists(archivo):
            self.crear_archivo_inicial(archivo)
        self.workbook = openpyxl.load_workbook(archivo)
        self.sheet = self.workbook["Asistencia"]
        self.formatear_encabezados()

    def crear_archivo_inicial(self, archivo):
        wb = openpyxl.Workbook()
        sheet = wb.active
        sheet.title = "Asistencia"
        
        # Definir encabezados
        headers = ["Nombre", "Fecha", "Hora Entrada", "Hora Salida", "Duración (horas)"]
        sheet.append(headers)
        
        # Dar formato a los encabezados
        for col in range(1, len(headers) + 1):
            cell = sheet.cell(row=1, column=col)
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
            cell.alignment = Alignment(horizontal="center")
        
        # Ajustar el ancho de las columnas
        for col in range(1, len(headers) + 1):
            sheet.column_dimensions[openpyxl.utils.get_column_letter(col)].width = 15
            
        wb.save(archivo)

    def formatear_encabezados(self):
        # Dar formato a los encabezados existentes
        headers = ["Nombre", "Fecha", "Hora Entrada", "Hora Salida", "Duración (horas)"]
        for col in range(1, len(headers) + 1):
            cell = self.sheet.cell(row=1, column=col)
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
            cell.alignment = Alignment(horizontal="center")
            self.sheet.column_dimensions[openpyxl.utils.get_column_letter(col)].width = 15
        self.workbook.save(self.archivo)

    def registrar_entrada(self):
        nombre = input("Ingrese el nombre: ").strip()
        fecha = datetime.now().strftime("%Y-%m-%d")
        hora_entrada = datetime.now().strftime("%H:%M:%S")
        
        nueva_fila = self.sheet.max_row + 1
        self.sheet.cell(row=nueva_fila, column=1).value = nombre
        self.sheet.cell(row=nueva_fila, column=2).value = fecha
        self.sheet.cell(row=nueva_fila, column=3).value = hora_entrada
        
        # Centrar el contenido de las celdas
        for col in range(1, 6):
            self.sheet.cell(row=nueva_fila, column=col).alignment = Alignment(horizontal="center")
        
        self.workbook.save(self.archivo)
        print(f"Entrada registrada para {nombre} a las {hora_entrada}")
        self.abrir_excel()

    def registrar_salida(self):
        # ... resto del código de registrar_salida ...
        # Agregar alineación centrada a las nuevas celdas
        for col in range(1, 6):
            self.sheet.cell(row=row, column=col).alignment = Alignment(horizontal="center")
        
        self.workbook.save(self.archivo)
        self.abrir_excel()

    def abrir_excel(self):
        """Abre el archivo Excel automáticamente"""
        try:
            subprocess.Popen([self.archivo], shell=True)
        except Exception as e:
            print(f"No se pudo abrir el archivo Excel: {e}")

    def modificar_columnas(self):
        """Permite modificar los nombres de las columnas"""
        print("\nNombres actuales de las columnas:")
        for col in range(1, self.sheet.max_column + 1):
            print(f"{col}. {self.sheet.cell(row=1, column=col).value}")
        
        col_num = int(input("\nIngrese el número de la columna a modificar (1-5): "))
        if 1 <= col_num <= 5:
            nuevo_nombre = input("Ingrese el nuevo nombre para la columna: ")
            self.sheet.cell(row=1, column=col_num).value = nuevo_nombre
            self.formatear_encabezados()  # Reformatear los encabezados
            print("Nombre de columna actualizado exitosamente")
            self.abrir_excel()
        else:
            print("Número de columna no válido")

# Modificar el menú principal para incluir la nueva opción
def menu_principal():
    sistema = SistemaAsistencia()
    while True:
        print("\n===== SISTEMA DE GESTIÓN DE ASISTENCIA =====")
        print("1. Registrar entrada")
        print("2. Registrar salida")
        print("3. Generar reporte individual")
        print("4. Visualizar estadísticas")
        print("5. Modificar nombres de columnas")
        print("6. Salir")

        opcion = input("\nSeleccione una opción: ")

        if opcion == "1":
            sistema.registrar_entrada()
        elif opcion == "2":
            sistema.registrar_salida()
        elif opcion == "3":
            nombre = input("Ingrese el nombre para el reporte: ").strip()
            sistema.generar_reporte_individual(nombre)
        elif opcion == "4":
            sistema.visualizar_estadisticas()
        elif opcion == "5":
            sistema.modificar_columnas()
        elif opcion == "6":
            print("¡Hasta luego!")
            break
        else:
            print("Opción no válida. Intente de nuevo.")

if __name__ == "__main__":
    menu_principal()