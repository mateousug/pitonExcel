"""
Sistema de Gestión de Asistencia - Aplicación Principal
Permite registrar, consultar y analizar asistencia de personas.
"""

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
import pandas as pd
import matplotlib.pyplot as plt
from datetime import datetime
import os
import subprocess
from utils import formatear_encabezados, crear_archivo_inicial, calcular_duracion, validar_entrada


class SistemaAsistencia:
    """Clase principal para gestionar el sistema de asistencia."""
    
    def __init__(self, archivo="asistencia.xlsx"):
        """
        Inicializa el sistema de asistencia.
        
        Args:
            archivo (str): Ruta del archivo Excel
        """
        self.archivo = archivo
        self.headers = ["Nombre", "Fecha", "Hora Entrada", "Hora Salida", "Duración (horas)"]
        
        # Verificar si el archivo existe, si no, crearlo con la estructura inicial
        if not os.path.exists(archivo):
            crear_archivo_inicial(archivo, self.headers)
        
        self.workbook = openpyxl.load_workbook(archivo)
        self.sheet = self.workbook["Asistencia"]
        formatear_encabezados(self.sheet, self.headers)

    def registrar_asistencia(self, nombre, fecha, hora_entrada, hora_salida):
        """
        Registra una nueva entrada de asistencia.
        
        Args:
            nombre (str): Nombre de la persona
            fecha (str): Fecha (YYYY-MM-DD)
            hora_entrada (str): Hora de entrada (HH:MM)
            hora_salida (str): Hora de salida (HH:MM)
            
        Returns:
            bool: True si se registró correctamente
        """
        es_valido, mensaje = validar_entrada(nombre, fecha, hora_entrada, hora_salida)
        if not es_valido:
            print(f"Error: {mensaje}")
            return False
        
        duracion = calcular_duracion(hora_entrada, hora_salida)
        
        nueva_fila = [nombre, fecha, hora_entrada, hora_salida, duracion]
        self.sheet.append(nueva_fila)
        self.workbook.save(self.archivo)
        
        print(f"✓ Asistencia registrada para {nombre} el {fecha}")
        return True

    def consultar_asistencia(self, nombre=None, fecha=None):
        """
        Consulta registros de asistencia.
        
        Args:
            nombre (str, optional): Filtrar por nombre
            fecha (str, optional): Filtrar por fecha
            
        Returns:
            list: Lista de registros que coinciden
        """
        registros = []
        
        for row in self.sheet.iter_rows(min_row=2, values_only=True):
            if row[0] is None:
                continue
            
            coincide = True
            if nombre and nombre.lower() not in str(row[0]).lower():
                coincide = False
            if fecha and str(fecha) not in str(row[1]):
                coincide = False
            
            if coincide:
                registros.append(row)
        
        return registros

    def generar_reporte_asistencia(self):
        """Genera un reporte de asistencia por persona."""
        df = pd.read_excel(self.archivo, sheet_name="Asistencia")
        
        if df.empty:
            print("No hay registros de asistencia")
            return
        
        print("\n" + "="*60)
        print("REPORTE DE ASISTENCIA")
        print("="*60)
        print(df.to_string(index=False))
        print("="*60)

    def generar_grafico_asistencia(self):
        """Genera un gráfico de horas trabajadas por persona."""
        try:
            df = pd.read_excel(self.archivo, sheet_name="Asistencia")
            
            if df.empty:
                print("No hay registros para generar gráfico")
                return
            
            horas_por_persona = df.groupby("Nombre")["Duración (horas)"].sum()
            
            plt.figure(figsize=(10, 6))
            horas_por_persona.plot(kind="bar", color="steelblue")
            plt.title("Horas Trabajadas por Persona", fontsize=14, fontweight="bold")
            plt.xlabel("Nombre", fontsize=12)
            plt.ylabel("Horas Totales", fontsize=12)
            plt.xticks(rotation=45, ha="right")
            plt.grid(axis="y", alpha=0.3)
            plt.tight_layout()
            
            archivo_grafico = "grafico_asistencia.png"
            plt.savefig(archivo_grafico)
            print(f"✓ Gráfico guardado como {archivo_grafico}")
            plt.show()
            
        except Exception as e:
            print(f"Error al generar gráfico: {e}")

    def eliminar_registro(self, fila):
        """
        Elimina un registro de asistencia.
        
        Args:
            fila (int): Número de fila a eliminar
        """
        self.sheet.delete_rows(fila)
        self.workbook.save(self.archivo)
        print(f"✓ Registro de fila {fila} eliminado")

    def exportar_csv(self, nombre_archivo="asistencia.csv"):
        """
        Exporta los registros a formato CSV.
        
        Args:
            nombre_archivo (str): Nombre del archivo CSV
        """
        df = pd.read_excel(self.archivo, sheet_name="Asistencia")
        df.to_csv(nombre_archivo, index=False)
        print(f"✓ Datos exportados a {nombre_archivo}")


def menu_principal():
    """Menú interactivo del sistema de asistencia."""
    sistema = SistemaAsistencia()
    
    while True:
        print("\n" + "="*50)
        print("SISTEMA DE GESTIÓN DE ASISTENCIA")
        print("="*50)
        print("1. Registrar asistencia")
        print("2. Consultar asistencia")
        print("3. Generar reporte")
        print("4. Generar gráfico")
        print("5. Exportar a CSV")
        print("6. Salir")
        print("="*50)
        
        opcion = input("Seleccione una opción: ").strip()
        
        if opcion == "1":
            nombre = input("Nombre: ").strip()
            fecha = input("Fecha (YYYY-MM-DD): ").strip()
            hora_entrada = input("Hora entrada (HH:MM): ").strip()
            hora_salida = input("Hora salida (HH:MM): ").strip()
            sistema.registrar_asistencia(nombre, fecha, hora_entrada, hora_salida)
        
        elif opcion == "2":
            nombre = input("Nombre (dejar en blanco para ver todos): ").strip()
            registros = sistema.consultar_asistencia(nombre if nombre else None)
            if registros:
                print("\nRegistros encontrados:")
                for reg in registros:
                    print(f"  {reg}")
            else:
                print("No se encontraron registros")
        
        elif opcion == "3":
            sistema.generar_reporte_asistencia()
        
        elif opcion == "4":
            sistema.generar_grafico_asistencia()
        
        elif opcion == "5":
            sistema.exportar_csv()
        
        elif opcion == "6":
            print("¡Hasta luego!")
            break
        
        else:
            print("Opción no válida. Intente de nuevo.")


if __name__ == "__main__":
    menu_principal()
