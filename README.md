# Sistema de Gestión de Asistencia

## Descripción

Aplicación en Python para registrar, consultar y analizar asistencia de personas. Utiliza Excel para almacenar datos y genera reportes y gráficos de asistencia.

## Características

- ✅ Registrar asistencia (nombre, fecha, hora entrada, hora salida)
- ✅ Calcular automáticamente duración de jornada
- ✅ Consultar registros por nombre o fecha
- ✅ Generar reportes de asistencia
- ✅ Crear gráficos de horas trabajadas por persona
- ✅ Exportar datos a CSV
- ✅ Interfaz de menú interactiva

## Requisitos

- Python 3.7 o superior
- pip (gestor de paquetes de Python)

## Instalación

### 1. Clonar el repositorio

```bash
git clone https://github.com/mateousug/pitonExcel.git
cd pitonExcel
```

### 2. Crear un entorno virtual (recomendado)

**En Windows (PowerShell):**
```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
```

**En Linux/macOS:**
```bash
python3 -m venv .venv
source .venv/bin/activate
```

### 3. Instalar dependencias

```bash
pip install -r requirements.txt
```

## Uso

Ejecutar la aplicación desde el directorio raíz:

```bash
python src/main.py
```

### Opciones del menú:

1. **Registrar asistencia**: Ingresa los datos de una persona (nombre, fecha, hora entrada/salida)
2. **Consultar asistencia**: Busca registros por nombre
3. **Generar reporte**: Muestra un resumen de todos los registros
4. **Generar gráfico**: Crea un gráfico de horas trabajadas por persona
5. **Exportar a CSV**: Exporta los datos a formato CSV
6. **Salir**: Cierra la aplicación

## Estructura del Proyecto

```
pitonExcel/
├── src/
│   ├── main.py          # Punto de entrada principal
│   └── utils.py         # Funciones auxiliares
├── .gitignore           # Archivo de exclusión de Git
├── requirements.txt     # Dependencias del proyecto
├── README.md            # Este archivo
└── asistencia.xlsx      # Archivo Excel con datos (se crea automáticamente)
```

## Formato de Entrada

- **Fecha**: Formato `YYYY-MM-DD` (ej: 2025-12-02)
- **Hora**: Formato `HH:MM` en horario 24h (ej: 14:30)

## Dependencias

- **openpyxl**: Para leer y escribir archivos Excel
- **pandas**: Para manipulación de datos
- **matplotlib**: Para generar gráficos

Todas las dependencias están especificadas en `requirements.txt`.

## Ejemplos de Uso

### Registrar una asistencia
```
Nombre: Juan Pérez
Fecha (YYYY-MM-DD): 2025-12-02
Hora entrada (HH:MM): 08:00
Hora salida (HH:MM): 17:30
```

### Consultar asistencia
```
Nombre (dejar en blanco para ver todos): Juan Pérez
```

## Notas Importantes

- El archivo `asistencia.xlsx` se crea automáticamente en la primera ejecución
- Se recomienda usar un entorno virtual para aislar las dependencias
- Los datos se guardan automáticamente en el archivo Excel después de cada operación

## Licencia

Este proyecto fue desarrollado como parte de las actividades de SENA.

## Autor

[mateousug](https://github.com/mateousug)

---

**Última actualización**: Diciembre 2025
