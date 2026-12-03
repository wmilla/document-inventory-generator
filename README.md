
# 📂 Document Inventory Generator

![Python](https://img.shields.io/badge/Python-3.14-3776AB?style=for-the-badge&logo=python&logoColor=white)
![Pandas](https://img.shields.io/badge/Pandas-Data_Processing-150458?style=for-the-badge&logo=pandas&logoColor=white)
![Excel](https://img.shields.io/badge/Excel-Openpyxl-217346?style=for-the-badge&logo=microsoftexcel&logoColor=white)
![Windows](https://img.shields.io/badge/Platform-Windows-0078D6?style=for-the-badge)
![Version](https://img.shields.io/badge/Version-2.0.0-blue?style=for-the-badge)

## 📌 Descripción

Document Inventory Generator es una herramienta desarrollada
en Python para automatizar la generación de inventarios
documentales mediante el recorrido recursivo de archivos
y directorios.

El software extrae metadatos del sistema de archivos,
procesa la información mediante Pandas y genera reportes
Excel con formato profesional e hipervínculos a los
documentos originales.

Está orientado a optimizar procesos de gestión documental,
ingeniería, presupuestos, licitaciones y administración
de proyectos.

## 🎯 Objetivos

- Automatizar la elaboración de índices documentales.
- Reducir el tiempo dedicado al registro manual de archivos.
- Facilitar la trazabilidad de documentos.
- Centralizar los metadatos de archivos y directorios.
- Mejorar la organización de información técnica.
- Facilitar el acceso a los documentos originales.

## 🚀 Funcionalidades

- Recorrido recursivo de carpetas y subcarpetas.
- Validación de rutas de origen.
- Extracción automática de metadatos.
- Exclusión de archivos temporales de Microsoft Office.
- Validación de nombres de reportes.
- Ordenamiento por carpeta y nombre de archivo.
- Numeración correlativa automática.
- Generación de reportes Excel.
- Hipervínculos a los documentos originales.
- Encabezados con formato profesional.
- Filtros automáticos.
- Congelamiento de encabezados.
- Protección contra sobrescritura de reportes.
- Manejo de excepciones.
- Almacenamiento de reportes fuera del proyecto.

## 🛠️ Stack tecnológico

| Tecnología | Aplicación |
|---|---|
| Python 3.14 | Lenguaje de programación |
| Pandas | Procesamiento de datos |
| Openpyxl | Generación y formato de Excel |
| Pathlib | Gestión de archivos y directorios |
| Datetime | Procesamiento de fechas |
| OS Path | Validación de nombres de archivos |
| Git | Control de versiones |
| GitHub | Gestión del repositorio |

## 🏗️ Arquitectura funcional

```mermaid
flowchart TD
    A[Inicio del programa] --> B[Solicitar ruta de origen]
    B --> C{Ruta válida}
    C -->|No| B
    C -->|Sí| D[Extraer metadatos]
    D --> E{Existen registros}
    E -->|No| J[Finalizar]
    E -->|Sí| F[Solicitar nombre del reporte]
    F --> G[Construir DataFrame]
    G --> H[Generar Excel]
    H --> I[Aplicar formato e hipervínculos]
    I --> K[Mostrar resumen]
    K --> J
```

## 🧩 Arquitectura del código

El programa utiliza una arquitectura modular basada
en funciones con responsabilidades específicas.

| Función | Responsabilidad |
|---|---|
| `solicitar_ruta()` | Solicitar y validar el directorio de origen |
| `extraer_archivos()` | Recorrer directorios y extraer metadatos |
| `solicitar_nombre_excel()` | Validar el nombre y destino del reporte |
| `construir_dataframe()` | Organizar, ordenar y numerar los registros |
| `aplicar_formato()` | Aplicar formato e hipervínculos al Excel |
| `generar_excel()` | Exportar y guardar el reporte |
| `main()` | Coordinar la ejecución del programa |

## 📁 Estructura del proyecto

```text
document-inventory-generator/
│
├── main.py
├── requirements.txt
├── README.md
└── .gitignore
```

## ⚙️ Requisitos

- Windows 10 o Windows 11.
- Python 3.14.
- Git (opcional para la ejecución).
- Microsoft Excel o un lector compatible con XLSX.

## 📥 Instalación

### 1. Clonar el repositorio

```bash
git clone https://github.com/TU_USUARIO/document-inventory-generator.git
```

### 2. Ingresar al proyecto

```bash
cd document-inventory-generator
```

### 3. Crear el entorno virtual

```bash
py -3.14 -m venv .venv
```

### 4. Activar el entorno virtual

Git Bash:

```bash
source .venv/Scripts/activate
```

PowerShell:

```powershell
.\.venv\Scripts\Activate.ps1
```

### 5. Instalar las dependencias

```bash
python -m pip install -r requirements.txt
```

## ▶️ Ejecución

```bash
python main.py
```

El programa solicitará:

1. La ruta de la carpeta que se desea inventariar.
2. El nombre del reporte Excel.

### Ejemplo de ejecución

```text
============================================================
STRACON - GESTOR DE ÍNDICES DOCUMENTALES
Versión 2.0
============================================================

Ingrese la ruta de la carpeta: C:\Proyectos\Proyecto_001

Extrayendo información de los archivos...

Total de archivos encontrados: 258

Ingrese el nombre del reporte Excel: Inventario_Proyecto_001

============================================================
REPORTE GENERADO CORRECTAMENTE
============================================================

Total de archivos: 258
Nombre del reporte: Inventario_Proyecto_001.xlsx
Ubicación: C:\Users\User\Downloads\Indices_Documentales\
Tamaño total inventariado: 1548.250 MB
```

Los valores mostrados son ilustrativos.

## 📊 Estructura del reporte Excel

El reporte contiene las siguientes columnas:

| Columna | Descripción |
|---|---|
| N° | Numeración correlativa |
| Archivo | Nombre completo del archivo |
| Nombre | Nombre sin extensión |
| Extensión | Tipo de archivo |
| Carpeta | Ruta relativa del directorio |
| Tamaño_MB | Tamaño en megabytes decimales |
| Fecha_modificación | Fecha y hora de última modificación |
| Ruta_completa | Ruta absoluta del documento |

### Características del reporte

- Encabezados personalizados.
- Filtros automáticos.
- Primera fila congelada.
- Anchos de columnas configurados.
- Formato numérico y de fechas.
- Hipervínculos a los documentos originales.

## 📍 Ubicación de los reportes

Los archivos Excel se almacenan automáticamente en:

```text
C:\Users\<Usuario>\Downloads\Indices_Documentales\
```

La carpeta se crea automáticamente si no existe.

Los reportes se mantienen fuera del directorio
del proyecto para separar el código fuente de
los archivos generados.

## 🔒 Integridad y manejo de errores

El software incorpora mecanismos para:

- Validar rutas y nombres de archivos.
- Evitar la sobrescritura de reportes existentes.
- Gestionar errores de acceso al sistema de archivos.
- Gestionar errores de permisos.
- Permitir la cancelación mediante Ctrl+C.
- Eliminar reportes incompletos ante excepciones
  durante la exportación.
- Evitar la interpretación de nombres de archivos
  como fórmulas de Excel.

El programa procesa metadatos localmente y no requiere
servicios externos ni claves API.

## ⚠️ Limitaciones

- Diseñado principalmente para Windows.
- No analiza el contenido interno de los documentos.
- Los directorios inaccesibles pueden quedar fuera
  del inventario.
- Los hipervínculos requieren acceso a las rutas originales.
- Los inventarios muy grandes están sujetos a los
  límites de Excel.
- La carpeta Downloads debe corresponder a la ubicación
  configurada en el sistema.

## 📈 Casos de uso

- Control documental de proyectos de ingeniería.
- Elaboración de presupuestos y licitaciones.
- Inventarios de documentación técnica.
- Organización de archivos administrativos.
- Gestión de expedientes.
- Inventarios de material académico.
- Preparación de documentación para sistemas RAG.

## 🗺️ Roadmap

### Versión 2.0 — Inventario documental

- [x] Recorrido recursivo de directorios.
- [x] Extracción de metadatos.
- [x] Procesamiento mediante Pandas.
- [x] Generación de reportes Excel.
- [x] Hipervínculos.
- [x] Manejo de excepciones.

### Futuras versiones

- [ ] Comparación entre inventarios documentales.
- [ ] Identificación de archivos nuevos y eliminados.
- [ ] Detección de archivos modificados.
- [ ] Detección de duplicados mediante SHA-256.
- [ ] Dashboard de estadísticas documentales.
- [ ] Exportación a CSV y JSON.
- [ ] Integración con bases de datos.
- [ ] Clasificación documental mediante IA.
- [ ] Integración con sistemas RAG.
- [ ] Interfaz web mediante Streamlit.

## 👨‍💻 Autor

**Walter Oswaldo Milla Pérez**

Engineering | Cost Estimation | Python Development |
Artificial Intelligence | Process Automation

## 📄 Licencia

La licencia de distribución está pendiente de definición.

## 📚 Referencias

- [Python](https://docs.python.org/3/)
- [Pathlib](https://docs.python.org/3/library/pathlib.html)
- [Pandas](https://pandas.pydata.org/docs/)
- [Openpyxl](https://openpyxl.readthedocs.io/)
- [Git](https://git-scm.com/doc)

---

Developed with Python for engineering and document automation.
