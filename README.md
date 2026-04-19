div align="center">

# Workforce & Reporting Toolkit

**Aplicación de escritorio (PyQt6)** para pipelines de datos *Reporting / Workforce*, utilidades de oficina (Excel, Word, PDF) y preparación de entregas (correo SMTP, paquetes para Power BI Desktop).  
Todo el procesamiento es **local** — sin depender de la nube para el núcleo de la herramienta.

<br/>

[![CI](https://github.com/OWNER/REPO/actions/workflows/ci.yml/badge.svg)](https://github.com/OWNER/REPO/actions/workflows/ci.yml)
[![Python](https://img.shields.io/badge/python-3.11%2B-3776AB?style=flat-square&logo=python&logoColor=white)](https://www.python.org/downloads/)
[![PyQt6](https://img.shields.io/badge/GUI-PyQt6-41CD52?style=flat-square)](https://www.riverbankcomputing.com/software/pyqt/)
[![Platform](https://img.shields.io/badge/platform-Windows-0078D6?style=flat-square&logo=windows&logoColor=white)](https://www.microsoft.com/windows)
[![Packaging](https://img.shields.io/badge/package-PyInstaller-414141?style=flat-square&logo=python&logoColor=white)](https://pyinstaller.org/)
[![Local-first](https://img.shields.io/badge/processing-local--first-success?style=flat-square)](https://en.wikipedia.org/wiki/Local_computing)

<sub>**Nota:** Sustituye `OWNER/REPO` en el badge de CI por tu usuario y nombre de repositorio en GitHub (por ejemplo `sebas/worforce-reporting`).</sub>

</div>

---

## Tabla de contenidos

- [Resumen](#resumen)
- [Capacidades principales](#capacidades-principales)
- [Arquitectura](#arquitectura)
- [Requisitos](#requisitos)
- [Instalación](#instalación)
- [Ejecución](#ejecución)
- [Empaquetado con PyInstaller](#empaquetado-con-pyinstaller)
- [Windows: antivirus y Control inteligente de aplicaciones](#windows-antivirus-y-control-inteligente-de-aplicaciones)
- [Estructura del repositorio](#estructura-del-repositorio)
- [Pruebas](#pruebas)
- [Documentación adicional](#documentación-adicional)
- [Contribuir](#contribuir)
- [Licencia](#licencia)

---

## Resumen

Este repositorio contiene una **aplicación de escritorio** orientada a equipos que trabajan con datos de reporting y workforce: limpieza, validación, normalización, exportación y utilidades de productividad (PDF, hojas de cálculo, Word, correo). La interfaz sigue un patrón de **barra lateral + páginas por módulo**, con trabajos largos en **hilos separados** (`QThread`) para no bloquear la UI.

| Ámbito | Descripción breve |
|--------|-------------------|
| **Datos** | Pipelines configurables por dominio (reporting / workforce): carga, reglas, validación, incidencias, exportes. |
| **Oficina** | Herramientas PDF, Excel/CSV y Word (incluye COM en Windows donde aplica). |
| **Entrega** | Envío por SMTP y utilidades para preparar material para **Power BI Desktop**. |

---

## Capacidades principales

<table>
<tr>
<td width="50%">

**Pipeline y datos**

- Consolidación, normalización y validación por perfil/dominio.
- Exportes: CSV, paquete Excel, paquete orientado a Power BI.
- Comparación, plantillas y flujos de trabajo reutilizables.

</td>
<td width="50%">

**Oficina y entrega**

- **Excel Studio** (con Excel instalado): refresco COM de conexiones, consultas y tablas dinámicas por lote.
- PDF: organizar, convertir, seguridad, edición, comparación de texto.
- Word: conversión masiva `.doc` / `.docx` → PDF (COM).
- Correo SMTP (Gmail, Microsoft 365, Outlook.com) con adjuntos.

</td>
</tr>
</table>

**Power BI Desktop (preparación local):** empaquetado de carpetas CSV con metadatos, normalización de CSV (p. ej. UTF-8 BOM), inventario de columnas y guías de importación — pensado para flujos con **Power BI Desktop**, no como sustituto de Power BI Service ni Gateway.

> No se pretende replicar suites en la nube (Power Automate cloud, Copilot, etc.). El enfoque es **automatización local**, pipelines y, si hace falta, tareas programadas del sistema operativo.

---

## Arquitectura

### Vista por capas

| Capa | Ubicación | Rol |
|------|-----------|-----|
| **config** | `src/reporting_app/config/` | Reglas y constantes compartidas del pipeline. |
| **domains** | `src/reporting_app/domains/` | Reglas por dominio (`reporting`, `workforce`): esquemas, perfiles, destinos de exportación. |
| **models** | `src/reporting_app/models/` | Configuración y resultados del pipeline (`PipelineConfig`, `PipelineResult`, incidencias). |
| **services** | `src/reporting_app/services/` | Lógica de negocio: pipeline, carga, normalizador, validador, exportador, herramientas PDF/Excel/Word, correo, Power BI helpers, etc. |
| **gui** | `src/reporting_app/gui/` | Ventana principal, páginas por módulo, temas y workers en segundo plano. |

### Flujo del pipeline en la UI

```mermaid
flowchart LR
    subgraph UI["Interfaz PyQt6"]
        Page["ModulePage"]
        Worker["PipelineWorker (QThread)"]
    end
    subgraph Core["Servicios"]
        Run["run_reporting_pipeline"]
        Result["PipelineResult"]
    end
    Page -->|"ejecutar"| Worker
    Worker --> Run
    Run --> Result
    Result -->|"succeeded / failed"| Page
```

- **`PipelineWorker`** (`gui/qt_window.py`): ejecuta `run_reporting_pipeline` sin bloquear la ventana.
- **`OfficeTaskWorker`** (`gui/office_workers.py`): patrón similar para tareas más simples en Excel/Word.

### Punto de entrada

- `app.py` (raíz del repo) o `python -m reporting_app` tras instalar el paquete.
- Arranque: `reporting_app.main.main()` → `build_app_bootstrap()` → `launch_main_window(...)`.

Para más detalle (archivos GUI, servicios y convenciones), véase **[`RESUMEN_SISTEMA.md`](RESUMEN_SISTEMA.md)**.

---

## Requisitos

| Requisito | Detalle |
|-----------|---------|
| **Sistema operativo** | **Windows** recomendado (Word/Excel COM, `pywin32`). |
| **Python** | **3.11 o superior** (`requires-python` en `pyproject.toml`). |
| **Office** | Opcional según función: Microsoft Excel / Word para rutas COM. |
| **Red** | Solo si usas envío de correo o descargas; el núcleo puede usarse offline. |

Dependencias declaradas en **`requirements.txt`** / **`pyproject.toml`**, entre otras: `PyQt6`, `pandas`, `openpyxl`, `pymupdf`, `pypdf`, `pywin32`, `xlrd`, `pyxlsb`, `pyinstaller`, y opcionales como `keyring`, `plyer` para el centro de correo.

---

## Instalación

Clona el repositorio y crea un entorno virtual (recomendado):

```bash
git clone https://github.com/OWNER/REPO.git
cd REPO

python -m venv .venv
.venv\Scripts\activate
python -m pip install --upgrade pip
pip install -r requirements.txt
```

Instalación editable (expone el comando `reporting-app` según `pyproject.toml`):

```bash
pip install -e .
```

---

## Ejecución

**Modo desarrollo (recomendado para probar cambios):**

```bash
python app.py
```

**Como módulo:**

```bash
python -m reporting_app
```

**Tras `pip install -e .`:**

```bash
reporting-app
```

---

## Empaquetado con PyInstaller

Se incluye un spec listo para generar un `.exe` de un solo archivo:

```bash
python -m PyInstaller --clean reporting_app.spec
```

El ejecutable se genera en **`dist/reporting_app.exe`**. El spec desactiva **UPX** para reducir falsos positivos en antivirus/heurísticas (sigue siendo un binario empaquetado sin firma comercial).

---

## Windows: antivirus y Control inteligente de aplicaciones

Los ejecutables generados con PyInstaller **no están firmados** con un certificado de editor reconocido. En algunos equipos, **Windows Defender / SmartScreen / Control inteligente de aplicaciones** pueden bloquear o pedir confirmación extra.

**Opciones habituales (sin coste de certificado):**

1. Ejecutar la app con **`python app.py`** (el intérprete Python suele estar firmado y genera menos fricción).
2. Ajustar **Control inteligente de aplicaciones** o exclusiones en **Seguridad de Windows** si administras el equipo.
3. Desbloquear el archivo en propiedades del `.exe` (cuando Windows marca archivos descargados).

Esto no es un defecto del código; es política de seguridad del sistema para binarios desconocidos.

---

## Estructura del repositorio

```text
worforce&reporting/
├── app.py                      # Entrada de desarrollo (ajusta sys.path y llama a main)
├── pyproject.toml              # Metadatos del paquete setuptools
├── requirements.txt            # Dependencias para pip
├── reporting_app.spec          # PyInstaller (onefile, icono, datos embebidos)
├── README.md                   # Este archivo
├── RESUMEN_SISTEMA.md          # Arquitectura detallada
├── img/                        # Iconos / logos usados en build y GUI
├── src/
│   └── reporting_app/
│       ├── __main__.py
│       ├── main.py
│       ├── config/
│       ├── domains/
│       ├── models/
│       ├── services/
│       └── gui/
├── tests/                      # Pruebas unitarias (si están presentes en tu rama)
└── .github/
    └── workflows/
        └── ci.yml              # CI en GitHub Actions (Windows + Python 3.11/3.12)
```

---

## Pruebas

Si existe la carpeta `tests/` con archivos `test_*.py`:

```bash
python -m unittest discover -s tests -p "test_*.py"
```

El workflow **CI** en `.github/workflows/ci.yml` ejecuta compilación byte y un *smoke test* de importación en **Windows**.

---

## Documentación adicional

| Recurso | Contenido |
|---------|-----------|
| [`RESUMEN_SISTEMA.md`](RESUMEN_SISTEMA.md) | Arquitectura, workers, tablas de módulos y servicios. |
| [`img/README.md`](img/README.md) | Notas sobre recursos gráficos si aplica. |

### Capturas de pantalla (sugerido para GitHub)

Para mejorar la presentación del repositorio, puedes añadir capturas en `docs/images/` o `img/screenshots/` y enlazarlas aquí, por ejemplo:

```markdown
![Ventana principal](docs/images/main-window.png)
```

*(Crea la carpeta y sube tus PNG cuando las tengas.)*

---

## Repositorio en GitHub (presentación)

Tras crear el repositorio en GitHub:

1. **Nombre y descripción** — Usa un título claro; la descripción corta puede ser: *«Escritorio PyQt6 para pipelines Reporting/Workforce, Excel, Word, PDF y entrega por correo.»*
2. **Temas (*topics*)** — En *About* → *Settings*, añade etiquetas para que otros te encuentren, por ejemplo:

   `python` `pyqt6` `pandas` `openpyxl` `desktop` `windows` `reporting` `excel` `power-bi` `pdf` `data-pipeline`

3. **Badge de CI** — Sustituye en la cabecera de este README las cadenas `OWNER/REPO` por tu usuario u organización y el nombre real del repo (por ejemplo `mi-org/reporting-toolkit`).
4. **About** — Activa *Releases* cuando publiques versiones; puedes enlazar el ejecutable `reporting_app.exe` como artefacto o notas de cada release.

---

## Contribuir

1. **Fork** y rama desde `main` / `master`.
2. Cambios acotados y mensajes de commit claros.
3. Ejecuta `python -m compileall -q src app.py` y las pruebas si existen.
4. Abre un **Pull Request** describiendo el cambio y el entorno probado (versión de Windows / Python).

---

## Licencia

Especifica aquí la licencia del proyecto (por ejemplo MIT, Apache-2.0, o “todos los derechos reservados”).  
Si aún no has elegido una, consulta [choosealicense.com](https://choosealicense.com/) y añade un archivo `LICENSE` en la raíz; luego actualiza este apartado y, si quieres, un badge:

```markdown
[![License](https://img.shields.io/badge/license-MIT-blue.svg)](LICENSE)
```

---

<div align="center">

**Versión del paquete:** `0.1.0` (ver `pyproject.toml`)

Hecho con enfoque en productividad local y datos reproducibles.

</div>
