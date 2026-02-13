# Generador de Reporte de Balanzas (Aula24 Pipeline)

Este programa automatiza el procesamiento de balanzas contables, comparando registros de archivos Excel contra un catálogo de cuentas y generando un reporte agrupado y estilizado.

## 📋 Funcionalidades Principales

El pipeline se divide en tres módulos principales:

1.  **Carga de Catálogo (Módulo 1)**:
    *   Lee un archivo JSON con la estructura de cuentas (`Cuenta`, `NombreCuenta`, `Agrupacion`).
    *   Prepara un diccionario en memoria para búsquedas rápidas.

2.  **Importación y Limpieza (Módulo 2)**:
    *   Importa archivos de balanza en formato Excel (`.xlsx`).
    *   Normaliza encabezados y limpia datos (elimina filas vacías, valida columnas requeridas).
    *   Convierte los datos a formato JSON intermedio en la carpeta `data/balanzas`.

3.  **Agrupación y Reporte (Módulo 3)**:
    *   Cruza la información de las balanzas con el catálogo.
    *   Agrupa los registros por **Fecha** (Periodo) y **Agrupación** (ej. Caja, Bancos).
    *   Genera un archivo Excel final con formato profesional (colores corporativos, bordes, totales).

## 🚀 Instalación

1.  Asegúrate de tener Python 3.8+ instalado.
2.  Instala las dependencias necesarias ejecutando:

```bash
pip install -r requirements.txt
```

*Las dependencias principales son `pandas` para el manejo de datos y `openpyxl` para la generación de Excel.*

## 💻 Uso

Para ejecutar el programa, utiliza el siguiente comando desde la terminal:

```bash
python aula24_pipeline.py --catalog <ruta_al_catalogo> --import-xlsx <ruta_a_balanza> --build-excel --out <ruta_salida>
```

### Argumentos:

*   `--catalog`: (Requerido) Ruta al archivo JSON del catálogo de cuentas.
*   `--import-xlsx`: (Opcional) Uno o más archivos Excel de balanza para importar.
*   `--build-excel`: (Flag) Indica que se debe construir el reporte final.
*   `--out`: (Opcional) Ruta y nombre del archivo Excel de salida (default: `data/output/balanzas_agrupadas.xlsx`).
*   `--clean-balanzas`: (Flag) Borra los archivos JSON temporales antes de procesar.
*   `--versioned`: (Flag) Agrega timestamp a los archivos intermedios para auditoría.

### Ejemplo de Ejecución:

```bash
python aula24_pipeline.py --catalog data/catalogo/catalogo_cuentas.json --import-xlsx data/input/balanza_2024.xlsx --build-excel --out data/output/balanzas_agrupadas.xlsx
```

## 📂 Estructura de Salida

El Excel generado (`balanzas_agrupadas.xlsx`) tendrá:
*   Una hoja por cada periodo (Fecha).
*   Tablas separadas por Agrupación.
*   **Totales calculados** por grupo.
*   Estilos visuales:
    *   **Encabezados**: Azul oscuro (`#1F4E78`) con texto blanco.
    *   **Agrupaciones**: Gris claro (`#E7E6E6`) y negrita.
    *   **Filas**: Alternancia de colores (banding) para facilitar la lectura.
    *   **Totales**: Gris más oscuro (`#D9D9D9`) con bordes definidos.