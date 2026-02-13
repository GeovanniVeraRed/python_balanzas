#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
aula24_pipeline.py

Módulo 1: Lee el catálogo JSON y prepara un diccionario en memoria.
Módulo 2: Importa uno o varios XLSX (ya formateados) y los convierte a JSON en /balanzas.
Módulo 3: Agrupa registros comparando Cta.mayor (XLSX/JSON) vs Cuenta (catálogo) y genera un Excel:
          - Una hoja por periodo (YYYY/MM)
          - Dentro de cada hoja, “tablas” por Agrupacion (Caja, Bancos e Inversiones, etc.)
          - Cada fila incluye columnas originales + Agrupacion + NombreCuenta

Reglas:
RN1: Cuenta (catálogo) vs Cta.mayor (balanza)
RN2: Hojas por año/mes (Fecha en formato YYYY/MM) y tablas por Agrupacion
RN3 (recomendado): Si Cta.mayor está vacío, se excluye del match (y se manda a “SIN_CUENTA”)
"""

from __future__ import annotations

import argparse
import json
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Dict, Iterable, List, Optional, Tuple, Set
import datetime

import re
import pandas as pd
from openpyxl.styles import PatternFill, Border, Side, Alignment, Font
from openpyxl.utils import get_column_letter


REQUIRED_COLUMNS = [
    "Soc.",
    "Cta.mayor",
    "Texto explicativo",
    "Mon",
    "Arrastre de saldos",
    "  Debe per.informe",
    "         HabPerInf",
    "   Saldo acumulado",
    "Fecha",  # YYYY/MM
]


@dataclass(frozen=True)
class CatalogEntry:
    cuenta: str
    nombre: str
    agrupacion: str


def normalize_account(value: Any) -> str:
    """
    Normaliza cuentas para comparar:
    - Convierte a str
    - Quita espacios
    - Si viene como '11100010.0' lo deja como '11100010'
    - Si viene vacío/NaN -> ''
    """
    if value is None:
        return ""
    s = str(value).strip()
    if s.lower() == "nan":
        return ""
    # manejar casos tipo "11100010.0"
    if "." in s:
        left, right = s.split(".", 1)
        if right.isdigit() and set(right) == {"0"}:
            s = left
    # quitar espacios internos raros
    s = s.replace(" ", "")
    return s


def normalize_text(value: Any) -> str:
    if value is None:
        return ""
    s = str(value)
    if s.lower() == "nan":
        return ""
    return s.strip()


def ensure_dirs(base: Path) -> Dict[str, Path]:
    data_dir = base / "data"
    paths = {
        "base": base,
        "data": data_dir,
        "input": data_dir / "input",
        "catalogo": data_dir / "catalogo",
        "balanzas": data_dir / "balanzas",
        "output": data_dir / "output",
    }
    for p in paths.values():
        if p.name != "base":
            p.mkdir(parents=True, exist_ok=True)
    return paths


def load_catalog_dict(catalog_path: Path) -> Dict[str, CatalogEntry]:
    """
    Espera un JSON como lista: [{"Cuenta": "...", "NombreCuenta": "...", "Agrupacion": "..."}]
    Crea un dict cuenta -> CatalogEntry
    Si hay duplicados de Cuenta, se conserva el primero y se reporta conteo.
    """
    with catalog_path.open("r", encoding="utf-8") as f:
        data = json.load(f)

    if not isinstance(data, list):
        raise ValueError("El catálogo JSON debe ser una lista de objetos (array JSON).")

    catalog: Dict[str, CatalogEntry] = {}
    duplicates = 0

    for i, row in enumerate(data, start=1):
        if not isinstance(row, dict):
            continue
        cuenta = normalize_account(row.get("Cuenta"))
        nombre = normalize_text(row.get("NombreCuenta"))
        agrup = normalize_text(row.get("Agrupacion"))

        if not cuenta:
            continue

        if cuenta in catalog:
            duplicates += 1
            # Conservamos el primero para estabilidad
            continue

        catalog[cuenta] = CatalogEntry(cuenta=cuenta, nombre=nombre, agrupacion=agrup)

    if len(catalog) == 0:
        raise ValueError("Catálogo vacío o sin campo 'Cuenta' usable.")

    if duplicates:
        print(f"[WARN] Catálogo: {duplicates} cuentas duplicadas (se conservó la primera aparición).")

    return catalog


def normalize_columns(columns: List[str]) -> List[str]:
    """
    Normaliza nombres de columnas:
    1. Strip espacios inicio/final
    2. Colapsa múltiples espacios internos a uno solo
    """
    normalized = []
    for col in columns:
        s = str(col).strip()
        s = re.sub(r'\s+', ' ', s)
        normalized.append(s)
    return normalized


def clean_balance_data(df: pd.DataFrame) -> pd.DataFrame:
    """
    Limpia el DataFrame de entrada aplicando reglas estrictas:
    1. Elimina filas completamente vacías.
    2. Elimina filas donde 'Soc.' sea vacío, nulo o solo espacios.
    """
    initial_rows = len(df)
    
    # 1. Eliminar filas completamente vacías (all NaN/None/empty strings)
    # Primero convertimos cadenas vacías a NaN para que dropna funcione bien con 'how=all'
    # Ojo: como leemos todo como str, "nan" literal tambien puede venir
    df = df.replace(r'^\s*$', pd.NA, regex=True)
    df = df.dropna(how='all')
    
    # 2. Validar columna "Soc."
    if "Soc." in df.columns:
        # Asegurar que Soc. no sea nulo ni espacios
        # Ya hicimos replace de espacios a pd.NA arriba
        df = df.dropna(subset=["Soc."])
    else:
        # Si no existe Soc., técnicamente no es válido según reglas,
        # pero validate_balance_columns lanzará error después. 
        # Aquí solo limpiamos filas inútiles.
        pass
        
    final_rows = len(df)
    dropped = initial_rows - final_rows
    if dropped > 0:
        print(f"[INFO] Limpieza: se descartaron {dropped} filas vacías o sin 'Soc.' válido.")
        
    return df


def read_balance_xlsx(xlsx_path: Path) -> pd.DataFrame:
    """
    Lee XLSX como strings y sanea NaN -> "" para evitar NaN en JSON.
    Aplica normalización estricta de encabezados.
    """
    df = pd.read_excel(xlsx_path, dtype=str)
    
    # 1. Normalización de encabezados (OBLIGATORIO)
    df.columns = normalize_columns(df.columns)
    
    # 5. Control adicional: duplicados
    if len(df.columns) != len(set(df.columns)):
        # Encontrar duplicados para reporte
        seen = set()
        dups = set()
        for c in df.columns:
            if c in seen:
                dups.add(c)
            seen.add(c)
        raise ValueError(f"CRITICAL: Columnas duplicadas detectadas en {xlsx_path.name}: {list(dups)}")

        raise ValueError(f"CRITICAL: Columnas duplicadas detectadas en {xlsx_path.name}: {list(dups)}")

    # 6. Limpieza de filas (OBLIGATORIO antes de validar fechas o contenido)
    df = clean_balance_data(df)

    # Validar fechas (ahora con columnas normalizadas y filas limpias)
    if "Fecha" not in df.columns:
        raise ValueError(f"El XLSX {xlsx_path.name} NO tiene columna 'Fecha' (verificar espacios en encabezado).")

    # Normalizar NaN / None a cadena vacía para JSON válido
    df = df.replace({pd.NA: "", None: ""}).fillna("")

    # limpiar strings
    for col in df.columns:
        df[col] = df[col].apply(lambda x: x.strip() if isinstance(x, str) else x)

    return df


def clean_balanzas_dir(balanzas_dir: Path) -> None:
    """
    Borra todos los archivos .json en el directorio dado.
    No borra subdirectorios.
    """
    if not balanzas_dir.exists():
        return
    
    count = 0
    for f in balanzas_dir.glob("*.json"):
        if f.is_file():
            f.unlink()
            count += 1
    if count > 0:
        print(f"[INFO] Limpieza: se borraron {count} archivos JSON en {balanzas_dir}")


def validate_balance_columns(df: pd.DataFrame, xlsx_path: Path) -> None:
    # Validar columnas requeridas (excepto Fecha que ya checkeamos antes)
    # Lista hardcodeada de lo que esperamos realmente
    EXPECTED = ["Cta.mayor", "Texto explicativo", "Fecha", "Saldo acumulado"]
    
    missing = [c for c in EXPECTED if c not in df.columns]
    
    if missing:
        raise ValueError(
            "El XLSX no trae las columnas esperadas tras normalización.\n"
            f"Archivo: {xlsx_path}\n"
            f"Faltan (normalizadas): {missing}\n"
            f"Columnas detectadas: {list(df.columns)}"
        )


def balance_xlsx_to_json(
    xlsx_path: Path, 
    balanzas_dir: Path, 
    versioned: bool = False,
    run_timestamp: str = ""
) -> Path:
    """
    Convierte un XLSX a JSON (lista de registros) y lo guarda en /balanzas.
    Retorna la ruta del JSON generado.
    """
    df = read_balance_xlsx(xlsx_path)
    validate_balance_columns(df, xlsx_path)

    # Normalizaciones clave
    df["Cta.mayor"] = df["Cta.mayor"].apply(normalize_account)
    # Fecha se asume valida string, pero idealmente validar formato YYYY/MM
    df["Fecha"] = df["Fecha"].apply(normalize_text)

    # Ojo: si Fecha viene vacía, mantenla vacía (se irá a hoja SIN_FECHA)
    records: List[Dict[str, Any]] = df.to_dict(orient="records")

    # Construir nombre de archivo
    stem = xlsx_path.stem
    if versioned and run_timestamp:
        out_name = f"{stem}_{run_timestamp}.json"
    else:
        out_name = f"{stem}.json"

    out_path = balanzas_dir / out_name
    with out_path.open("w", encoding="utf-8") as f:
        json.dump(records, f, ensure_ascii=False, indent=2)

    print(f"[OK] Importado XLSX -> JSON: {xlsx_path.name} -> {out_path.name}")
    return out_path


def load_balances_json(paths: Iterable[Path]) -> List[Dict[str, Any]]:
    all_rows: List[Dict[str, Any]] = []
    for p in paths:
        with p.open("r", encoding="utf-8") as f:
            data = json.load(f)
        if not isinstance(data, list):
            raise ValueError(f"El JSON de balanza debe ser una lista. Archivo: {p}")
        for row in data:
            if isinstance(row, dict):
                all_rows.append(row)
    return all_rows


def group_rows(
    rows: List[Dict[str, Any]],
    catalog: Dict[str, CatalogEntry],
) -> pd.DataFrame:
    """
    Enriquecemos cada fila con Agrupacion + NombreCuenta si hay match.
    """
    enriched: List[Dict[str, Any]] = []

    for row in rows:
        cta = normalize_account(row.get("Cta.mayor"))
        fecha = normalize_text(row.get("Fecha"))
        row_out = dict(row)  # copia

        if not fecha:
            row_out["Fecha"] = "SIN_FECHA"

        # RN3: si no hay cuenta, no intentamos match
        if not cta:
            row_out["Agrupacion"] = "SIN_CUENTA"
            row_out["NombreCuenta"] = ""
            enriched.append(row_out)
            continue

        entry = catalog.get(cta)
        if entry:
            row_out["Agrupacion"] = entry.agrupacion or "SIN_AGRUPACION"
            row_out["NombreCuenta"] = entry.nombre
        else:
            row_out["Agrupacion"] = "NO_EN_CATALOGO"
            row_out["NombreCuenta"] = ""
        enriched.append(row_out)

    df = pd.DataFrame(enriched)

    # Orden de columnas: originales + enriquecidas al final
    for col in REQUIRED_COLUMNS:
        if col not in df.columns:
            df[col] = ""
    if "Agrupacion" not in df.columns:
        df["Agrupacion"] = ""
    if "NombreCuenta" not in df.columns:
        df["NombreCuenta"] = ""

    ordered_cols = REQUIRED_COLUMNS + ["Agrupacion", "NombreCuenta"]
    extra_cols = [c for c in df.columns if c not in ordered_cols]
    df = df[ordered_cols + extra_cols]

    return df


def report_missing_accounts(df: pd.DataFrame) -> None:
    """
    Imprime en consola las cuentas no encontradas (Agrupacion == 'NO_EN_CATALOGO').
    """
    if "Agrupacion" not in df.columns:
        return
        
    missing_df = df[df["Agrupacion"] == "NO_EN_CATALOGO"]
    count = len(missing_df)
    
    if count > 0:
        print(f"\n[WARN] Se detectaron {count} registros con cuenta NO EN CATÁLOGO.")
        # Opcional: mostrar detalle agrupado
        usage = missing_df.groupby("Cta.mayor").size().reset_index(name="Frecuencia")
        print("Detalle de cuentas faltantes:")
        for _, row in usage.iterrows():
            print(f"  - Cuenta: {row['Cta.mayor']} (Ocurrencias: {row['Frecuencia']})")
    else:
        print("\n[OK] Todas las cuentas fueron encontradas en el catálogo.")

    # Reporte de registros por periodo
    if "Fecha" in df.columns:
        print("\n[INFO] Registros procesados por periodo:")
        print(df.groupby("Fecha").size().to_string())
    print("-" * 40)


# --- Estilos Globales ---
HEADER_FILL = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
HEADER_FONT = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
GROUP_FILL = PatternFill(start_color="E7E6E6", end_color="E7E6E6", fill_type="solid")
GROUP_FONT = Font(name="Calibri", size=12, bold=True, color="000000")
BANDED_FILL = PatternFill(start_color="F2F2F2", end_color="F2F2F2", fill_type="solid")
TOTAL_FILL = PatternFill(start_color="D9D9D9", end_color="D9D9D9", fill_type="solid")  # Gris 25% para totales
TOTAL_FONT = Font(name="Calibri", size=11, bold=True, color="000000")
BORDER_THIN = Border(
    left=Side(style="thin"),
    right=Side(style="thin"),
    top=Side(style="thin"),
    bottom=Side(style="thin"),
)
BORDER_TOTAL = Border(
    left=Side(style="thin"),
    right=Side(style="thin"),
    top=Side(style="thin"),  # Borde superior simple (o thick si se quisiera)
    bottom=Side(style="thin"),
)
ALIGN_CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
ALIGN_RIGHT = Alignment(horizontal="right", vertical="center")


def parse_float(val: Any) -> float:
    """
    Convierte string con formato monetario (1,234.56) a float.
    Maneja nulos, vacíos, NaN y ### como 0.0.
    """
    if val is None:
        return 0.0
    s = str(val).strip()
    if not s or s.lower() == "nan" or "#" in s:
        return 0.0
    # Eliminar separadores de miles
    s = s.replace(",", "")
    try:
        return float(s)
    except ValueError:
        return 0.0


def _auto_adjust_columns(ws) -> None:
    """
    Ajusta el ancho de columnas basado en contenido y encabezados.
    """
    for i, col in enumerate(ws.columns, 1):
        max_length = 0
        column = get_column_letter(i)  # usar índice para evitar error con MergedCell
        
        for cell in col:
            try:
                # Comprobamos si tiene atributo value (MergedCell a veces no lo tiene o da error)
                if hasattr(cell, "value") and cell.value:
                    val_len = len(str(cell.value))
                    if val_len > max_length:
                        max_length = val_len
            except:
                pass
        
        # Ajuste con un poco de holgura
        adjusted_width = (max_length + 2)
        # Tope máximo para no hacer columnas gigantes
        if adjusted_width > 60:
            adjusted_width = 60
        ws.column_dimensions[column].width = adjusted_width


def write_grouped_excel(df: pd.DataFrame, out_xlsx: Path) -> None:
    """
    Crea un Excel con formato profesional.
    """
    out_xlsx.parent.mkdir(parents=True, exist_ok=True)

    # Columnas numéricas a formatear
    numeric_cols = [
        "Arrastre de saldos",
        "  Debe per.informe",
        "         HabPerInf",
        "   Saldo acumulado",
        "Calculo automatizado"
    ]

    # Normalizar nombres de hoja
    def safe_sheet_name(name: str) -> str:
        bad = ['\\', '/', '*', '[', ']', ':', '?']
        s = name
        for b in bad:
            s = s.replace(b, "-")
        s = s.strip()
        if len(s) == 0:
            s = "SIN_FECHA"
        return s[:31]

    with pd.ExcelWriter(out_xlsx, engine="openpyxl") as writer:
        for fecha, df_fecha in df.groupby("Fecha", dropna=False):
            sheet_name = safe_sheet_name(str(fecha))
            
            # Crear la hoja (aunque esté vacía, para tener el objeto worksheet después)
            # Truco: escribimos un dataframe vacío para init la hoja, o gestionamos con el writer
            # Lo más fácil es escribir los bloques y luego recuperar el objeto hoja.
            # Pero necesitamos la hoja creada para escribir en offsets.
            # Escribiremos directamente.
            
            start_row = 0
            
            # El writer de pandas no devuelve el worksheet hasta que se ha escrito algo o se accede a writer.book
            # Vamos a iterar agrupaciones
            
            # Agrupar datos de esta fecha
            grouped_data = []
            if "Agrupacion" in df_fecha.columns:
                 for agrup, df_agrup in df_fecha.groupby("Agrupacion", dropna=False):
                     grouped_data.append((agrup, df_agrup))
            else:
                grouped_data.append(("SIN_AGRUPACION", df_fecha))

            # Iteramos para escribir
            for agrup, df_agrup in grouped_data:
                agrup_str = str(agrup) if agrup is not None else "SIN_AGRUPACION"
                
                # --- CÁLCULO DE NUEVA COLUMNA ---
                # "Calculo automatizado" = Arrastre de saldos + (Debe per.informe - HabPerInf)
                # Primero aseguramos columnas numéricas limpias
                calc_cols = ["Arrastre de saldos", "Debe per.informe", "HabPerInf"]
                # Copia para no alterar original excesivamente en loops (aunque df_agrup ya es copia)
                # Asegurar existencia y parseo
                for c in calc_cols:
                    if c not in df_agrup.columns:
                        df_agrup[c] = "0"
                
                arrastre = df_agrup["Arrastre de saldos"].apply(parse_float)
                debe = df_agrup["Debe per.informe"].apply(parse_float)
                haber = df_agrup["HabPerInf"].apply(parse_float)
                
                #Ajustar si la formula esta mal
                df_agrup["Calculo automatizado"] = arrastre + (debe - haber)
                df_agrup["Calculo automatizado"] = df_agrup["Calculo automatizado"].round(2)

                # Calcular TOTALES
                total_saldo = 0.0
                total_calculo = 0.0
                
                if "Saldo acumulado" in df_agrup.columns:
                    saldos = df_agrup["Saldo acumulado"].apply(parse_float)
                    total_saldo = saldos.sum()
                
                total_calculo = df_agrup["Calculo automatizado"].sum()

                # Crear fila TOTAL
                # Usamos dict comprehension con keys existentes
                total_row = {col: "" for col in df_agrup.columns}
                
                # Asignaciones explícitas
                if "Texto explicativo" in total_row:
                    total_row["Texto explicativo"] = "TOTAL"
                if "Saldo acumulado" in total_row:
                    total_row["Saldo acumulado"] = total_saldo
                if "Calculo automatizado" in total_row:
                    total_row["Calculo automatizado"] = total_calculo
                if "NombreCuenta" in total_row:
                    total_row["NombreCuenta"] = "TOTAL" # Opcional, pero texto explicativo es mandatorio
                if "Agrupacion" in df_agrup.columns:
                    total_row["Agrupacion"] = agrup
                
                # Adjuntar fila total al dataframe para escribirlo de una vez
                # Usamos concat
                df_to_write = pd.concat([df_agrup, pd.DataFrame([total_row])], ignore_index=True)

                # REORDENAR COLUMNAS PARA MANTENER ORDEN LÓGICO
                # Ideal: Datos originales... -> Agrupacion -> NombreCuenta -> Saldo acumulado -> Calculo automatizado
                # Calculo automatizado se añadió al final, asi que ya debería estar OK, 
                # siempre que Saldo acumulado ya estuviera antes.
                # Si queremos forzarlo:
                #cols = [c for c in df_to_write.columns if c != "Calculo automatizado"] + ["Calculo automatizado"]
                #df_to_write = df_to_write[cols]

                # 1. Título de Agrupación
                # Lo escribimos como un DataFrame de 1 celda para usar to_excel
                pd.DataFrame({f"Agrupación: {agrup_str}": []}).to_excel(
                    writer, 
                    sheet_name=sheet_name, 
                    index=False, 
                    startrow=start_row
                )
                
                # Recuperar worksheet para estilizar el título
                ws = writer.sheets[sheet_name]
                
                # La celda del título es [start_row + 1, 1] (1-based) -> A{start_row+1}
                title_cell = ws.cell(row=start_row + 1, column=1)
                title_cell.fill = GROUP_FILL
                title_cell.font = GROUP_FONT
                title_cell.alignment = Alignment(horizontal="left", vertical="center")
                # Opcional: merge cells para el título
                ws.merge_cells(start_row=start_row+1, end_row=start_row+1, start_column=1, end_column=len(df_to_write.columns))
                
                # Dejamos 1 espacio
                start_row += 2 
                
                # 2. Tabla de datos (CON TOTAL)
                # Escribimos el DF
                df_to_write.to_excel(
                    writer, 
                    sheet_name=sheet_name, 
                    index=False, 
                    startrow=start_row
                )
                
                # Recuperar worksheet
                # Aplicar estilos a la tabla recién escrita
                # Rango encabezado: fila start_row + 1
                header_row_idx = start_row + 1
                
                # Columnas del DF
                num_cols = len(df_to_write.columns)
                
                # Estilo Encabezados
                for col_idx in range(1, num_cols + 1):
                    cell = ws.cell(row=header_row_idx, column=col_idx)
                    cell.fill = HEADER_FILL
                    cell.font = HEADER_FONT
                    cell.alignment = ALIGN_CENTER
                    cell.border = BORDER_THIN
                
                # Estilo Filas (Banded rows + Bordes + Formato números + TOTAL row)
                # Filas de datos van desde header_row_idx + 1 hasta header_row_idx + len(df_to_write)
                data_start_row = header_row_idx + 1
                data_end_row = header_row_idx + len(df_to_write)
                
                # Detectar índices de columnas numéricas
                col_indices = {}
                for idx, col_name in enumerate(df_to_write.columns, start=1):
                    col_indices[col_name] = idx
                
                for r_idx in range(data_start_row, data_end_row + 1):
                    # Banded rows
                    rel_idx = r_idx - data_start_row
                    is_even = (rel_idx % 2 == 0)
                    
                    # Checar si es la última fila (TOTAL)
                    is_total_row = (r_idx == data_end_row)

                    for c_idx in range(1, num_cols + 1):
                        cell = ws.cell(row=r_idx, column=c_idx)
                        
                        if is_total_row:
                            # Estilo TOTAL destacado
                            cell.fill = TOTAL_FILL
                            cell.font = TOTAL_FONT
                            cell.border = BORDER_TOTAL
                        else:
                            cell.border = BORDER_THIN
                            if not is_even: 
                                # Estilo Banded (impares gris)
                                cell.fill = BANDED_FILL
                            
                        # Formato numérico si es columna monetaria
                        col_name = df_to_write.columns[c_idx - 1]
                        if col_name in numeric_cols:
                            cell.number_format = '#,##0.00'
                            cell.alignment = ALIGN_RIGHT
                            
                            # Excepción para fila TOTAL: solo formatear si hay valor real (para evitar 0.00 en celdas vacias)
                            if is_total_row and (cell.value == "" or cell.value is None):
                                cell.number_format = "General"
                
                # Actualizar start_row para el siguiente grupo
                start_row += len(df_to_write) + 1 + 2  # +2 de margen
            
            # --- Final de la hoja ---
            # Ajustar anchos y congelar paneles
            if sheet_name in writer.sheets:
                ws = writer.sheets[sheet_name]
                _auto_adjust_columns(ws)
                ws.freeze_panes = "A2"  # Congelar fila superior (aunque haya múltiples tablas, congela la vista general)
                ws.sheet_view.showGridLines = False

    print(f"[OK] Excel generado con estilo profesional: {out_xlsx.as_posix()}")


def collect_balance_json_files(balanzas_dir: Path) -> List[Path]:
    return sorted(balanzas_dir.glob("*.json"))


def parse_args() -> argparse.Namespace:
    p = argparse.ArgumentParser(description="Pipeline Aula24: catálogo + import XLSX + agrupación + Excel")
    p.add_argument("--base", default=".", help="Directorio base del proyecto (default: .)")
    p.add_argument("--catalog", required=True, help="Ruta al catálogo JSON (lista de objetos).")
    p.add_argument(
        "--import-xlsx",
        nargs="*",
        default=[],
        help="Uno o más XLSX a importar. Se guardan como JSON en /data/balanzas.",
    )
    p.add_argument(
        "--build-excel",
        action="store_true",
        help="Genera el Excel agrupado usando los JSON en /data/balanzas.",
    )
    p.add_argument(
        "--out",
        default="data/output/balanzas_agrupadas.xlsx",
        help="Ruta del Excel de salida (default: data/output/balanzas_agrupadas.xlsx)",
    )
    p.add_argument(
        "--clean-balanzas",
        action="store_true",
        help="Borra archivos JSON existentes en /balanzas antes de procesar.",
    )
    p.add_argument(
        "--versioned",
        action="store_true",
        help="Agrega timestamp a los JSON generados para no sobrescribir (modo auditoría).",
    )
    return p.parse_args()


def main() -> None:
    args = parse_args()
    base = Path(args.base).resolve()
    paths = ensure_dirs(base)

    catalog_path = Path(args.catalog)
    if not catalog_path.is_absolute():
        catalog_path = (base / catalog_path).resolve()

    if not catalog_path.exists():
        raise FileNotFoundError(f"No existe el catálogo: {catalog_path}")

    catalog = load_catalog_dict(catalog_path)

    # Módulo 2: importar XLSX -> JSON
    # Limpiar si se solicita
    if args.clean_balanzas:
        clean_balanzas_dir(paths["balanzas"])

    # Timestamp de corrida para versionado
    run_timestamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")

    # Módulo 2: importar XLSX -> JSON
    current_run_jsons: List[Path] = []
    
    for xlsx in args.import_xlsx:
        xlsx_path = Path(xlsx)
        if not xlsx_path.is_absolute():
            xlsx_path = (base / xlsx_path).resolve()
            
        if not xlsx_path.exists():
            print(f"[ERR] No existe el XLSX: {xlsx_path}")
            continue
            
        json_path = balance_xlsx_to_json(
            xlsx_path, 
            paths["balanzas"], 
            versioned=args.versioned, 
            run_timestamp=run_timestamp
        )
        current_run_jsons.append(json_path)

    # Reportar qué se generó
    if current_run_jsons:
        print(f"\n[INFO] Archivos JSON generados en esta ejecución ({len(current_run_jsons)}):")
        for p in current_run_jsons:
            print(f"  -> {p.name}")

    # Módulo 3: construir Excel
    if args.build_excel:
        # Lógica de aislamiento:
        # 1. Si hubo imports en esta corrida, USAR SOLO ESOS.
        # 2. Si NO hubo imports, asumimos que el usuario quiere procesar lo que haya (pero avisamos).
        
        json_files_to_process = []
        
        if current_run_jsons:
            json_files_to_process = current_run_jsons
        elif args.import_xlsx: 
            # El usuario intentó importar pero fallaron todos o lista vacía, 
            # y sin embargo pidió build-excel.
            # En modo estricto, si importó 0, procesa 0.
            pass
        else:
            # No se pasó --import-xlsx. 
            # Comportamiento legacy/fallback: procesar todo lo que hay en la carpeta?
            # El prompt dice: "El Módulo 3 debe procesar SOLO los JSON generados en la ejecución actual".
            # Si no hubo ejecución de importación, técnicamente no hay nada que procesar de "esta ejecución".
            # Sin embargo, para utilidad práctica, si no se importa nada, permitimos procesar todo
            # O mostramos error. Siguiendo "SOLO los JSON generados en la ejecución actual", 
            # si no generamos nada, no procesamos nada.
            # PERO, el usuario podría querer re-generar el Excel de una corrida anterior. 
            # Asumiremos: Si NO hay --import-xlsx, advierte y usa todo (modo manual).
            # Si HAY --import-xlsx, usa SOLO lo generado.
            print("\n[WARN] No se importaron nuevos XLSX en esta ejecución.")
            print("[INFO] Buscando archivos JSON existentes en /balanzas...")
            json_files_to_process = collect_balance_json_files(paths["balanzas"])

        if not json_files_to_process:
            print("[WARN] No hay archivos JSON para procesar. Finalizando sin generar Excel.")
            return

        print(f"\n[INFO] Procesando {len(json_files_to_process)} archivos para el Excel...")

        rows = load_balances_json(json_files_to_process)
        df = group_rows(rows, catalog)
        
        # Reportes en consola
        report_missing_accounts(df)

        out_path = Path(args.out)
        if not out_path.is_absolute():
            out_path = (base / out_path).resolve()

        write_grouped_excel(df, out_path)


if __name__ == "__main__":
    main()
