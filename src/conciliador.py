import csv
from datetime import datetime
from pathlib import Path
import re

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from pypdf import PdfReader


def obtener_rutas() -> tuple[Path, Path, Path]:
    base_dir = Path(__file__).resolve().parent.parent
    csv_path = base_dir / "data" / "datos_Ejemplo.csv"
    pdf_path = base_dir / "data" / "extracto ejemplo.pdf"
    salida_path = base_dir / "salida" / "reporte_conciliacion.xlsx"
    return csv_path, pdf_path, salida_path


def _parsear_monto(valor_raw: object) -> float | None:
    if valor_raw is None:
        return None
    texto = str(valor_raw).replace("$", "").strip()
    if not texto:
        return None

    # Corrige formato con coma decimal tipo "-140,000,00" presente en algunos extractos PDF
    if re.match(r"^-?\d{1,3}(?:,\d{3})+,\d{2}$", texto):
        entero, dec = texto.rsplit(",", 1)
        texto = f"{entero.replace(',', '')}.{dec}"
    else:
        texto = texto.replace(",", "")

    try:
        return round(float(texto), 2)
    except ValueError:
        return None


def _parsear_fecha(fecha_raw: object) -> str:
    if not fecha_raw:
        return ""
    texto = str(fecha_raw).strip()
    formatos = ("%d/%m/%Y", "%d-%m-%Y", "%Y-%m-%d", "%Y/%m/%d")
    for fmt in formatos:
        try:
            return datetime.strptime(texto, fmt).strftime("%Y-%m-%d")
        except ValueError:
            continue
    return ""


def _extraer_periodo_extracto(texto_pagina: str, anio_fallback: int = 2023) -> tuple[int, int]:
    m_desde = re.search(r"DESDE:\s*(\d{4})/(\d{2})/\d{2}", texto_pagina)
    m_hasta = re.search(r"HASTA:\s*(\d{4})/(\d{2})/\d{2}", texto_pagina)
    anio_inicio = int(m_desde.group(1)) if m_desde else anio_fallback
    anio_fin = int(m_hasta.group(1)) if m_hasta else anio_inicio
    return anio_inicio, anio_fin


def _construir_fecha_extracto(fecha_corta: str, anio_inicio: int, anio_fin: int) -> str:
    dia, mes = fecha_corta.split("/")
    anio = anio_inicio if int(mes) == 12 and anio_inicio < anio_fin else anio_fin
    return f"{int(dia):02d}/{int(mes):02d}/{anio}"


def cargar_movimientos(csv_path: Path) -> list[dict]:
    with csv_path.open(mode="r", encoding="utf-8-sig", newline="") as archivo:
        lector = csv.DictReader(archivo)
        return list(lector)


def cargar_extracto(pdf_path: Path) -> list[dict]:
    reader = PdfReader(pdf_path)
    registros: list[dict] = []
    anio_inicio, anio_fin = 2023, 2023

    # Acepta montos con o sin entero antes del decimal (ej. ".96", "2.02", "-140,000,00")
    patron_linea = re.compile(
        r"^(\d{1,2}/\d{1,2})\s+(.+?)\s+(-?(?:\d[\d,]*)?(?:[.,]\d{2}))\s+(-?(?:\d[\d,]*)?(?:[.,]\d{2}))$"
    )
    patron_fecha = re.compile(r"^\d{1,2}/\d{1,2}$")
    patron_num = re.compile(r"^-?(?:\d[\d,]*)?(?:[.,]\d{2})$")

    for num_pag, pagina in enumerate(reader.pages, start=1):
        texto = pagina.extract_text() or ""
        if num_pag == 1:
            anio_inicio, anio_fin = _extraer_periodo_extracto(texto)

        lineas = [l.strip() for l in texto.splitlines() if l.strip()]

        # 1. Lectura fila por fila (cuando pypdf mantiene la fila completa en una línea)
        filas_linea: list[dict] = []
        for linea in lineas:
            match = patron_linea.match(linea)
            if match:
                fecha_corta, desc, val_str, saldo_str = match.groups()
                filas_linea.append({
                    "fecha": _construir_fecha_extracto(fecha_corta, anio_inicio, anio_fin),
                    "referencia": "",
                    "descripcion": re.sub(r"\s+", " ", desc.strip()),
                    "valor": _parsear_monto(val_str),
                    "saldo_extracto": _parsear_monto(saldo_str),
                    "pagina": num_pag,
                })

        if filas_linea:
            registros.extend(filas_linea)
            continue

        # 2. Lectura por bloques de columna (cuando pypdf apila fechas, descripciones, valores y saldos)
        inicio = 0
        for idx, linea in enumerate(lineas):
            if "FECHA" in linea and "VALOR" in linea and "SALDO" in linea:
                inicio = idx + 1
                break

        cuerpo = lineas[inicio:]
        fechas: list[str] = []
        idx = 0
        while idx < len(cuerpo) and patron_fecha.match(cuerpo[idx]):
            fechas.append(_construir_fecha_extracto(cuerpo[idx], anio_inicio, anio_fin))
            idx += 1

        n = len(fechas)
        if n == 0:
            continue

        descs: list[str] = []
        while idx < len(cuerpo) and len(descs) < n:
            linea_actual = cuerpo[idx]
            idx += 1
            if linea_actual == "FIN ESTADO DE CUENTA":
                continue
            linea_limpia = linea_actual.replace("FIN ESTADO DE CUENTA", "").strip()
            if linea_limpia:
                descs.append(re.sub(r"\s+", " ", linea_limpia))

        if idx < len(cuerpo) and cuerpo[idx] == "FIN ESTADO DE CUENTA":
            idx += 1

        valores_raw = [
            cuerpo[k] for k in range(idx, min(idx + n, len(cuerpo))) if patron_num.match(cuerpo[k])
        ]
        saldos_raw = [
            cuerpo[k]
            for k in range(idx + n, min(idx + 2 * n, len(cuerpo)))
            if patron_num.match(cuerpo[k])
        ]

        for k in range(n):
            registros.append({
                "fecha": fechas[k],
                "referencia": "",
                "descripcion": descs[k] if k < len(descs) else "",
                "valor": _parsear_monto(valores_raw[k]) if k < len(valores_raw) else None,
                "saldo_extracto": _parsear_monto(saldos_raw[k]) if k < len(saldos_raw) else None,
                "pagina": num_pag,
            })

    return registros


def normalizar_registros(registros: list[dict], origen: str) -> list[dict]:
    normalizados: list[dict] = []
    for idx, fila in enumerate(registros, start=1):
        fecha_norm = _parsear_fecha(fila.get("fecha"))
        desc_limpia = re.sub(r"\s+", " ", str(fila.get("descripcion", "")).strip())
        desc_norm = desc_limpia.upper()
        valor_norm = _parsear_monto(fila.get("valor"))
        ref_norm = str(fila.get("referencia", "")).strip()

        normalizados.append({
            "fila_origen": idx,
            "origen": origen,
            "fecha_original": fila.get("fecha", ""),
            "referencia": ref_norm,
            "descripcion": desc_limpia,
            "valor_original": fila.get("valor", ""),
            "fecha_norm": fecha_norm,
            "desc_norm": desc_norm,
            "valor_norm": valor_norm,
            "pagina": fila.get("pagina", ""),
        })
    return normalizados


def conciliar_movimientos(
    mov_csv: list[dict], mov_ext: list[dict]
) -> tuple[list[dict], list[dict], list[dict]]:
    conciliados: list[dict] = []
    dif_contabilidad: list[dict] = []
    dif_extracto: list[dict] = []

    ext_usados: set[int] = set()
    csv_conciliados: set[int] = set()
    claves_conciliadas: set[tuple[str, float]] = set()

    # Regla actual de conciliación: coincidencia exacta en fecha y valor (1 a 1)
    # (En versiones posteriores se puede ampliar con concepto o tercero)
    for i_csv, m_csv in enumerate(mov_csv):
        if not m_csv["fecha_norm"] or m_csv["valor_norm"] is None:
            continue

        for i_ext, m_ext in enumerate(mov_ext):
            if i_ext in ext_usados:
                continue

            if (
                m_csv["fecha_norm"] == m_ext["fecha_norm"]
                and m_csv["valor_norm"] == m_ext["valor_norm"]
            ):
                ext_usados.add(i_ext)
                csv_conciliados.add(i_csv)
                claves_conciliadas.add((m_csv["fecha_norm"], m_csv["valor_norm"]))
                conciliados.append({
                    "fecha_norm": m_csv["fecha_norm"],
                    "valor_norm": m_csv["valor_norm"],
                    "referencia_csv": m_csv["referencia"],
                    "desc_csv": m_csv["descripcion"],
                    "desc_extracto": m_ext["descripcion"],
                    "pagina_extracto": m_ext["pagina"],
                })
                break

    # Partidas en contabilidad (CSV) sin contrapartida disponible en extracto
    for i_csv, m_csv in enumerate(mov_csv):
        if i_csv not in csv_conciliados:
            clave = (m_csv["fecha_norm"], m_csv["valor_norm"])
            observacion = (
                "Posible duplicado en contabilidad (fecha + valor ya conciliado)"
                if clave in claves_conciliadas
                else "En contabilidad y no en extracto (fecha + valor)"
            )
            dif_contabilidad.append({
                "fila_csv": m_csv["fila_origen"],
                "fecha_norm": m_csv["fecha_norm"],
                "referencia": m_csv["referencia"],
                "descripcion": m_csv["descripcion"],
                "valor_norm": m_csv["valor_norm"],
                "observacion": observacion,
            })

    # Partidas en extracto (PDF) sin contrapartida disponible en contabilidad
    for i_ext, m_ext in enumerate(mov_ext):
        if i_ext not in ext_usados:
            clave = (m_ext["fecha_norm"], m_ext["valor_norm"])
            observacion = (
                "Movimiento adicional en extracto (fecha + valor ya conciliado)"
                if clave in claves_conciliadas
                else "En extracto y no en contabilidad (fecha + valor)"
            )
            dif_extracto.append({
                "pagina_extracto": m_ext["pagina"],
                "fecha_norm": m_ext["fecha_norm"],
                "descripcion": m_ext["descripcion"],
                "valor_norm": m_ext["valor_norm"],
                "observacion": observacion,
            })

    return conciliados, dif_contabilidad, dif_extracto


def _escribir_hoja(ws, filas: list[dict], encabezados_fallback: list[str]) -> None:
    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True)

    encabezados = list(filas[0].keys()) if filas else encabezados_fallback
    ws.append(encabezados)
    ws.freeze_panes = "A2"

    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")

    for fila in filas:
        ws.append([fila.get(col, "") for col in encabezados])

    for col_idx, col_name in enumerate(encabezados, start=1):
        col_letter = ws.cell(row=1, column=col_idx).column_letter
        if "valor" in col_name or col_name == "diferencia":
            for row_idx in range(2, ws.max_row + 1):
                ws.cell(row=row_idx, column=col_idx).number_format = "#,##0.00"
        max_len = max(
            len(str(ws.cell(row=r, column=col_idx).value or ""))
            for r in range(1, ws.max_row + 1)
        )
        ws.column_dimensions[col_letter].width = min(max(max_len + 4, 14), 52)


def exportar_reporte(
    salida_path: Path,
    conciliados: list[dict],
    dif_contabilidad: list[dict],
    dif_extracto: list[dict],
) -> None:
    salida_path.parent.mkdir(parents=True, exist_ok=True)

    wb = Workbook()
    ws_conc = wb.active
    ws_conc.title = "Conciliados"
    _escribir_hoja(
        ws_conc,
        conciliados,
        ["fecha_norm", "valor_norm", "referencia_csv", "desc_csv", "desc_extracto", "pagina_extracto"],
    )

    ws_dif_cont = wb.create_sheet(title="Dif_Contabilidad")
    _escribir_hoja(
        ws_dif_cont,
        dif_contabilidad,
        ["fila_csv", "fecha_norm", "referencia", "descripcion", "valor_norm", "observacion"],
    )

    ws_dif_ext = wb.create_sheet(title="Dif_Extracto")
    _escribir_hoja(
        ws_dif_ext,
        dif_extracto,
        ["pagina_extracto", "fecha_norm", "descripcion", "valor_norm", "observacion"],
    )

    wb.save(salida_path)


def main() -> None:
    csv_path, pdf_path, salida_path = obtener_rutas()

    raw_csv = cargar_movimientos(csv_path)
    raw_ext = cargar_extracto(pdf_path)

    norm_csv = normalizar_registros(raw_csv, "csv")
    norm_ext = normalizar_registros(raw_ext, "extracto")

    conciliados, dif_contabilidad, dif_extracto = conciliar_movimientos(norm_csv, norm_ext)
    exportar_reporte(salida_path, conciliados, dif_contabilidad, dif_extracto)

    print("Conciliación completada.")
    print(f"- Movimientos CSV leídos:       {len(norm_csv)}")
    print(f"- Movimientos Extracto leídos:  {len(norm_ext)}")
    print(f"- Conciliados:                  {len(conciliados)}")
    print(f"- Diferencias en Contabilidad:  {len(dif_contabilidad)} (hoja 'Dif_Contabilidad')")
    print(f"- Diferencias en Extracto:      {len(dif_extracto)} (hoja 'Dif_Extracto')")
    print(f"- Reporte generado en:          {salida_path}")


if __name__ == "__main__":
    main()