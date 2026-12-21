import re
from pathlib import Path
import pandas as pd

# Expresión regular para etiquetas ADIF: <nombre:longitud> o <nombre:longitud:tipo>
TAG_PATTERN = re.compile(r"<([^:>]+):(\d+)(?::[^>]*)?>", re.IGNORECASE)

# Orden sugerido de las columnas principales al inicio
COLUMN_ORDER = [
    "qso_date", "time_on", "qso_date_off", "time_off",
    "call", "station_callsign", "band", "freq", "band_rx", "freq_rx",
    "mode", "rst_sent", "rst_rcvd", "tx_pwr", "distance",
    "name", "email", "qth", "state", "country", "cont", "dxcc",
    "cqz", "ituz", "iota", "gridsquare", "lat", "lon",
    "qsl_sent", "qsl_rcvd", "qsl_via",
    "eqsl_qsl_sent", "eqsl_qsl_rcvd", "lotw_qsl_sent", "lotw_qsl_rcvd",
    "my_name", "my_city", "my_state", "my_country", "my_cq_zone",
    "my_itu_zone", "my_iota", "my_gridsquare", "my_lat", "my_lon",
    "app_qrzlog_logid", "app_qrzlog_status", "app_qrzlog_qsldate",
    "qrzcom_qso_upload_date", "qrzcom_qso_upload_status",
    "qrzcom_qso_download_date", "qrzcom_qso_download_status",
]

def parse_adi_file(file_path: Path) -> list[dict]:
    """Lee un archivo .adi y devuelve una lista de diccionarios (un dict por QSO)."""
    content = file_path.read_text(encoding="utf-8", errors="replace")
    # Separar el encabezado (<eoh>) del cuerpo de registros
    body = re.split(r"<eoh>", content, flags=re.IGNORECASE)[-1]
    raw_records = re.split(r"<eor>", body, flags=re.IGNORECASE)

    records = []
    for raw in raw_records:
        raw = raw.strip()
        if not raw:
            continue
        rec = {"archivo_origen": file_path.name}
        pos = 0
        while pos < len(raw):
            match = TAG_PATTERN.search(raw, pos)
            if not match:
                break
            field = match.group(1).lower()
            length = int(match.group(2))
            start = match.end()
            value = raw[start:start + length].strip()
            rec[field] = value
            pos = start + length
        if len(rec) > 1:
            records.append(rec)
    return records

def convert_folder_to_excel(input_folder: str, output_excel: str) -> None:
    """Convierte todos los archivos .adi de una carpeta a un único archivo Excel."""
    folder = Path(input_folder)
    adi_files = sorted(folder.glob("*.adi"))
    if not adi_files:
        print(f"No se encontraron archivos .adi en: {folder.resolve()}")
        return

    all_records = []
    for adi_file in adi_files:
        file_records = parse_adi_file(adi_file)
        print(f"Procesado: {adi_file.name} ({len(file_records)} registros)")
        all_records.extend(file_records)

    df = pd.DataFrame(all_records)

    # Ordenar columnas: primero las conocidas, luego cualquier campo nuevo que aparezca
    ordered_cols = ["archivo_origen"] + [c for c in COLUMN_ORDER if c in df.columns]
    extra_cols = sorted([c for c in df.columns if c not in ordered_cols])
    df = df[ordered_cols + extra_cols]

    # Exportar a Excel con formato básico de ancho de columna
    with pd.ExcelWriter(output_excel, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="QSOs")
        ws = writer.sheets["QSOs"]
        ws.auto_filter.ref = ws.dimensions
        ws.freeze_panes = "A2"
        for col_cells in ws.columns:
            max_len = max(len(str(cell.value or "")) for cell in col_cells)
            ws.column_dimensions[col_cells[0].column_letter].width = min(max_len + 2, 45)

    print(f"\nArchivo generado correctamente: {output_excel} ({len(df)} registros totales)")

if __name__ == "__main__":
    # Ajustá estas rutas según tu carpeta local
    CARPETA_ENTRADA = "./adi_files"
    ARCHIVO_SALIDA = "qsl_logbook.xlsx"
    convert_folder_to_excel(CARPETA_ENTRADA, ARCHIVO_SALIDA)
