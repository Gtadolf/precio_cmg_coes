from datetime import datetime
from pathlib import Path
from urllib.parse import quote
import requests
import os
import pandas as pd


BASE = "https://www.coes.org.pe/portal/browser/download?url="

MESES_ES = {
    1: "01_ENERO",
    2: "02_FEBRERO",
    3: "03_MARZO",
    4: "04_ABRIL",
    5: "05_MAYO",
    6: "06_JUNIO",
    7: "07_JULIO",
    8: "08_AGOSTO",
    9: "09_SETIEMBRE",
    10: "10_OCTUBRE",
    11: "11_NOVIEMBRE",
    12: "12_DICIEMBRE",
}

MESES_NOMBRE_ARCHIVO = {
    1: "Enero",
    2: "Febrero",
    3: "Marzo",
    4: "Abril",
    5: "Mayo",
    6: "Junio",
    7: "Julio",
    8: "Agosto",
    9: "Setiembre",
    10: "Octubre",
    11: "Noviembre",
    12: "Diciembre",
}


def transformar_hoja(file_path, sheet_name):
    df = pd.read_excel(file_path, sheet_name=sheet_name, header=None)

    df = df.iloc[2:].reset_index(drop=True)

    header = df.iloc[0].copy()
    header.iloc[1] = "time"

    df = df.iloc[:, 1:]
    header = header.iloc[1:]

    df.columns = header
    df = df.iloc[1:].reset_index(drop=True)

    df = df.loc[:, ~df.columns.isna()]

    df_long = df.melt(
        id_vars=["time"],
        var_name="barra",
        value_name="val_costo_marginal"
    )

    df_long["time"] = pd.to_datetime(df_long["time"], errors="coerce")
    df_long["val_costo_marginal"] = pd.to_numeric(df_long["val_costo_marginal"], errors="coerce")

    return df_long


def revisar(carpeta):
    os.makedirs(carpeta, exist_ok=True)


def construir_ruta_coes_mensual(fecha: datetime) -> str:
    anio = fecha.year
    mes = fecha.month

    mes_carpeta = MESES_ES[mes]
    mes_archivo = MESES_NOMBRE_ARCHIVO[mes]

    archivo = f"RptCostoMarginal_{mes_archivo}.xlsx"

    ruta = (
        f"Operación/Costos Marginales CP/Revisados/{anio}/"
        f"{mes_carpeta}/"
        f"02_Reportes Costos Marginales CP/"
        f"Final/"
        f"{archivo}"
    )
    return ruta


def construir_url_coes_mensual(fecha: datetime) -> str:
    ruta = construir_ruta_coes_mensual(fecha)
    ruta_codificada = quote(ruta, safe="/")
    return BASE + ruta_codificada


def descargar_archivo(url: str, destino: Path, etiqueta: str, timeout: int = 60) -> bool:
    destino.parent.mkdir(parents=True, exist_ok=True)

    headers = {
        "User-Agent": "Mozilla/5.0",
        "Accept": "*/*",
    }

    try:
        with requests.get(url, headers=headers, stream=True, timeout=timeout) as r:
            if r.status_code != 200:
                print(f"[ERROR] {r.status_code} -> {url}")
                return False

            content_type = r.headers.get("Content-Type", "")
            if "html" in content_type.lower():
                print(f"[ERROR] El servidor devolvió HTML en vez de XLSX -> {url}")
                return False

            with open(destino, "wb") as f:
                for chunk in r.iter_content(chunk_size=8192):
                    if chunk:
                        f.write(chunk)

    except requests.RequestException as e:
        print(f"[ERROR] Falló la descarga -> {url} | detalle: {e}")
        return False

    if not destino.exists():
        print(f"[ERROR] No se creó el archivo: {destino}")
        return False

    size_bytes = destino.stat().st_size
    if size_bytes == 0:
        print(f"[WARN] Archivo vacío (0 bytes): {destino}. Se omite.")
        try:
            destino.unlink(missing_ok=True)
        except Exception:
            pass
        return False

    print(f"[OK] Descargado: {destino} ({size_bytes} bytes)")

    carpetas = ["Cmg_Barra", "Cmg_Ener", "Cmg_Cong", "descargas_coes"]
    for carpeta in carpetas:
        revisar(f"download/mes/{carpeta}")

    try:
        cmg_barra = transformar_hoja(destino, "Cmg_Barra")
        cmg_ener = transformar_hoja(destino, "Cmg_Ener")
        cmg_cong = transformar_hoja(destino, "Cmg_Cong")

        cmg_barra.to_csv(f"download/mes/Cmg_Barra/{etiqueta}.csv", index=False)
        cmg_ener.to_csv(f"download/mes/Cmg_Ener/{etiqueta}.csv", index=False)
        cmg_cong.to_csv(f"download/mes/Cmg_Cong/{etiqueta}.csv", index=False)

    except Exception as e:
        print(f"[ERROR] El archivo se descargó pero falló la transformación: {destino} | detalle: {e}")
        return False

    return True


def descargar_un_mes(fecha_str: str, carpeta_salida: str = "download/mes/descargas_coes") -> None:
    fecha = datetime.strptime(fecha_str, "%Y-%m-%d")
    url = construir_url_coes_mensual(fecha)

    nombre_archivo = f"RptCostoMarginal_{fecha.strftime('%Y%m')}.xlsx"
    destino = Path(carpeta_salida) / nombre_archivo
    etiqueta = fecha.strftime("%Y%m")

    print("URL generada:")
    print(url)

    ok = descargar_archivo(url, destino, etiqueta)
    if not ok:
        print(f"[WARN] No se pudo procesar el mes {fecha.strftime('%Y-%m')}")


def rango_meses(fecha_inicio: datetime, fecha_fin: datetime):
    actual = fecha_inicio.replace(day=1)
    fin = fecha_fin.replace(day=1)

    while actual <= fin:
        yield actual
        if actual.month == 12:
            actual = actual.replace(year=actual.year + 1, month=1, day=1)
        else:
            actual = actual.replace(month=actual.month + 1, day=1)


def descargar_rango_meses(
    fecha_inicio_str: str,
    fecha_fin_str: str,
    carpeta_salida: str = "download/mes/descargas_coes"
) -> None:
    fecha_inicio = datetime.strptime(fecha_inicio_str, "%Y-%m-%d")
    fecha_fin = datetime.strptime(fecha_fin_str, "%Y-%m-%d")

    if fecha_fin < fecha_inicio:
        raise ValueError("La fecha_fin no puede ser menor que fecha_inicio")

    for fecha in rango_meses(fecha_inicio, fecha_fin):
        url = construir_url_coes_mensual(fecha)
        nombre_archivo = f"RptCostoMarginal_{fecha.strftime('%Y%m')}.xlsx"
        destino = Path(carpeta_salida) / nombre_archivo
        etiqueta = fecha.strftime("%Y%m")

        print(f"\nProcesando mes {fecha.strftime('%Y-%m')}")
        print(url)

        ok = descargar_archivo(url, destino, etiqueta)
        if not ok:
            print(f"[WARN] Se omite {fecha.strftime('%Y-%m')} y se continúa con el siguiente mes.")
            continue


if __name__ == "__main__":
    # Un mes
    # descargar_un_mes("2026-01-01")

    # Rango de meses
    descargar_rango_meses("2025-01-01", "2026-12-31")