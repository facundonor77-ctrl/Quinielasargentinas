from datetime import datetime, timedelta, timezone
import json
import os
import re
import time
import urllib3
import requests
from bs4 import BeautifulSoup
import openpyxl

urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

RUTA_EXCEL = "cabezas_quiniela_2025_2026.xlsx"
RUTA_JS = "datos_quiniela.js"

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
        "Chrome/124.0.0.0 Safari/537.36"
    ),
    "Accept-Language": "es-AR,es;q=0.9",
}

DIAS_ES = ["Lunes", "Martes", "Miércoles", "Jueves", "Viernes", "Sábado"]
ORDEN_TURNOS = ["previa", "primera", "matutina", "vespertina", "nocturna"]
JURISDICCIONES = ["Nacional", "Provincia", "Entre Ríos"]
TZ_AR = timezone(timedelta(hours=-3))


def normalizar_numero(valor):
    if valor is None:
        return ""
    limpio = re.sub(r"\D", "", str(valor).strip())
    if len(limpio) == 4:
        return limpio
    return ""


def detectar_jurisdiccion(texto):
    h = texto.lower().strip()
    if "ciudad" in h or "ex-nacional" in h or ("nacional" in h and "buenos aires" not in h):
        return "Nacional"
    if "buenos aires" in h or "provincia" in h:
        return "Provincia"
    if "entre" in h and ("rios" in h or "ríos" in h):
        return "Entre Ríos"
    return None


def detectar_turno(texto):
    t = texto.lower()
    if "turista" in t or "plus" in t or "extra" in t or "revancha" in t:
        return -1
    for idx, clave in enumerate(ORDEN_TURNOS):
        if clave in t:
            return idx
    return -1


def obtener_ruta1000(fecha_dt):
    fecha_q = fecha_dt.strftime("%Y_%m_%d")
    url = f"https://www.ruta1000.com.ar/index2008.php?FechaAlMinuto={fecha_q}"
    datos = {jur: ["", "", "", "", ""] for jur in JURISDICCIONES}
    try:
        r = requests.get(url, headers=HEADERS, timeout=20, verify=False)
        if r.status_code != 200:
            print(f"  [ruta1000] HTTP {r.status_code} para {fecha_q}")
            return datos

        html = r.content.decode("latin-1", errors="replace")
        soup = BeautifulSoup(html, "html.parser")

        # Buscar en el texto plano por bloque: "QUINIELA ... <TURNO> ... 1º XXXX"
        texto = soup.get_text("\n")
        lineas = [ln.strip() for ln in texto.splitlines() if ln.strip()]

        for i, ln in enumerate(lineas):
            low = ln.lower()
            if "quiniela" not in low:
                continue
            jur = detectar_jurisdiccion(low)
            if not jur:
                continue

            # Mirar las líneas cercanas para encontrar el turno y el "1º"
            bloque = " ".join(lineas[i : i + 8])
            t_idx = detectar_turno(bloque)
            if t_idx == -1 or datos[jur][t_idx]:
                continue

            # Buscar estrictamente el 1º premio de 4 cifras (ej: "1º 5076" o "1° 5076")
            m = re.search(r"1\s*[º°o]\s*(\d{4})\b", bloque)
            if m:
                datos[jur][t_idx] = m.group(1)

        # Respaldo directo en celdas "1º" si alguna faltó
        if not any(any(v for v in datos[j]) for j in JURISDICCIONES):
            for tr in soup.find_all("tr"):
                celdas = [c.get_text(" ", strip=True) for c in tr.find_all(["th", "td"], recursive=False)]
                if len(celdas) < 2:
                    continue
                head = celdas[0].lower()
                if "quiniela" not in head:
                    continue
                jur = detectar_jurisdiccion(head)
                t_idx = detectar_turno(head)
                if not jur or t_idx == -1 or datos[jur][t_idx]:
                    continue
                for c in celdas[1:3]:
                    m = re.search(r"1\s*[º°o]\s*(\d{4})\b", c)
                    if m:
                        datos[jur][t_idx] = m.group(1)
                        break

    except Exception as e:
        print(f"  [ruta1000] Error {fecha_q}: {e}")
    return datos


def recalcular_estadisticas(wb):
    ws = wb["Cabezas_Ultimo_Ano"]
    conteo = {f"{i:02d}": 0 for i in range(100)}
    atraso = {f"{i:02d}": 0 for i in range(100)}
    total = 0

    for fila in ws.iter_rows(min_row=2, values_only=True):
        if not fila or len(fila) < 8:
            continue
        for num in fila[3:8]:
            num_str = normalizar_numero(num)
            if num_str:
                ult2 = num_str[-2:]
                total += 1
                conteo[ult2] += 1
                for k in atraso:
                    atraso[k] = 0 if k == ult2 else atraso[k] + 1

    if "Frecuencias_00_99" in wb.sheetnames:
        del wb["Frecuencias_00_99"]
    ws_stats = wb.create_sheet(title="Frecuencias_00_99")
    ws_stats.append(["Numero (2 cifras)", "Veces a la cabeza", "Atraso (sorteos sin salir)", "Porcentaje (%)"])
    for num_2 in sorted(conteo.keys()):
        veces = conteo[num_2]
        pct = round((veces / total) * 100, 2) if total > 0 else 0
        ws_stats.append([num_2, veces, atraso[num_2], pct])
    return total


def exportar_js(wb, ahora_ar):
    ws = wb["Cabezas_Ultimo_Ano"]
    registros = []
    for fila in ws.iter_rows(min_row=2, values_only=True):
        if not fila or not fila[0] or not fila[2]:
            continue
        fecha = str(fila[0]).strip()
        dia = str(fila[1]).strip() if fila[1] else ""
        jur = str(fila[2]).strip()
        turnos = [normalizar_numero(v) for v in (fila[3:8] if len(fila) >= 8 else [])]
        while len(turnos) < 5:
            turnos.append("")
        registros.append({
            "fecha": fecha,
            "dia": dia,
            "jurisdiccion": jur,
            "turnos": turnos[:5],
        })

    timestamp = ahora_ar.strftime("%Y-%m-%d %H:%M")
    contenido = (
        f'window.QUINIELA_UPDATED_AT = "{timestamp}";\n'
        f"window.QUINIELA_DATA = {json.dumps(registros, ensure_ascii=False)};\n"
    )
    with open(RUTA_JS, "w", encoding="utf-8") as f:
        f.write(contenido)


def main():
    ahora_ar = datetime.now(TZ_AR)

    if os.path.exists(RUTA_EXCEL):
        wb = openpyxl.load_workbook(RUTA_EXCEL)
        ws = wb["Cabezas_Ultimo_Ano"]
    else:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Cabezas_Ultimo_Ano"
        ws.append(["Fecha", "Dia", "Jurisdiccion", "Previa", "Primera", "Matutina", "Vespertina", "Nocturna"])

    indice_filas = {}
    for row_idx in range(2, ws.max_row + 1):
        f_val = ws.cell(row=row_idx, column=1).value
        j_val = ws.cell(row=row_idx, column=3).value
        if not f_val or not j_val:
            continue
        indice_filas[(str(f_val).strip(), str(j_val).strip())] = row_idx

    # Re-descargar limpio desde 2026-12-26 hasta hoy para corregir los "2026" y Nocturna mal cargada
    fecha_actual = datetime(2026, 12, 26).date()
    cambios = 0

    while fecha_actual <= ahora_ar.date():
        if fecha_actual.weekday() != 6:
            fecha_str = fecha_actual.strftime("%Y-%m-%d")
            dia_nombre = DIAS_ES[fecha_actual.weekday()]

            print(f"Buscando {fecha_str} ({dia_nombre})...")
            datos_r1000 = obtener_ruta1000(fecha_actual)

            for jur in JURISDICCIONES:
                row_idx = indice_filas.get((fecha_str, jur))
                nuevos = datos_r1000[jur]

                if row_idx:
                    previos = [normalizar_numero(ws.cell(row=row_idx, column=c).value) for c in range(4, 9)]
                    if nuevos != previos:
                        for i in range(5):
                            ws.cell(row=row_idx, column=4 + i, value=nuevos[i])
                        cambios += 1
                else:
                    ws.append([fecha_str, dia_nombre, jur] + nuevos)
                    indice_filas[(fecha_str, jur)] = ws.max_row
                    cambios += 1

                print(f"  {jur}: {nuevos}")
            time.sleep(0.25)

        fecha_actual += timedelta(days=1)

    total = recalcular_estadisticas(wb)
    wb.save(RUTA_EXCEL)
    exportar_js(wb, ahora_ar)
    print(f"Listo. Cambios aplicados: {cambios} | Total de cabezas: {total}")


if __name__ == "__main__":
    main()
