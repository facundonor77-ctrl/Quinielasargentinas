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

SLUGS_QUINIELEANDO = {
    "Nacional": "nacional",
    "Provincia": "buenosaires",
    "Entre Ríos": "entrerios",
}


def normalizar_numero(valor):
    if valor is None:
        return ""
    limpio = re.sub(r"\D", "", str(valor).strip())
    if len(limpio) == 4:
        return limpio
    return ""


def detectar_turno(texto):
    t = texto.lower()
    if "turista" in t or "plus" in t or "extra" in t or "revancha" in t:
        return -1
    for idx, clave in enumerate(ORDEN_TURNOS):
        if clave in t:
            return idx
    return -1


def detectar_jurisdiccion(texto):
    h = texto.lower().strip()
    if ("ciudad" in h or "nacional" in h) and "buenos aires" not in h:
        return "Nacional"
    if "buenos aires" in h or "provincia" in h:
        return "Provincia"
    if "entre" in h and ("rios" in h or "ríos" in h):
        return "Entre Ríos"
    return None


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

        for tr in soup.find_all("tr"):
            celdas = [c.get_text(" ", strip=True) for c in tr.find_all(["th", "td"])]
            if len(celdas) < 6:
                continue
            jur = None
            idx_jur = -1
            for i in range(min(3, len(celdas))):
                texto = celdas[i].lower()
                if "quiniela" in texto and (
                    "ciudad" in texto or "nacional" in texto or "buenos aires" in texto or "entre r" in texto
                ):
                    jur = detectar_jurisdiccion(texto)
                    idx_jur = i
                    break
            if not jur:
                continue

            # Las 5 columnas siguientes a la columna de jurisdicción son Previa..Nocturna
            for t_idx in range(5):
                col = idx_jur + 1 + t_idx
                if col < len(celdas):
                    m = re.search(r"\b(\d{4})\b", celdas[col])
                    if m and not datos[jur][t_idx]:
                        datos[jur][t_idx] = m.group(1)
    except Exception as e:
        print(f"  [ruta1000] Error {fecha_q}: {e}")
    return datos


def obtener_quinielasargentinas(fecha_str):
    url = f"https://www.quinielasargentinas.com/resultados/{fecha_str}/"
    datos = {jur: ["", "", "", "", ""] for jur in JURISDICCIONES}
    try:
        r = requests.get(url, headers=HEADERS, timeout=15, verify=False)
        if r.status_code != 200:
            print(f"  [quinielasargentinas] HTTP {r.status_code} para {fecha_str}")
            return datos
        html = r.content.decode("utf-8", errors="replace")
        soup = BeautifulSoup(html, "html.parser")

        for tabla in soup.find_all("table"):
            filas = tabla.find_all("tr")
            if not filas:
                continue
            encabezados = [c.get_text(strip=True) for c in filas[0].find_all(["th", "td"])]
            mapa_cols = {}
            for col_idx, enc in enumerate(encabezados):
                jur = detectar_jurisdiccion(enc)
                if jur:
                    mapa_cols[jur] = col_idx
            if not mapa_cols:
                continue

            for tr in filas[1:]:
                celdas = [c.get_text(strip=True) for c in tr.find_all(["th", "td"])]
                if not celdas:
                    continue
                t_idx = detectar_turno(celdas[0])
                if t_idx == -1:
                    continue
                for jur, col_idx in mapa_cols.items():
                    if col_idx < len(celdas):
                        num = normalizar_numero(celdas[col_idx])
                        if num and not datos[jur][t_idx]:
                            datos[jur][t_idx] = num
    except Exception as e:
        print(f"  [quinielasargentinas] Error {fecha_str}: {e}")
    return datos


def obtener_quinieleando_jur(fecha_dt, jur):
    slug = SLUGS_QUINIELEANDO[jur]
    fecha_ddmmyyyy = fecha_dt.strftime("%d-%m-%Y")
    url = f"https://www.quinieleando.com.ar/quinielas/{slug}/resultados-del-{fecha_ddmmyyyy}"
    turnos = ["", "", "", "", ""]
    try:
        r = requests.get(url, headers=HEADERS, timeout=15, verify=False)
        if r.status_code != 200:
            print(f"  [quinieleando] HTTP {r.status_code} {jur} {fecha_ddmmyyyy}")
            return turnos
        html = r.content.decode("utf-8", errors="replace")
        soup = BeautifulSoup(html, "html.parser")

        for tabla in soup.find_all("table"):
            for tr in tabla.find_all("tr"):
                celdas = [c.get_text(" ", strip=True) for c in tr.find_all(["th", "td"])]
                if len(celdas) < 2:
                    continue
                t_idx = detectar_turno(celdas[0])
                if t_idx == -1 or turnos[t_idx]:
                    continue
                for celda in celdas[1:]:
                    m = re.search(r"\b(\d{4})\b", celda)
                    if m:
                        turnos[t_idx] = m.group(1)
                        break

        if not any(turnos):
            texto_lineas = [ln.strip() for ln in soup.get_text("\n").splitlines() if ln.strip()]
            for i, ln in enumerate(texto_lineas):
                t_idx = detectar_turno(ln)
                if t_idx != -1 and not turnos[t_idx]:
                    ventana = " ".join(texto_lineas[i : i + 4])
                    m = re.search(r"\b(\d{4})\b", ventana)
                    if m:
                        turnos[t_idx] = m.group(1)
    except Exception as e:
        print(f"  [quinieleando] Error {jur} {fecha_ddmmyyyy}: {e}")
    return turnos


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
    ultima_fecha = None
    for row_idx in range(2, ws.max_row + 1):
        f_val = ws.cell(row=row_idx, column=1).value
        j_val = ws.cell(row=row_idx, column=3).value
        if not f_val or not j_val:
            continue
        f_str = str(f_val).strip()
        j_str = str(j_val).strip()
        indice_filas[(f_str, j_str)] = row_idx
        if ultima_fecha is None or f_str > ultima_fecha:
            ultima_fecha = f_str

    fecha_desde = ahora_ar.date() - timedelta(days=7)
    if ultima_fecha:
        uf = datetime.strptime(ultima_fecha, "%Y-%m-%d").date()
        if uf < fecha_desde:
            fecha_desde = uf

    fecha_actual = fecha_desde
    cambios = 0

    while fecha_actual <= ahora_ar.date():
        if fecha_actual.weekday() != 6:
            fecha_str = fecha_actual.strftime("%Y-%m-%d")
            dia_nombre = DIAS_ES[fecha_actual.weekday()]

            necesita_bajar = False
            for jur in JURISDICCIONES:
                row_idx = indice_filas.get((fecha_str, jur))
                if not row_idx:
                    necesita_bajar = True
                    break
                vals = [normalizar_numero(ws.cell(row=row_idx, column=c).value) for c in range(4, 9)]
                if any(v == "" for v in vals):
                    necesita_bajar = True
                    break

            if necesita_bajar:
                print(f"Buscando {fecha_str} ({dia_nombre})...")
                datos_r1000 = obtener_ruta1000(fecha_actual)

                faltan_tras_r1000 = any(
                    not datos_r1000[j][i] for j in JURISDICCIONES for i in range(5)
                )
                datos_qa = obtener_quinielasargentinas(fecha_str) if faltan_tras_r1000 else {j: [""] * 5 for j in JURISDICCIONES}

                for jur in JURISDICCIONES:
                    row_idx = indice_filas.get((fecha_str, jur))
                    if row_idx:
                        actuales = [normalizar_numero(ws.cell(row=row_idx, column=c).value) for c in range(4, 9)]
                    else:
                        actuales = ["", "", "", "", ""]

                    for i in range(5):
                        if not actuales[i] and datos_r1000[jur][i]:
                            actuales[i] = datos_r1000[jur][i]
                    for i in range(5):
                        if not actuales[i] and datos_qa[jur][i]:
                            actuales[i] = datos_qa[jur][i]

                    if any(v == "" for v in actuales):
                        datos_qb = obtener_quinieleando_jur(fecha_actual, jur)
                        for i in range(5):
                            if not actuales[i] and datos_qb[i]:
                                actuales[i] = datos_qb[i]

                    if row_idx:
                        previos = [normalizar_numero(ws.cell(row=row_idx, column=c).value) for c in range(4, 9)]
                        if actuales != previos:
                            for i in range(5):
                                ws.cell(row=row_idx, column=4 + i, value=actuales[i])
                            cambios += 1
                    else:
                        ws.append([fecha_str, dia_nombre, jur] + actuales)
                        indice_filas[(fecha_str, jur)] = ws.max_row
                        cambios += 1

                    print(f"  {jur}: {actuales}")
                time.sleep(0.25)

        fecha_actual += timedelta(days=1)

    total = recalcular_estadisticas(wb)
    wb.save(RUTA_EXCEL)
    exportar_js(wb, ahora_ar)
    print(f"Listo. Cambios aplicados: {cambios} | Total de cabezas: {total}")


if __name__ == "__main__":
    main()
