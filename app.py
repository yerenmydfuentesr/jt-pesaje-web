import streamlit as st
import gspread
import pandas as pd
from datetime import datetime, timezone, timedelta
import random
import re
import uuid
import io
import base64
import json
import streamlit.components.v1 as components
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

ZONA_PERU = timezone(timedelta(hours=-5))
HOJA_SESIONES = "_SESIONES_ACTIVAS"
ESTACIONES_DISPONIBLES = ["SCAM 1", "SCAM 2", "SCAM 3", "SCAM 4"]

st.set_page_config(
    page_title="J&T Express Perú - Control de Pesaje y Aduanas",
    page_icon="📦",
    layout="wide",
    initial_sidebar_state="expanded"
)

st.markdown("""
<style>
    .stApp { background-color: #0D0D0D; color: #FFFFFF; }
    section[data-testid="stSidebar"] { background-color: #1A1A1A; border-right: 2px solid #E50914; }
    .block-container { padding-top: 3.8rem !important; padding-bottom: 1rem; max-width: 98%; }
    .jt-header {
        background: linear-gradient(90deg, #E50914 0%, #9E060E 100%);
        padding: 12px 22px; border-radius: 8px; margin-bottom: 12px;
        display: flex; justify-content: space-between; align-items: center;
    }
    .jt-badge {
        background-color: #FFD600; color: #0D0D0D; font-weight: 900;
        padding: 4px 14px; border-radius: 6px; font-size: 17px;
    }
    .jt-panel {
        background-color: #1A1A1A; border: 1px solid #333333; border-radius: 10px;
        padding: 14px; height: 210px; display: flex; flex-direction: column; justify-content: center;
    }
    .jt-resumen-grid {
        display: grid; grid-template-columns: 1fr 1fr; gap: 8px; margin-top: 8px;
    }
    .jt-mini-box {
        background-color: #262626; border-radius: 6px; padding: 8px 10px;
        display: flex; justify-content: space-between; align-items: center;
    }
    .jt-peso-box {
        background-color: #1A1A1A; border: 2px solid #333333; border-radius: 10px;
        padding: 14px; height: 210px; text-align: center;
        display: flex; flex-direction: column; justify-content: center;
    }
    .canal-rojo-box {
        background-color: #B20710; border: 4px solid #FFD600; color: #FFFFFF;
        padding: 14px; border-radius: 10px; height: 210px; text-align: center;
        display: flex; flex-direction: column; justify-content: center;
        animation: pulse 1s infinite;
    }
    .canal-verde-box {
        background-color: #004D21; border: 3px solid #00C853; color: #FFFFFF;
        padding: 14px; border-radius: 10px; height: 210px; text-align: center;
        display: flex; flex-direction: column; justify-content: center;
    }
    .canal-espera-box {
        background-color: #1A1A1A; border: 2px dashed #444444; color: #A3A3A3;
        padding: 14px; border-radius: 10px; height: 210px; text-align: center;
        display: flex; flex-direction: column; justify-content: center;
    }
    .estacion-card {
        background-color: #1A1A1A; border: 1px solid #333; border-radius: 10px;
        padding: 16px; text-align: center;
    }
    @keyframes pulse {
        0% { box-shadow: 0 0 0 0 rgba(255, 214, 0, 0.7); }
        70% { box-shadow: 0 0 0 14px rgba(255, 214, 0, 0); }
        100% { box-shadow: 0 0 0 0 rgba(255, 214, 0, 0); }
    }
</style>
""", unsafe_allow_html=True)

@st.cache_resource
def conectar_gspread():
    if "gcp_json_base64" in st.secrets:
        raw = base64.b64decode(st.secrets["gcp_json_base64"]).decode("utf-8")
        creds_dict = json.loads(raw)
    else:
        creds_dict = dict(st.secrets["gcp_service_account"])
        creds_dict["private_key"] = creds_dict["private_key"].replace("\\n", "\n")
    return gspread.service_account_from_dict(creds_dict)

def extraer_id_sheet(texto):
    texto = texto.strip()
    m = re.search(r"/d/([a-zA-Z0-9-_]+)", texto)
    return m.group(1) if m else texto

def col_a_letra(idx_1):
    letra = ""
    while idx_1 > 0:
        idx_1, resto = divmod(idx_1 - 1, 26)
        letra = chr(65 + resto) + letra
    return letra

def detectar_canal_fila(encabezados, fila):
    for i, enc in enumerate(encabezados):
        if "CANAL" in enc.strip().upper() and i < len(fila):
            v = fila[i].strip().upper()
            if v:
                return v
    for val in fila:
        v = val.strip().upper()
        if v in ("ROJO", "CANAL ROJO", "VERDE", "CANAL VERDE"):
            return v
    return ""

if "id_sesion" not in st.session_state:
    st.session_state.id_sesion = str(uuid.uuid4())[:8]
if "registros_locales" not in st.session_state:
    st.session_state.registros_locales = list()
if "cajas_set" not in st.session_state:
    st.session_state.cajas_set = set()
if "indice_guias" not in st.session_state:
    st.session_state.indice_guias = dict()
if "indice_cajas" not in st.session_state:
    st.session_state.indice_cajas = dict()
if "todas_filas_maestro" not in st.session_state:
    st.session_state.todas_filas_maestro = list()
if "sesiones_info" not in st.session_state:
    st.session_state.sesiones_info = list()
if "encabezados" not in st.session_state:
    st.session_state.encabezados = list()
if "ultimo_resultado" not in st.session_state:
    st.session_state.ultimo_resultado = None
if "ultimo_rojo_etiqueta" not in st.session_state:
    st.session_state.ultimo_rojo_etiqueta = None
if "error_historial" not in st.session_state:
    st.session_state.error_historial = ""
if "alerta_peso_msg" not in st.session_state:
    st.session_state.alerta_peso_msg = ""

def verificar_y_tomar_estacion(doc, estacion_obj, id_inst):
    try:
        ws_ses = doc.worksheet(HOJA_SESIONES)
    except gspread.WorksheetNotFound:
        ws_ses = doc.add_worksheet(title=HOJA_SESIONES, rows=20, cols=5)
        init_rows = [["ESTACION", "ID_INSTANCIA", "HOST_PC", "ULTIMO_LATIDO"]]
        for e in ESTACIONES_DISPONIBLES:
            init_rows.append([e, "", "", ""])
        ws_ses.update("A1", init_rows)

    filas = ws_ses.get_all_values()
    st.session_state.sesiones_info = filas[1:] if len(filas) > 1 else list()
    ahora = datetime.now(ZONA_PERU)
    fila_idx = None

    for idx, f in enumerate(filas[1:], start=2):
        if len(f) > 0 and f[0].strip().upper() == estacion_obj.upper():
            fila_idx = idx
            inst_act = f[1].strip() if len(f) > 1 else ""
            lat_str = f[3].strip() if len(f) > 3 else ""
            if inst_act and inst_act != id_inst and lat_str:
                try:
                    dt_lat = datetime.strptime(lat_str, "%Y-%m-%d %H:%M:%S").replace(tzinfo=ZONA_PERU)
                    diff = (ahora - dt_lat).total_seconds()
                    if diff < 60:
                        return False, f"La estación '{estacion_obj}' ya está EN USO en otra PC (hace {int(diff)}s)."
                except Exception:
                    pass
            break

    if fila_idx is None:
        fila_idx = len(filas) + 1

    ws_ses.update(
        f"A{fila_idx}:D{fila_idx}",
        [[estacion_obj, id_inst, "Navegador Web", ahora.strftime("%Y-%m-%d %H:%M:%S")]]
    )
    return True, ""

def liberar_estacion(doc, estacion_obj, id_inst):
    try:
        ws_ses = doc.worksheet(HOJA_SESIONES)
        filas = ws_ses.get_all_values()
        for idx, f in enumerate(filas[1:], start=2):
            if len(f) > 0 and f[0].strip().upper() == estacion_obj.upper():
                if len(f) > 1 and f[1].strip() == id_inst:
                    ws_ses.update(f"B{idx}:D{idx}", [["", "", ""]])
                break
    except Exception:
        pass

def cargar_datos_maestros(sheet_id, nombre_hoja, estacion_actual):
    cliente = conectar_gspread()
    doc = cliente.open_by_key(sheet_id)
    libre, msg = verificar_y_tomar_estacion(doc, estacion_actual, st.session_state.id_sesion)
    if not libre:
        return False, msg

    ws = doc.worksheet(nombre_hoja)
    filas = ws.get_all_values()
    if not filas:
        return False, "La hoja seleccionada está vacía."

    encabezados = [c.strip() for c in filas[0]]
    enc_up = [c.upper() for c in encabezados]
    requeridas = ["CANAL", "PESO_RECIBIDO", "FECHA", "HORA", "OBSERVACION", "ESTACION"]
    act = False
    for col in requeridas:
        if col not in enc_up:
            encabezados.append(col)
            enc_up.append(col)
            act = True
    if act:
        ws.update("A1", [encabezados])

    idx_guias, idx_cajas = dict(), dict()
    todas_maestro = list()
    hoy_str = datetime.now(ZONA_PERU).strftime("%Y-%m-%d")
    recuperados = list()

    for num_f, fila in enumerate(filas[1:], start=2):
        f_pad = fila + [""] * (len(encabezados) - len(fila))
        datos = {k.strip().upper(): v.strip() for k, v in zip(encabezados, f_pad)}
        canal = detectar_canal_fila(encabezados, f_pad)
        reg_mem = {"fila_num": num_f, "datos": datos, "canal": canal}
        todas_maestro.append(reg_mem)

        for cl in ("PKGNUMBER", "REFSN", "TWBSN"):
            val = datos.get(cl, "").upper()
            if val:
                idx_guias[val] = reg_mem
        caja = datos.get("CARTONSN", "").upper()
        if caja:
            idx_cajas.setdefault(caja, list()).append(reg_mem)

        if datos.get("OBSERVACION", "").upper() == "DISPONIBLE" and datos.get("FECHA", "") == hoy_str and datos.get("ESTACION", "").upper() == estacion_actual.upper():
            try:
                p_val = float(datos.get("PESO_RECIBIDO", "0") or 0)
            except ValueError:
                p_val = 0.0
            recuperados.append({
                "num": len(recuperados) + 1,
                "estacion": estacion_actual,
                "fecha": datos.get("FECHA", hoy_str),
                "hora": datos.get("HORA", ""),
                "caja": caja or "-",
                "guia": datos.get("PKGNUMBER", "-"),
                "consignatario": f"{datos.get('CONSIGNEENAME', '-')} - {datos.get('CONSIGNEECITY', '-')}",
                "peso": p_val,
                "canal": canal or "SIN CANAL",
                "observacion": "DISPONIBLE",
                "datos_fila": datos.copy()
            })

    st.session_state.encabezados = encabezados
    st.session_state.indice_guias = idx_guias
    st.session_state.indice_cajas = idx_cajas
    st.session_state.todas_filas_maestro = todas_maestro
    if not st.session_state.registros_locales and recuperados:
        st.session_state.registros_locales = recuperados
        for r in recuperados:
            if r["caja"] != "-":
                st.session_state.cajas_set.add(r["caja"])
    return True, f"Sincronizado: {len(filas)-1} guías | {len(idx_cajas)} cajas"

def verificar_tolerancia_peso(datos_fila, peso_cap, tol_pct):
    peso_decl_str = ""
    for k, v in datos_fila.items():
        if any(p in k for p in ("WEIGHT", "PESO_DECL", "GROSS", "PESO_ORI")) and k != "PESO_RECIBIDO":
            if v:
                peso_decl_str = v
                break
    if not peso_decl_str:
        return ""
    try:
        peso_decl = float(re.sub(r"[^\d.]", "", peso_decl_str))
        if peso_decl <= 0:
            return ""
        diff_pct = abs(peso_cap - peso_decl) / peso_decl * 100.0
        if diff_pct > tol_pct:
            return f"⚠ ALERTA DE PESO: Guía {datos_fila.get('PKGNUMBER','-')} varía {diff_pct:.1f}% (Declarado: {peso_decl:.3f} kg vs Balanza: {peso_cap:.3f} kg)"
    except Exception:
        pass
    return ""

def guardar_en_google_sheets(sheet_id, nombre_hoja, hist_sheet_id, lote_items, estacion_actual):
    cliente = conectar_gspread()
    doc = cliente.open_by_key(sheet_id)
    ws = doc.worksheet(nombre_hoja)

    enc_up = [c.upper() for c in st.session_state.encabezados]
    l_peso = col_a_letra(enc_up.index("PESO_RECIBIDO") + 1)
    l_fecha = col_a_letra(enc_up.index("FECHA") + 1)
    l_hora = col_a_letra(enc_up.index("HORA") + 1)
    l_obs = col_a_letra(enc_up.index("OBSERVACION") + 1)
    l_est = col_a_letra(enc_up.index("ESTACION") + 1)

    reqs = list()
    for it in lote_items:
        f = it["fila_num"]
        reqs.extend([
            {"range": f"{l_peso}{f}", "values": [[it["peso"]]]},
            {"range": f"{l_fecha}{f}", "values": [[it["fecha"]]]},
            {"range": f"{l_hora}{f}", "values": [[it["hora"]]]},
            {"range": f"{l_obs}{f}", "values": [[it["obs"]]]},
            {"range": f"{l_est}{f}", "values": [[estacion_actual]]},
        ])
    ws.batch_update(reqs)
    verificar_y_tomar_estacion(doc, estacion_actual, st.session_state.id_sesion)

    if hist_sheet_id.strip():
        try:
            doc_hist = cliente.open_by_key(hist_sheet_id.strip())
            fecha_hoy = lote_items[0]["fecha"]
            enc_hist = [
                "ESTACION", "FECHA", "HORA", "mawbSn", "mawbLast",
                "pkgNumber", "twbSn", "cartonSn", "CONSIGNATARIO",
                "PESO_RECIBIDO", "CANAL", "OBSERVACION"
            ]
            try:
                ws_dia = doc_hist.worksheet(fecha_hoy)
            except gspread.WorksheetNotFound:
                ws_dia = doc_hist.add_worksheet(title=fecha_hoy, rows=2000, cols=14)
                ws_dia.update("A1", [enc_hist])

            filas_existentes = ws_dia.get_all_values()
            if not filas_existentes:
                ws_dia.update("A1", [enc_hist])
                filas_existentes = [enc_hist]

            mapa_filas_hist = dict()
            for idx_h, f_h in enumerate(filas_existentes[1:], start=2):
                if len(f_h) > 5 and f_h[5].strip():
                    mapa_filas_hist[f_h[5].strip().upper()] = idx_h

            updates_hist = list()
            filas_nuevas = list()

            for it in lote_items:
                df = it.get("datos_fila") or dict()
                pkg = str(df.get("PKGNUMBER", it["guia"])).strip()
                fila_valores = [
                    estacion_actual, it["fecha"], it["hora"],
                    df.get("MAWBSN", "-"), df.get("MAWBLAST", "-"),
                    pkg, df.get("TWBSN", "-"),
                    df.get("CARTONSN", it["caja"]), df.get("CONSIGNEENAME", "-"),
                    it["peso"], it["canal"], it["obs"]
                ]
                if pkg.upper() in mapa_filas_hist:
                    f_dest = mapa_filas_hist[pkg.upper()]
                    updates_hist.append({"range": f"A{f_dest}:L{f_dest}", "values": [fila_valores]})
                else:
                    filas_nuevas.append(fila_valores)

            if updates_hist:
                ws_dia.batch_update(updates_hist)
            if filas_nuevas:
                ws_dia.append_rows(filas_nuevas, value_input_option="USER_ENTERED")
            st.session_state.error_historial = ""
        except Exception as e_hist:
            st.session_state.error_historial = f"Error al guardar en Historial ({hist_sheet_id}): {e_hist}"

def generar_excel_bytes(registros, cajas_set, titulo_reporte):
    ahora_peru = datetime.now(ZONA_PERU)
    wb = Workbook()
    ws = wb.active
    ws.title = "Reporte JT"

    fill_rojo = PatternFill(start_color="D9232E", end_color="D9232E", fill_type="solid")
    fill_sub = PatternFill(start_color="A6171F", end_color="A6171F", fill_type="solid")
    fill_c_rojo = PatternFill(start_color="FADBD8", end_color="FADBD8", fill_type="solid")
    fill_c_verde = PatternFill(start_color="D4EFDF", end_color="D4EFDF", fill_type="solid")
    fill_tot = PatternFill(start_color="EAECEE", end_color="EAECEE", fill_type="solid")

    font_tit = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
    font_sub = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    font_hdr = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    font_dat = Font(name="Calibri", size=10, color="000000")
    font_bld = Font(name="Calibri", size=10, bold=True, color="000000")
    borde = Border(left=Side(style="thin", color="D0D0D0"), right=Side(style="thin", color="D0D0D0"),
                   top=Side(style="thin", color="D0D0D0"), bottom=Side(style="thin", color="D0D0D0"))

    encabs = ["N°", "Estación", "Fecha", "Hora", "Caja (cartonSn)", "Guía (pkgNumber)",
              "Consignatario / Destino", "Peso (kg)", "Canal", "Observación"]
    ult_col = get_column_letter(len(encabs))

    ws.merge_cells(f"A1:{ult_col}1")
    ws["A1"] = "J&T EXPRESS PERÚ S.A.C."
    ws["A1"].font, ws["A1"].fill = font_tit, fill_rojo
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")

    ws.merge_cells(f"A2:{ult_col}2")
    ws["A2"] = f"{titulo_reporte} | Emitido: {ahora_peru.strftime('%d/%m/%Y %H:%M')}"
    ws["A2"].font, ws["A2"].fill = font_sub, fill_sub
    ws["A2"].alignment = Alignment(horizontal="center", vertical="center")

    for c_i, t_c in enumerate(encabs, start=1):
        cel = ws.cell(row=4, column=c_i, value=t_c)
        cel.font, cel.fill, cel.border = font_hdr, fill_rojo, borde
        cel.alignment = Alignment(horizontal="center", vertical="center")

    for idx, r in enumerate(registros, start=5):
        vals = [r.get("num", idx - 4), r.get("estacion", "-"), r.get("fecha", "-"), r.get("hora", "-"),
                r.get("caja", "-"), r.get("guia", "-"), r.get("consignatario", "-"),
                round(float(r.get("peso", 0)), 3), r.get("canal", "-"), r.get("observacion", "-")]
        c_str = str(r.get("canal", "")).upper()
        f_row = fill_c_rojo if "ROJO" in c_str else (fill_c_verde if "VERDE" in c_str else None)
        for c_i, val in enumerate(vals, start=1):
            cel = ws.cell(row=idx, column=c_i, value=val)
            cel.font = font_bld if c_i == 9 else font_dat
            cel.border = borde
            if f_row:
                cel.fill = f_row
            if c_i == 8:
                cel.number_format = "0.000"

    f_tot = len(registros) + 5
    peso_tot = round(sum(float(r.get("peso", 0)) for r in registros), 3)
    ws.merge_cells(f"A{f_tot}:G{f_tot}")
    ws[f"A{f_tot}"] = f"TOTAL REGISTROS: {len(registros)} | CAJAS: {len(cajas_set)}"
    ws[f"A{f_tot}"].font = font_bld
    c_t = ws.cell(row=f_tot, column=8, value=peso_tot)
    c_t.font, c_t.number_format = font_bld, "0.000"
    for c in range(1, len(encabs) + 1):
        ws.cell(row=f_tot, column=c).fill = fill_tot
        ws.cell(row=f_tot, column=c).border = borde

    buffer = io.BytesIO()
    wb.save(buffer)
    buffer.seek(0)
    return buffer

with st.sidebar:
    st.markdown("## ⚙ CONFIGURACIÓN")
    estacion_sel = st.selectbox("1. Estación de esta PC:", ESTACIONES_DISPONIBLES, index=0)

    if st.button("🔓 Liberar Estación al Cerrar", use_container_width=True):
        try:
            doc_lib = conectar_gspread().open_by_key(extraer_id_sheet(st.session_state.get("cfg_sheet_id", "15e-h9tVYYb58n8rj0uVgbGBs2Xdt6RgoX_M70KBa7Sw")))
            liberar_estacion(doc_lib, estacion_sel, st.session_state.id_sesion)
            st.success(f"Estación {estacion_sel} liberada.")
        except Exception as e:
            st.error(f"Error: {e}")

    st.divider()
    st.markdown("**2. Google Sheets**")
    sheet_maestro_in = st.text_input("Link/ID Sheet Maestro:", value="15e-h9tVYYb58n8rj0uVgbGBs2Xdt6RgoX_M70KBa7Sw", key="cfg_sheet_id")
    hoja_maestro_in = st.text_input("Nombre Pestaña Maestro:", value="Hoja 1")
    sheet_hist_in = st.text_input("Link/ID Sheet Historial Diario:", value="1QRuiH_ozr5sgXYRJ3rBkpqWoOjEYOEujKK4kicJg0FE")

    st.divider()
    st.markdown("**3. Balanza USB/COM y Tolerancia**")
    modo_sim = st.checkbox("Modo Simulación (si peso = 0)", value=True)
    tolerancia_pct = st.number_input("Alerta diferencia peso (%):", min_value=1.0, max_value=100.0, value=15.0, step=1.0)
    baud_web = st.selectbox("Baudios Balanza USB:", [9600, 2400, 4800, 19200, 115200], index=0)

    components.html(f"""
    <button id="btnBalanza" onclick="conectarBalanza()" style="width:100%; padding:8px; background:#262626; color:#FFD600; border:1px solid #FFD600; border-radius:6px; font-weight:bold; cursor:pointer; font-size:12px;">
        ⚖ CONECTAR BALANZA USB (CHROME)
    </button>
    <div id="pesoLive" style="color:#00C853; font-family:monospace; font-size:13px; margin-top:4px; text-align:center;"></div>
    <script>
    async function conectarBalanza() {{
        if (!("serial" in navigator)) {{
            alert("Usa Google Chrome o Microsoft Edge para leer la balanza USB.");
            return;
        }}
        try {{
            const port = await navigator.serial.requestPort();
            await port.open({{ baudRate: {baud_web} }});
            document.getElementById("btnBalanza").innerText = "🟢 BALANZA CONECTADA";
            const decoder = new TextDecoderStream();
            port.readable.pipeTo(decoder.writable);
            const reader = decoder.readable.getReader();
            let buffer = "";
            while (true) {{
                const {{ value, done }} = await reader.read();
                if (done) break;
                buffer += value;
                const match = buffer.match(/(\\d+\\.\\d+)/);
                if (match) {{
                    const p = match[1];
                    document.getElementById("pesoLive").innerText = "Lectura: " + p + " kg";
                    const inputs = window.parent.document.querySelectorAll('input[type="number"]');
                    if (inputs.length > 0) {{
                        const nativeSetter = Object.getOwnPropertyDescriptor(window.HTMLInputElement.prototype, "value").set;
                        nativeSetter.call(inputs[0], p);
                        inputs[0].dispatchEvent(new Event('input', {{ bubbles: true }}));
                    }}
                    buffer = "";
                }}
            }}
        }} catch (err) {{
            alert("No se pudo abrir el puerto de la balanza: " + err);
        }}
    }}
    </script>
    """, height=75)

    st.divider()
    st.markdown("**4. Etiqueta Canal Rojo**")
    medida_etq = st.selectbox("Medida Etiqueta:", ["100x50 mm", "100x75 mm", "80x50 mm", "60x40 mm", "50x25 mm"], index=0)
    fuente_etq = st.selectbox("Tamaño Letra:", ["Pequeña", "Mediana", "Grande"], index=1)
    auto_print_rojo = st.checkbox("Imprimir automático al detectar Rojo", value=False)

    st.divider()
    if st.button("↻ SINCRONIZAR / REFRESCAR TODO", type="primary", use_container_width=True):
        ok_sync, msg_sync = cargar_datos_maestros(extraer_id_sheet(sheet_maestro_in), hoja_maestro_in.strip(), estacion_sel)
        if ok_sync:
            st.success(msg_sync)
        else:
            st.error(msg_sync)

if not st.session_state.indice_guias and not st.session_state.indice_cajas:
    ok_init, msg_init = cargar_datos_maestros(extraer_id_sheet(sheet_maestro_in), hoja_maestro_in.strip(), estacion_sel)
else:
    ok_init, msg_init = True, ""

st.markdown(f"""
<div class="jt-header">
    <div>
        <span class="jt-badge">🖥 {estacion_sel}</span>
        <span style="font-size:19px; font-weight:800; margin-left:14px;">J&T EXPRESS PERÚ - CONTROL DE PESAJE Y ADUANAS</span>
    </div>
    <div style="font-size:13px; font-weight:700; color:#FFD600;">{msg_init or "🟢 CONECTADO EN LÍNEA"}</div>
</div>
""", unsafe_allow_html=True)

if not ok_init:
    st.error(f"🔒 BLOQUEO DE ESTACIÓN: {msg_init} — Cambia a una estación libre en la barra lateral izquierda.")
    st.stop()

if st.session_state.get("error_historial"):
    st.error(f"⚠ {st.session_state.error_historial}")

if st.session_state.get("alerta_peso_msg"):
    st.warning(st.session_state.alerta_peso_msg)

def registrar_o_actualizar_web(reg_dict):
    g_nueva = str(reg_dict["guia"]).strip().upper()
    if g_nueva and g_nueva != "-":
        for idx, ex in enumerate(st.session_state.registros_locales):
            if str(ex["guia"]).strip().upper() == g_nueva:
                reg_dict["num"] = ex["num"]
                st.session_state.registros_locales[idx] = reg_dict
                return
    reg_dict["num"] = len(st.session_state.registros_locales) + 1
    st.session_state.registros_locales.append(reg_dict)

tab_operacion, tab_faltantes, tab_supervisor = st.tabs([
    "📦 PESAJE Y ESCANEO",
    "✈️ AVANCE DE VUELO Y FALTANTES",
    "📊 MONITOR GENERAL (SCAM 1 - 4)"
])

with tab_operacion:
    regs = st.session_state.registros_locales
    tot_guias = len(regs)
    tot_cajas = len(st.session_state.cajas_set)
    tot_rojos = sum(1 for r in regs if "ROJO" in str(r["canal"]).upper())
    tot_verdes = sum(1 for r in regs if "VERDE" in str(r["canal"]).upper())
    tot_peso = sum(float(r["peso"]) for r in regs)

    col_resumen, col_escaner, col_peso, col_semaforo = st.columns([1.2, 2.3, 1.0, 1.5])

    with col_resumen:
        st.markdown(f"""
        <div class="jt-panel" style="border-top: 4px solid #E50914;">
            <div style="text-align:center; font-size:12px; font-weight:800; color:#A3A3A3; letter-spacing:1px;">
                RESUMEN ({estacion_sel})
            </div>
            <div class="jt-resumen-grid">
                <div class="jt-mini-box">
                    <span style="font-size:11px; color:#A3A3A3; font-weight:bold;">GUÍAS</span>
                    <span style="font-size:20px; color:#FFFFFF; font-weight:900;">{tot_guias}</span>
                </div>
                <div class="jt-mini-box">
                    <span style="font-size:11px; color:#A3A3A3; font-weight:bold;">CAJAS</span>
                    <span style="font-size:20px; color:#FFD600; font-weight:900;">{tot_cajas}</span>
                </div>
                <div class="jt-mini-box" style="background-color:#4A0004;">
                    <span style="font-size:11px; color:#FFFFFF; font-weight:bold;">ROJOS</span>
                    <span style="font-size:20px; color:#FFD600; font-weight:900;">{tot_rojos}</span>
                </div>
                <div class="jt-mini-box" style="background-color:#003D1A;">
                    <span style="font-size:11px; color:#FFFFFF; font-weight:bold;">VERDES</span>
                    <span style="font-size:20px; color:#00C853; font-weight:900;">{tot_verdes}</span>
                </div>
            </div>
            <div style="text-align:center; margin-top:10px; font-size:12px; color:#A3A3A3;">
                Acumulado: <b style="color:#FFF;">{tot_peso:.2f} kg</b>
            </div>
        </div>
        """, unsafe_allow_html=True)

    with col_escaner:
        with st.form("form_escaneo", clear_on_submit=True):
            st.markdown('<div style="font-size:12px; font-weight:800; color:#A3A3A3; margin-bottom:4px;">ESCANEAR CAJA MADRE (cartonSn) O GUÍA (pkgNumber):</div>', unsafe_allow_html=True)
            c_cod, c_pes = st.columns([2.2, 1])
            codigo_in = c_cod.text_input("Código", label_visibility="collapsed", placeholder="Pistolea el código y presiona ENTER...")
            peso_manual = c_pes.number_input("Peso", label_visibility="collapsed", min_value=0.0, max_value=500.0, value=0.0, step=0.01, help="0 = Simular peso")
            submitted = st.form_submit_button("⚡ PROCESAR Y REGISTRAR PAQUETE", type="primary", use_container_width=True)

        if st.session_state.ultimo_resultado:
            tipo_u, tit_u, sub_u, peso_u, _ = st.session_state.ultimo_resultado
            color_borde = "#E50914" if tipo_u == "ROJO" else "#00C853"
            hora_u = regs[-1]["hora"] if regs else ""
            st.markdown(f"""
            <div style="background-color:#1A1A1A; border-left:4px solid {color_borde}; border-radius:6px; padding:8px 12px; margin-top:4px; font-size:12px;">
                <span style="color:#A3A3A3; font-weight:700;">✔ ÚLTIMO ESCANEO ({hora_u}):</span>
                <b style="color:#FFFFFF; margin-left:6px;">{tit_u}</b>
                <span style="color:#FFD600; margin-left:8px;">| {sub_u}</span>
            </div>
            """, unsafe_allow_html=True)
        elif regs:
            ult_r = regs[-1]
            color_borde = "#E50914" if "ROJO" in str(ult_r["canal"]).upper() else "#00C853"
            st.markdown(f"""
            <div style="background-color:#1A1A1A; border-left:4px solid {color_borde}; border-radius:6px; padding:8px 12px; margin-top:4px; font-size:12px;">
                <span style="color:#A3A3A3; font-weight:700;">✔ ÚLTIMA GUÍA REGISTRADA ({ult_r['hora']}):</span>
                <b style="color:#FFFFFF; margin-left:6px;">{ult_r['guia']}</b>
                <span style="color:#FFD600; margin-left:8px;">| Caja: {ult_r['caja']} ({float(ult_r['peso']):.3f} kg)</span>
            </div>
            """, unsafe_allow_html=True)
        else:
            st.markdown("""
            <div style="background-color:#1A1A1A; border-left:4px solid #444; border-radius:6px; padding:8px 12px; margin-top:4px; font-size:12px; color:#A3A3A3;">
                Esperando primer escaneo del turno...
            </div>
            """, unsafe_allow_html=True)

                if submitted and codigo_in.strip():
            cod = codigo_in.strip().upper()
            peso_cap = round(random.uniform(1.5, 25.0), 2) if (modo_sim and peso_manual == 0.0) else round(float(peso_manual), 3)
            ahora = datetime.now(ZONA_PERU)
            f_str, h_str = ahora.strftime("%Y-%m-%d"), ahora.strftime("%H:%M:%S")
            st.session_state.alerta_peso_msg = ""

            if cod in st.session_state.indice_cajas:
                hijas = st.session_state.indice_cajas[cod]
                p_unit = round(peso_cap / len(hijas), 3)
                lote, rojas = list(), list()
                for h in hijas:
                    d, can = h["datos"], h["canal"]
                    g_h = d.get("PKGNUMBER", "-")
                    cons = d.get("CONSIGNEENAME", "-")
                    d.update({"PESO_RECIBIDO": str(p_unit), "FECHA": f_str, "HORA": h_str, "OBSERVACION": "DISPONIBLE", "ESTACION": estacion_sel})
                    lote.append({"fila_num": h["fila_num"], "peso": p_unit, "fecha": f_str, "hora": h_str, "obs": "DISPONIBLE", "guia": g_h, "caja": cod, "canal": can or "SIN CANAL", "datos_fila": d.copy()})
                    if "ROJO" in can.upper():
                        rojas.append(g_h)
                        st.session_state.ultimo_rojo_etiqueta = (d.copy(), f"{p_unit:.3f} kg", f_str, h_str)
                    registrar_o_actualizar_web({"num": 0, "estacion": estacion_sel, "fecha": f_str, "hora": h_str, "caja": cod, "guia": g_h, "consignatario": cons, "peso": p_unit, "canal": can or "SIN CANAL", "observacion": "DISPONIBLE", "datos_fila": d.copy()})

                st.session_state.cajas_set.add(cod)
                guardar_en_google_sheets(extraer_id_sheet(sheet_maestro_in), hoja_maestro_in.strip(), extraer_id_sheet(sheet_hist_in), lote, estacion_sel)
                st.session_state.ultimo_resultado = ("ROJO" if rojas else "VERDE", f"CAJA {cod}", f"{len(hijas)} guías ({p_unit:.3f} kg c/u)", peso_cap, rojas)
                st.rerun()

            elif cod in st.session_state.indice_guias:
                reg_m = st.session_state.indice_guias[cod]
                d, can = reg_m["datos"], reg_m["canal"]
                g_real = d.get("PKGNUMBER", cod)
                caja_asoc = d.get("CARTONSN", "-")
                cons = d.get("CONSIGNEENAME", "-")
                st.session_state.alerta_peso_msg = verificar_tolerancia_peso(d, peso_cap, tolerancia_pct)
                d.update({"PESO_RECIBIDO": str(peso_cap), "FECHA": f_str, "HORA": h_str, "OBSERVACION": "DISPONIBLE", "ESTACION": estacion_sel})
                lote = [{"fila_num": reg_m["fila_num"], "peso": peso_cap, "fecha": f_str, "hora": h_str, "obs": "DISPONIBLE", "guia": g_real, "caja": caja_asoc, "canal": can or "SIN CANAL", "datos_fila": d.copy()}]
                registrar_o_actualizar_web({"num": 0, "estacion": estacion_sel, "fecha": f_str, "hora": h_str, "caja": caja_asoc, "guia": g_real, "consignatario": cons, "peso": peso_cap, "canal": can or "SIN CANAL", "observacion": "DISPONIBLE", "datos_fila": d.copy()})
                if "ROJO" in can.upper():
                    st.session_state.ultimo_rojo_etiqueta = (d.copy(), f"{peso_cap:.3f} kg", f_str, h_str)
                guardar_en_google_sheets(extraer_id_sheet(sheet_maestro_in), hoja_maestro_in.strip(), extraer_id_sheet(sheet_hist_in), lote, estacion_sel)
                st.session_state.ultimo_resultado = ("ROJO" if "ROJO" in can.upper() else "VERDE", f"GUÍA {g_real}", f"Dest: {cons}", peso_cap, [g_real] if "ROJO" in can.upper() else [])
                st.rerun()
            else:
                st.error(f"❌ Código '{cod}' no encontrado en el Google Sheet Maestro.")

    ultimo_peso_mostrado = st.session_state.ultimo_resultado[3] if st.session_state.ultimo_resultado else 0.0

    with col_peso:
        st.markdown(f"""
        <div class="jt-peso-box">
            <div style="font-size:11px; font-weight:800; color:#A3A3A3; letter-spacing:1px;">PESO CAPTURADO</div>
            <div style="font-size:34px; font-weight:900; color:#E50914; margin-top:8px;">{ultimo_peso_mostrado:.2f} kg</div>
        </div>
        """, unsafe_allow_html=True)

    with col_semaforo:
        if st.session_state.ultimo_resultado:
            tipo_c, tit_c, sub_c, _, lista_r = st.session_state.ultimo_resultado
            if tipo_c == "ROJO":
                st.markdown(f"""
                <div class="canal-rojo-box">
                    <div style="font-size:22px; font-weight:900; color:#FFD600;">⚠ ¡CANAL ROJO! ⚠</div>
                    <div style="font-size:15px; font-weight:800; margin:4px 0;">{tit_c}</div>
                    <div style="font-size:12px;">{sub_c}</div>
                    <div style="font-size:12px; font-weight:900; color:#FFD600; margin-top:6px;">SEPARAR INMEDIATAMENTE</div>
                </div>
                """, unsafe_allow_html=True)
                components.html("""<script>const u = new SpeechSynthesisUtterance("Atención. Canal rojo detectado. Separar paquete."); u.lang = "es-ES"; window.speechSynthesis.speak(u);</script>""", height=0)
            else:
                st.markdown(f"""
                <div class="canal-verde-box">
                    <div style="font-size:22px; font-weight:900; color:#00C853;">✔ CANAL VERDE</div>
                    <div style="font-size:15px; font-weight:800; margin:4px 0;">{tit_c}</div>
                    <div style="font-size:12px;">{sub_c}</div>
                    <div style="font-size:12px; font-weight:900; margin-top:6px;">PASE LIBRE</div>
                </div>
                """, unsafe_allow_html=True)
        else:
            st.markdown("""
            <div class="canal-espera-box">
                <div style="font-size:12px; font-weight:800; letter-spacing:1px;">ESTADO DE CANAL</div>
                <div style="font-size:22px; font-weight:900; color:#FFFFFF; margin-top:8px;">ESPERANDO...</div>
            </div>
            """, unsafe_allow_html=True)

    st.divider()

    b1, b2, b3 = st.columns([1.2, 1.4, 1.4])
    with b1:
        solo_rojo = st.checkbox(f"🔍 Filtrar tabla solo Canal Rojo ({tot_rojos})")
    with b2:
        if regs:
            excel_data = generar_excel_bytes(regs, st.session_state.cajas_set, f"CONTROL DE PESAJE - {estacion_sel}")
            st.download_button(
                label="📥 EXPORTAR EXCEL CORPORATIVO J&T",
                data=excel_data,
                file_name=f"Reporte_Pesaje_JT_{estacion_sel.replace(' ','_')}_{datetime.now(ZONA_PERU).strftime('%Y%m%d_%H%M')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True
            )
    with b3:
        if st.session_state.ultimo_rojo_etiqueta:
            df_e, p_e, f_e, h_e = st.session_state.ultimo_rojo_etiqueta
            w_mm, h_mm = medida_etq.replace(" mm", "").split("x")
            px_font = {"Pequeña": "10px", "Mediana": "12px", "Grande": "15px"}[fuente_etq]
            auto_js = "imprimirStickerRapido();" if auto_print_rojo else ""
            html_sticker = f"""
            <button onclick="imprimirStickerRapido()" style="width:100%; padding:8px 14px; background:#E50914; color:#FFF; border:none; border-radius:6px; font-weight:bold; cursor:pointer;">
                🖨 IMPRIMIR ÚLTIMO ROJO ({df_e.get('PKGNUMBER','-')})
            </button>
            <script>
            function imprimirStickerRapido() {{
                const w = window.open('', '_blank', 'width=450,height=350');
                w.document.write(`
                    <html><head><style>
                        @page {{ size: {w_mm}mm {h_mm}mm; margin: 0; }}
                        body {{ margin: 0; padding: 3mm; font-family: monospace; font-size: {px_font}; width: {w_mm}mm; height: {h_mm}mm; box-sizing: border-box; }}
                    </style></head><body>
                        <b>*** CANAL ROJO ({estacion_sel}) ***</b><br>
                        mawbSn: {df_e.get('MAWBSN','-')}<br>
                        mawbLast: {df_e.get('MAWBLAST','-')}<br>
                        pkgNumber: {df_e.get('PKGNUMBER','-')}<br>
                        twbSn: {df_e.get('TWBSN','-')}<br>
                        cartonSn: {df_e.get('CARTONSN','-')}<br>
                        PESO_RECIBIDO: {p_e}<br>
                        FECHA: {f_e} | HORA: {h_e}
                    </body></html>
                `);
                w.document.close();
                w.focus();
                setTimeout(() => {{ w.print(); w.close(); }}, 200);
            }}
            {auto_js}
            </script>
            """
            components.html(html_sticker, height=45)

    lista_rojos_turno = [r for r in regs if "ROJO" in str(r["canal"]).upper()]
    if lista_rojos_turno:
        with st.expander(f"🖨 LISTA DE CANAL ROJO ({len(lista_rojos_turno)}) — ELEGIR UNO O VARIOS PARA IMPRIMIR EN LA MISMA HOJA", expanded=False):
            col_sel_all, col_info_imp = st.columns([1.2, 2.8])
            seleccionar_todos = col_sel_all.checkbox("☑ Seleccionar TODOS los Canal Rojo", value=True)
            modo_hoja = col_info_imp.radio(
                "Formato de impresión:",
                ["Continuo en la misma hoja (A4 / Rollo continuo)", "1 etiqueta por página (Salto automático Zebra)"],
                horizontal=True
            )

            opciones_map = {
                f"{r['guia']}  |  Caja: {r['caja']}  |  Peso: {float(r['peso']):.3f} kg  |  {r['consignatario']}": r
                for r in reversed(lista_rojos_turno)
            }
            etiquetas_claves = list(opciones_map.keys())
            seleccionadas = st.multiselect(
                "Elige las guías en Canal Rojo que deseas imprimir:",
                options=etiquetas_claves,
                default=etiquetas_claves if seleccionar_todos else list()
            )

            if seleccionadas:
                w_mm, h_mm = medida_etq.replace(" mm", "").split("x")
                px_font = {"Pequeña": "10px", "Mediana": "12px", "Grande": "15px"}[fuente_etq]
                salto_css = "page-break-after: always;" if "Salto automático" in modo_hoja else "margin-bottom: 4mm; border: 1.5px dashed #000;"

                bloques_html = ""
                for clave_sel in seleccionadas:
                    reg_sel = opciones_map[clave_sel]
                    df_s = reg_sel.get("datos_fila") or dict()
                    bloques_html += f"""
                    <div class="sticker-item" style="width:{w_mm}mm; min-height:{h_mm}mm; padding:3mm; font-family:monospace; font-size:{px_font}; box-sizing:border-box; {salto_css}">
                        <b>*** CANAL ROJO ({reg_sel.get('estacion', estacion_sel)}) ***</b><br>
                        mawbSn: {df_s.get('MAWBSN', '-')}<br>
                        mawbLast: {df_s.get('MAWBLAST', '-')}<br>
                        pkgNumber: {df_s.get('PKGNUMBER', reg_sel['guia'])}<br>
                        twbSn: {df_s.get('TWBSN', '-')}<br>
                        cartonSn: {df_s.get('CARTONSN', reg_sel['caja'])}<br>
                        PESO_RECIBIDO: {float(reg_sel['peso']):.3f} kg<br>
                        FECHA: {reg_sel['fecha']} | HORA: {reg_sel['hora']}
                    </div>
                    """

                html_lote = f"""
                <button onclick="imprimirLoteRojo()" style="padding:10px 22px; background:#E50914; color:#FFF; border:none; border-radius:6px; font-weight:bold; font-size:14px; cursor:pointer;">
                    🖨 IMPRIMIR {len(seleccionadas)} ETIQUETA(S) SELECCIONADA(S)
                </button>
                <script>
                function imprimirLoteRojo() {{
                    const w = window.open('', '_blank', 'width=650,height=600');
                    w.document.write(`
                        <html><head><style>
                            body {{ margin: 4mm; padding: 0; background: #FFF; color: #000; }}
                            .sticker-item:last-child {{ page-break-after: auto !important; }}
                        </style></head><body>
                            {bloques_html}
                        </body></html>
                    `);
                    w.document.close();
                    w.focus();
                    setTimeout(() => {{ w.print(); w.close(); }}, 250);
                }}
                </script>
                """
                components.html(html_lote, height=55)

    if regs:
        df_tabla = pd.DataFrame(regs)[["num", "estacion", "fecha", "hora", "caja", "guia", "consignatario", "peso", "canal", "observacion"]]
        if solo_rojo:
            df_tabla = df_tabla[df_tabla["canal"].str.upper().str.contains("ROJO")]

        def colorear_canal(row):
            c = str(row["canal"]).upper()
            if "ROJO" in c:
                return ["background-color: #6E0006; color: #FFFFFF; font-weight: bold"] * len(row)
            elif "VERDE" in c:
                return ["background-color: #004D21; color: #FFFFFF"] * len(row)
            return ["background-color: #1A1A1A; color: #FFFFFF"] * len(row)

        st.dataframe(df_tabla.iloc[::-1].style.apply(colorear_canal, axis=1), use_container_width=True, hide_index=True, height=380)

with tab_faltantes:
    st.subheader("✈️ Auditoría de Vuelo (mawbSn) y Paquetes Faltantes por Pesar")
    todas_m = st.session_state.todas_filas_maestro
    if todas_m:
        vuelos_unicos = sorted({m["datos"].get("MAWBSN", "SIN VUELO") for m in todas_m if m["datos"].get("MAWBSN", "")})
        opciones_vuelo = ["TODOS LOS VUELOS"] + vuelos_unicos
        vuelo_sel = st.selectbox("Filtrar por Vuelo (mawbSn):", opciones_vuelo)

        filtradas_vuelo = [
            m for m in todas_m
            if vuelo_sel == "TODOS LOS VUELOS" or m["datos"].get("MAWBSN", "") == vuelo_sel
        ]
        total_v = len(filtradas_vuelo)
        recibidas_v = sum(1 for m in filtradas_vuelo if m["datos"].get("OBSERVACION", "").upper() == "DISPONIBLE")
        faltantes_lista = [m for m in filtradas_vuelo if m["datos"].get("OBSERVACION", "").upper() != "DISPONIBLE"]
        faltantes_v = len(faltantes_lista)
        pct_avance = (recibidas_v / total_v) if total_v > 0 else 0.0

        m1, m2, m3 = st.columns(3)
        m1.metric("Total Guías del Vuelo", total_v)
        m2.metric("Recibidas (DISPONIBLE)", recibidas_v)
        m3.metric("Faltantes por Escanear", faltantes_v)
        st.progress(pct_avance, text=f"Avance de recepción: {pct_avance * 100:.1f}%")

        if faltantes_lista:
            registros_falt = [
                {
                    "num": i + 1,
                    "estacion": "PENDIENTE",
                    "fecha": m["datos"].get("MAWBSN", "-"),
                    "hora": m["datos"].get("MAWBLAST", "-"),
                    "caja": m["datos"].get("CARTONSN", "-"),
                    "guia": m["datos"].get("PKGNUMBER", "-"),
                    "consignatario": f"{m['datos'].get('CONSIGNEENAME', '-')} - {m['datos'].get('CONSIGNEECITY', '-')}",
                    "peso": 0.0,
                    "canal": m["canal"] or "SIN CANAL",
                    "observacion": "FALTANTE"
                }
                for i, m in enumerate(faltantes_lista)
            ]
            df_falt = pd.DataFrame(registros_falt)[["fecha", "caja", "guia", "consignatario", "canal"]]
            df_falt.columns = ["mawbSn (Vuelo)", "Caja (cartonSn)", "Guía (pkgNumber)", "Consignatario", "Canal"]

            excel_falt = generar_excel_bytes(registros_falt, {r["caja"] for r in registros_falt}, f"FALTANTES VUELO {vuelo_sel}")
            st.download_button(
                label=f"📥 DESCARGAR {faltantes_v} GUÍAS FALTANTES EN EXCEL",
                data=excel_falt,
                file_name=f"Faltantes_JT_{vuelo_sel}_{datetime.now(ZONA_PERU).strftime('%Y%m%d_%H%M')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )
            st.dataframe(df_falt, use_container_width=True, hide_index=True, height=360)
        else:
            st.success("🎉 ¡Vuelo completado al 100%! No hay guías faltantes.")
    else:
        st.info("Sincroniza el Google Sheet Maestro para visualizar el avance por vuelo.")

with tab_supervisor:
    st.subheader("📊 Monitor Gerencial en Vivo (Estaciones SCAM 1 - SCAM 4)")
    ahora_mon = datetime.now(ZONA_PERU)
    ses_map = {f[0].strip().upper(): f for f in st.session_state.sesiones_info if len(f) > 0}

    cols_est = st.columns(4)
    for idx_e, est_nombre in enumerate(ESTACIONES_DISPONIBLES):
        info_s = ses_map.get(est_nombre, [est_nombre, "", "", ""])
        inst_s = info_s[1].strip() if len(info_s) > 1 else ""
        lat_s = info_s[3].strip() if len(info_s) > 3 else ""
        activa = False
        if inst_s and lat_s:
            try:
                dt_l = datetime.strptime(lat_s, "%Y-%m-%d %H:%M:%S").replace(tzinfo=ZONA_PERU)
                if (ahora_mon - dt_l).total_seconds() < 60:
                    activa = True
            except Exception:
                pass

        guias_est = sum(1 for m in st.session_state.todas_filas_maestro if m["datos"].get("ESTACION", "").upper() == est_nombre and m["datos"].get("OBSERVACION", "").upper() == "DISPONIBLE")
        rojos_est = sum(1 for m in st.session_state.todas_filas_maestro if m["datos"].get("ESTACION", "").upper() == est_nombre and "ROJO" in m["canal"].upper() and m["datos"].get("OBSERVACION", "").upper() == "DISPONIBLE")

        borde_c = "#00C853" if activa else "#444444"
        estado_txt = "🟢 EN USO" if activa else "⚪ LIBRE"
        with cols_est[idx_e]:
            st.markdown(f"""
            <div class="estacion-card" style="border-top: 5px solid {borde_c};">
                <h3 style="margin:0;">{est_nombre}</h3>
                <div style="font-weight:800; margin:6px 0; color:{borde_c};">{estado_txt}</div>
                <div style="font-size:13px; color:#A3A3A3;">Guías Procesadas: <b style="color:#FFF;">{guias_est}</b></div>
                <div style="font-size:13px; color:#A3A3A3;">Canal Rojo: <b style="color:#E50914;">{rojos_est}</b></div>
            </div>
            """, unsafe_allow_html=True)

