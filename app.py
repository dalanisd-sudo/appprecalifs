import io
import os
import re
from datetime import datetime
from dateutil.relativedelta import relativedelta

import openpyxl
import pandas as pd
import pypdf
import streamlit as st

try:
    import pytesseract
    from PIL import Image, ImageSequence
    OCR_DISPONIBLE = True
except Exception:
    OCR_DISPONIBLE = False

# ==============================================================================
# CONFIGURACIÓN DE PÁGINA Y ESTADO DE SESIÓN
# ==============================================================================
st.set_page_config(
    page_title="Autocontrol de Precalificación CUB",
    page_icon="🛡️",
    layout="wide",
)

if "uploader_key" not in st.session_state:
    st.session_state["uploader_key"] = 0
if "resultado_auditoria" not in st.session_state:
    st.session_state["resultado_auditoria"] = None


def limpiar_memoria_y_reiniciar():
    st.session_state["resultado_auditoria"] = None
    st.session_state["uploader_key"] += 1


# ==============================================================================
# LECTURA DE BASE DE GOBIERNO CORPORATIVO (DESDE GITHUB)
# ==============================================================================
def obtener_base_gobierno_corporativo():
    """Lee Base_GobCorp_Limpia.xlsx (o la base cruda) del repositorio y calcula vigencias al día de hoy."""
    df_base = None
    for ruta_loc in [
        "Base_GobCorp_Limpia.xlsx",
        "data/Base_GobCorp_Limpia.xlsx",
        "Gobierno Corporativo II (base de datos).xlsx",
    ]:
        if os.path.exists(ruta_loc):
            df_base = pd.read_excel(ruta_loc, sheet_name=0)
            break

    if df_base is None or df_base.empty:
        return None

    col_f = "Fecha_Emision" if "Fecha_Emision" in df_base.columns else "FechaDocumento"
    if col_f not in df_base.columns:
        return None

    df_base["Fecha_dt"] = pd.to_datetime(df_base[col_f], dayfirst=True, errors="coerce")
    df_base = (
        df_base.dropna(subset=["Fecha_dt"])
        .sort_values("Fecha_dt", ascending=False)
        .drop_duplicates(subset=["Numero"], keep="first")
        .copy()
    )

    hoy_n = pd.Timestamp.now().normalize()
    df_base["Fecha_Venc_dt"] = df_base["Fecha_dt"].apply(lambda d: d + relativedelta(months=18))
    df_base["Dias_Restantes"] = (df_base["Fecha_Venc_dt"] - hoy_n).dt.days
    df_base["Estatus_Vigencia"] = df_base["Dias_Restantes"].apply(
        lambda d: f"VENCIDO (hace {abs(d)} días)"
        if d < 0
        else (f"CRÍTICO ({d} días)" if d <= 30 else (f"PRÓXIMO A VENCER ({d} días)" if d <= 90 else "VIGENTE"))
    )
    df_base["Fecha_Emision"] = df_base["Fecha_dt"].dt.strftime("%d/%m/%Y")
    df_base["Fecha_Vencimiento"] = df_base["Fecha_Venc_dt"].dt.strftime("%d/%m/%Y")
    return df_base.reset_index(drop=True)


# ==============================================================================
# FUNCIONES AUXILIARES DE AUDITORÍA Y RECÁLCULO CUB
# ==============================================================================
def escribir_celda_segura(ws, fila, col, valor):
    for rango in ws.merged_cells.ranges:
        if rango.min_row <= fila <= rango.max_row and rango.min_col <= col <= rango.max_col:
            ws.cell(rango.min_row, rango.min_col).value = valor
            return
    ws.cell(fila, col).value = valor


def mapear_scian_a_sector_cub(codigo):
    cod_limpio = re.sub(r"\D", "", str(codigo or ""))
    if len(cod_limpio) < 2:
        return None
    prefijo = cod_limpio[:2]
    reglas = {
        "11": "Agrícola",
        "21": "Explotación, Energía y Construcción",
        "22": "Explotación, Energía y Construcción",
        "23": "Explotación, Energía y Construcción",
        "31": "Manufactura",
        "32": "Manufactura",
        "33": "Manufactura",
        "43": "Comercio",
        "46": "Comercio",
    }
    if prefijo in reglas:
        return reglas[prefijo]
    if prefijo in ["48", "49", "51", "52", "53", "54", "55", "56", "61", "62", "71", "72", "81", "93"]:
        return "Servicios"
    return None


def detectar_tipo_cambio_vaciado(wb_vac):
    """Busca automáticamente el tipo de cambio en la Carátula o Edo. Res. si el vaciado viene en USD."""
    for hoja_n in ["Carátula", "Edo. Res.", "Bal. Gral."]:
        if hoja_n in wb_vac.sheetnames:
            ws_t = wb_vac[hoja_n]
            for r in range(1, 35):
                for c in range(1, 15):
                    lbl = str(ws_t.cell(r, c).value or "").lower()
                    if any(k in lbl for k in ["tipo de cambio", "t.c.", "tc cierre", "paridad"]):
                        for c_adj in [c + 1, c + 2, c + 3]:
                            val_adj = ws_t.cell(r, c_adj).value
                            if isinstance(val_adj, (int, float)) and 12.0 <= float(val_adj) <= 30.0:
                                return float(val_adj)
    return 20.0


def convertir_vaciado_pdf_a_workbook(bytes_pdf):
    wb_virtual = openpyxl.Workbook()
    ws_res = wb_virtual.active
    ws_res.title = "Edo. Res."
    ws_bal = wb_virtual.create_sheet("Bal. Gral.")

    reader = pypdf.PdfReader(io.BytesIO(bytes_pdf))
    texto_total = "\n".join([(p.extract_text() or "") for p in reader.pages])
    lineas = [l.strip() for l in texto_total.split("\n") if l.strip()]

    fechas = re.findall(
        r"(?:diciembre|junio|julio|marzo|septiembre)\s+20\d{2}|20\d{2}-(?:12-31|06-30|07-31)",
        texto_total,
        re.IGNORECASE,
    )
    fechas_unicas = list(dict.fromkeys(fechas))[:4] or ["2025-12-31"]
    for idx_f, f_txt in enumerate(fechas_unicas):
        col_f = 6 + (idx_f * 2)
        ws_res.cell(4, col_f, f_txt)
        ws_bal.cell(4, col_f, f_txt)

    r_res, r_bal = 7, 9
    en_balance = False
    for linea in lineas:
        low = linea.lower()
        if any(k in low for k in ["balance general", "estado de situación financiera", "activos circulantes", "activo total"]):
            en_balance = True
        elif any(k in low for k in ["estado de resultados", "ventas netas", "costo de ventas"]):
            en_balance = False

        linea_sin_pct = re.sub(r"-?\d+(?:\.\d+)?\s*%", "", linea)
        nums = re.findall(r"-?\d{1,3}(?:,\d{3})*(?:\.\d+)?", linea_sin_pct)
        concepto = re.sub(r"[-$\d,.\s]+$", "", linea_sin_pct).strip()

        if concepto and len(concepto) > 2 and nums:
            vals = [float(n.replace(",", "")) for n in nums]
            if any(abs(v) > 0 for v in vals):
                ws_dest = ws_bal if en_balance else ws_res
                fila_dest = r_bal if en_balance else r_res
                ws_dest.cell(fila_dest, 1, concepto)
                for i_v, v_num in enumerate(vals[: len(fechas_unicas)]):
                    ws_dest.cell(fila_dest, 6 + (i_v * 2), v_num)
                if en_balance:
                    r_bal += 1
                else:
                    r_res += 1
    return wb_virtual


def evaluar_intervalo(val, rango_str):
    txt = str(rango_str).strip()
    if not txt or "sin informaci" in txt.lower():
        return False
    es_pct = "%" in txt
    v = val * 100.0 if es_pct else float(val)
    nums = [float(x) for x in re.findall(r"-?\d+(?:\.\d+)?", txt)]
    if not nums:
        return False
    if len(nums) >= 2:
        a, b = nums[0], nums[1]
        incluye_izq = not txt.lstrip().startswith(("(", "（"))
        incluye_der = txt.rstrip().endswith(("]", "］"))
        ok_izq = (v >= a - 1e-6) if incluye_izq else (v > a + 1e-6)
        ok_der = (v <= b + 1e-6) if incluye_der else (v < b - 1e-6)
        return ok_izq and ok_der
    lim = nums[0]
    if any(op in txt for op in ["≤", "<="]):
        return v <= lim + 1e-6
    if "<" in txt:
        return v < lim - 1e-6
    if any(op in txt for op in ["≥", ">="]):
        return v >= lim - 1e-6
    if ">" in txt:
        return v > lim + 1e-6
    if lim in (1.0, 100.0):
        return abs(val - 1.0) < 1e-6 or abs(val - 100.0) < 1e-6
    return False


def calcular_nuevo_resultado_cub(ws_val, hoja_modelo, delta_pts_ponderado):
    """Recalcula el Puntaje Total, PI, Grado de Riesgo y % de Reserva a partir del cambio neto en puntos."""
    pts_act = ws_val["G7"].value
    pi_act = ws_val["G8"].value
    sp_act = ws_val["G9"].value
    res_act = ws_val["G10"].value
    calif_act = str(ws_val["G11"].value or "N/A").strip()

    if not isinstance(pts_act, (int, float)) or abs(delta_pts_ponderado) < 1e-6:
        return {
            "pts_act": pts_act,
            "pts_nuevo": pts_act,
            "pi_act": pi_act,
            "pi_nuevo": pi_act,
            "res_act": res_act,
            "res_nuevo": res_act,
            "calif_act": calif_act,
            "calif_nuevo": calif_act,
        }

    pts_nuevo = round(float(pts_act) + delta_pts_ponderado, 4)

    # Buscar tabla de Grados de Riesgo en la hoja para mapear el nuevo puntaje -> PI y Grado
    pi_nuevo = pi_act
    calif_nuevo = calif_act
    fila_grado_header = None
    col_grado_inicio = None

    for r in range(1, 35):
        for c in range(1, 15):
            val_cel = str(ws_val.cell(r, c).value or "").strip().lower()
            if val_cel in ["grado de riesgo", "calificación", "calificacion"]:
                if "puntaje" in str(ws_val.cell(r, c + 1).value or "").lower() or "rango" in str(ws_val.cell(r, c + 1).value or "").lower():
                    fila_grado_header = r
                    col_grado_inicio = c
                    break
        if fila_grado_header:
            break

    if fila_grado_header and col_grado_inicio:
        for r_g in range(fila_grado_header + 1, fila_grado_header + 25):
            grado_txt = str(ws_val.cell(r_g, col_grado_inicio).value or "").strip()
            rango_pts = str(ws_val.cell(r_g, col_grado_inicio + 1).value or "").strip()
            pi_cel = ws_val.cell(r_g, col_grado_inicio + 2).value
            if grado_txt and rango_pts and evaluar_intervalo(pts_nuevo, rango_pts):
                calif_nuevo = grado_txt
                if isinstance(pi_cel, (int, float)):
                    pi_nuevo = float(pi_cel)
                break

    # Recalcular % Reserva (EI = PI * SP) si SP está disponible
    res_nuevo = res_act
    if isinstance(pi_nuevo, (int, float)) and isinstance(sp_act, (int, float)):
        res_nuevo = round(float(pi_nuevo) * float(sp_act), 6)

    return {
        "pts_act": pts_act,
        "pts_nuevo": pts_nuevo,
        "pi_act": pi_act,
        "pi_nuevo": pi_nuevo,
        "res_act": res_act,
        "res_nuevo": res_nuevo,
        "calif_act": calif_act,
        "calif_nuevo": calif_nuevo,
    }


def ejecutar_auditoria(bytes_vac, nombre_vac, bytes_buro, bytes_pre, gob_extra_bytes=None, gob_extra_name=""):
    errores_llenado = []
    alertas_sin_impacto = []
    avisos_preventivos = []
    delta_pts_ponderado_total = 0.0

    def registrar_error(hoja, fila, col, nuevo_val, motivo, campo="", val_antes="", val_despues="", soporte="", delta_pond=0.0):
        nonlocal delta_pts_ponderado_total
        for e in errores_llenado:
            if e["hoja"] == hoja and e["fila"] == fila and e["col"] == col and e["motivo"] == motivo:
                return
        delta_pts_ponderado_total += delta_pond
        errores_llenado.append({
            "hoja": hoja,
            "fila": fila,
            "col": col,
            "nuevo_val": nuevo_val,
            "motivo": motivo,
            "campo": campo,
            "val_antes": val_antes,
            "val_despues": val_despues,
            "soporte": soporte,
            "delta_pond": delta_pond,
        })

    # 1. Leer archivos
    wb_vac = convertir_vaciado_pdf_a_workbook(bytes_vac) if nombre_vac.lower().endswith(".pdf") else openpyxl.load_workbook(io.BytesIO(bytes_vac), data_only=True)
    reader_bc = pypdf.PdfReader(io.BytesIO(bytes_buro))
    texto_buro_completo = "\n".join([(p.extract_text() or "") for p in reader_bc.pages])
    wb_pre_val = openpyxl.load_workbook(io.BytesIO(bytes_pre), data_only=True)
    wb_pre_form = openpyxl.load_workbook(io.BytesIO(bytes_pre), data_only=False)

    # 2. Detectar pestaña activa
    hoja_modelo = None
    for candidata in ["Corporativos(Anexo 22)", "Pymes(Anexo 21)", "Entidades Financieras(Anexo 20)"]:
        if candidata in wb_pre_val.sheetnames:
            b4_raw = str(wb_pre_val[candidata]["B4"].value or "").replace("Nombre:", "").strip()
            if b4_raw:
                hoja_modelo = candidata
                break
    if not hoja_modelo:
        for candidata in ["Corporativos(Anexo 22)", "Pymes(Anexo 21)", "Entidades Financieras(Anexo 20)"]:
            if candidata in wb_pre_val.sheetnames and wb_pre_val[candidata]["C6"].value not in [None, 0, "0", ""]:
                hoja_modelo = candidata
                break
    if not hoja_modelo:
        return {"error_fatal": "No se detectó ninguna pestaña con datos capturados en el Modelo de Precalificación."}

    ws_val = wb_pre_val[hoja_modelo]
    ws_form = wb_pre_form[hoja_modelo]
    nombre_cliente = str(ws_val["B4"].value or "").replace("Nombre:", "").strip() or "Cliente"

    # 3. Validar Sector y SCIAN
    sector_excel = str(ws_val["C10"].value or "").strip()
    fila_cod_excel = 14 if "Pymes" in hoja_modelo else 15
    celda_cod_ref = f"C{fila_cod_excel}"
    codigo_excel_num = re.sub(r"\D", "", str(ws_val[celda_cod_ref].value or ""))
    sector_desde_codigo_excel = mapear_scian_a_sector_cub(codigo_excel_num)

    if not sector_excel:
        sec_sug = sector_desde_codigo_excel or "Comercio"
        registrar_error(
            hoja_modelo, 10, 3, sec_sug,
            "[Celda C10] El campo 'Sector' está vacío.",
            campo="C10 (Sector)", val_antes="(Vacío)", val_despues=sec_sug, soporte=f"SCIAN {codigo_excel_num}"
        )
    elif sector_desde_codigo_excel and sector_excel.lower() != sector_desde_codigo_excel.lower():
        registrar_error(
            hoja_modelo, 10, 3, sector_desde_codigo_excel,
            f"[Celda C10] Inconsistencia interna: en {celda_cod_ref} capturaste código '{codigo_excel_num}' ({sector_desde_codigo_excel}), pero en C10 seleccionaste '{sector_excel}'.",
            campo="C10 (Sector)", val_antes=sector_excel, val_despues=sector_desde_codigo_excel, soporte=f"SCIAN {codigo_excel_num} ({celda_cod_ref})"
        )
    sector_activo = sector_excel

    # 4. Validar Ventas Netas, Vigencia EEFF y Tamaño en UDIs (con detección automática de USD)
    hoja_edo_res = next(
        (wb_vac[h] for h in wb_vac.sheetnames if h.strip().lower() in ["edo. res.", "edo res", "estado de resultados", "resultados"]),
        None,
    )
    if not hoja_edo_res:
        return {"error_fatal": "No se encontró la hoja 'Edo. Res.' en el archivo de Vaciado / EEFF."}

    texto_enc = []
    for h_chk in [hoja_edo_res.title, "Carátula"]:
        if h_chk in wb_vac.sheetnames:
            ws_chk = wb_vac[h_chk]
            for r_c in range(1, 15):
                for c_c in range(1, 12):
                    v_c = ws_chk.cell(r_c, c_c).value
                    if isinstance(v_c, str) and v_c.strip():
                        texto_enc.append(v_c.lower())
    enc_txt = " ".join(texto_enc)

    es_usd = any(k in enc_txt for k in ["dólares", "dolares", "usd", "us$"])
    es_miles = any(k in enc_txt for k in ["miles de pesos", "cifras en miles", "(miles)", "en miles"])
    es_pesos_enteros = ("en pesos" in enc_txt and not es_miles and not es_usd)

    factor_conv = 1.0
    if es_usd:
        tc_usd = detectar_tipo_cambio_vaciado(wb_vac)
        factor_conv = tc_usd if es_miles else (tc_usd / 1000.0)
    elif es_pesos_enteros:
        factor_conv = 1.0 / 1000.0

    fila_ventas = next((r for r in range(1, 20) if str(hoja_edo_res.cell(r, 1).value or "").strip().lower() in ["ventas netas", "ventas"]), None)
    ventas_vac, col_periodo_res, fecha_periodo_res, fecha_cierre_dt = None, None, "", None
    es_dictaminado, evidencia_dictamen, ventas_udis = False, "", 0.0

    if fila_ventas:
        cols_anuales, cols_interinas = [], []
        for c in range(2, 11):
            val_v = hoja_edo_res.cell(fila_ventas, c).value
            enc_fecha = hoja_edo_res.cell(4, c).value
            if isinstance(val_v, (int, float)) and abs(float(val_v)) > 10 and enc_fecha is not None:
                f_str = str(enc_fecha).lower()
                if "12-31" in f_str or "diciembre" in f_str or getattr(enc_fecha, "month", None) == 12:
                    cols_anuales.append(c)
                else:
                    cols_interinas.append(c)

        col_periodo_res = cols_anuales[-1] if cols_anuales else (cols_interinas[-1] if cols_interinas else None)
        if col_periodo_res:
            ventas_vac = abs(float(hoja_edo_res.cell(fila_ventas, col_periodo_res).value)) * factor_conv
            enc_raw = hoja_edo_res.cell(4, col_periodo_res).value
            fecha_periodo_res = str(enc_raw)[:10]
            if isinstance(enc_raw, datetime):
                fecha_cierre_dt = enc_raw
            else:
                m_f = re.search(r"(20\d{2})-(\d{2})-(\d{2})", fecha_periodo_res)
                if m_f:
                    fecha_cierre_dt = datetime(int(m_f.group(1)), int(m_f.group(2)), int(m_f.group(3)))

            dict_raw = str(hoja_edo_res.cell(5, col_periodo_res).value or "").strip()
            if any(k in dict_raw.lower() for k in ["dictaminad", "garcía", "despacho", "deloitte", "pwc", "pricewaterhouse", "kpmg", "ey", "ernst", "bdo", "grant thornton", "mazars", "rsm", "crowe"]):
                es_dictaminado = True
                coord_dict = f"{hoja_edo_res.title}!{openpyxl.utils.get_column_letter(col_periodo_res)}5"
                evidencia_dictamen = f"{coord_dict} reporta '{dict_raw}' (cierre {fecha_periodo_res})"

    if fecha_cierre_dt:
        fecha_ref_raw = ws_val["C5"].value
        fecha_ref_dt = fecha_ref_raw if isinstance(fecha_ref_raw, datetime) else datetime.now()
        meses_antig = (fecha_ref_dt.year - fecha_cierre_dt.year) * 12 + (fecha_ref_dt.month - fecha_cierre_dt.month)
        if meses_antig > 18:
            registrar_error(
                hoja_modelo, None, None, None,
                f"[Vigencia EEFF] El cierre financiero ({fecha_periodo_res}) tiene {meses_antig} meses de antigüedad (máximo CUB: 18 meses).",
                campo="Vigencia EEFF", val_antes=fecha_periodo_res, val_despues="Requiere cierre < 18 meses", soporte="Normativa CUB"
            )

    udi_modelo = float(ws_val["G19"].value or 0)
    if ventas_vac is not None and udi_modelo > 0:
        ventas_udis = ventas_vac / udi_modelo
        if ventas_udis < 14000 and "Corporativos" in hoja_modelo:
            registrar_error(
                hoja_modelo, None, None, None,
                f"[Anexo Incorrecto] Ventas equivalen a {ventas_udis:,.2f} miles de UDIs (<14M). Debe usarse 'Pymes(Anexo 21)'.",
                campo="Pestaña Normativa", val_antes="Corporativos (Anexo 22)", val_despues="Pymes (Anexo 21)", soporte=f"{ventas_udis:,.2f} miles UDIs"
            )
            if "Pymes(Anexo 21)" in wb_pre_val.sheetnames:
                hoja_modelo = "Pymes(Anexo 21)"
                ws_val = wb_pre_val[hoja_modelo]
                ws_form = wb_pre_form[hoja_modelo]
        elif ventas_udis >= 14000 and "Pymes" in hoja_modelo:
            registrar_error(
                hoja_modelo, None, None, None,
                f"[Anexo Incorrecto] Ventas equivalen a {ventas_udis:,.2f} miles de UDIs (>=14M). Debe usarse 'Corporativos(Anexo 22)'.",
                campo="Pestaña Normativa", val_antes="Pymes (Anexo 21)", val_despues="Corporativos (Anexo 22)", soporte=f"{ventas_udis:,.2f} miles UDIs"
            )
            if "Corporativos(Anexo 22)" in wb_pre_val.sheetnames:
                hoja_modelo = "Corporativos(Anexo 22)"
                ws_val = wb_pre_val[hoja_modelo]
                ws_form = wb_pre_form[hoja_modelo]

        if "Corporativos" in hoja_modelo:
            c14_val = str(ws_val["C14"].value or "").strip()
            es_grande_real = ventas_udis >= 54000
            dice_mayor_54 = ("mayores o iguales a 54" in c14_val.lower() or "mayores a 54" in c14_val.lower())
            dice_menor_54 = "menores a 54" in c14_val.lower()
            if es_grande_real and not dice_mayor_54:
                val_corr_c14 = "Ventas Netas anuales mayores o iguales a 54 millones de UDIS"
                registrar_error(
                    hoja_modelo, 14, 3, val_corr_c14,
                    f"[Celda C14] Debe ser '{val_corr_c14}' ({ventas_udis:,.2f} miles de UDIs >= 54M).",
                    campo="C14 (Tamaño Ventas)", val_antes=c14_val, val_despues=val_corr_c14, soporte=f"{ventas_udis:,.2f} miles UDIs"
                )
            elif not es_grande_real and not dice_menor_54:
                val_corr_c14 = "Ventas Netas anuales menores a 54 millones de UDIS"
                registrar_error(
                    hoja_modelo, 14, 3, val_corr_c14,
                    f"[Celda C14] Debe ser '{val_corr_c14}' ({ventas_udis:,.2f} miles de UDIs < 54M).",
                    campo="C14 (Tamaño Ventas)", val_antes=c14_val, val_despues=val_corr_c14, soporte=f"{ventas_udis:,.2f} miles UDIs"
                )

    # 5. Validar Vigencia Buró, Factor 1-A y Factor 1-B
    meses_es = {
        "enero": 1, "febrero": 2, "marzo": 3, "abril": 4, "mayo": 5, "junio": 6,
        "julio": 7, "agosto": 8, "septiembre": 9, "octubre": 10, "noviembre": 11, "diciembre": 12,
    }
    fecha_buro_dt = None
    m_bc_txt = re.search(
        r"(\d{1,2})\s+de\s+(enero|febrero|marzo|abril|mayo|junio|julio|agosto|septiembre|octubre|noviembre|diciembre)\s+de\s+(20\d{2})",
        texto_buro_completo,
        re.IGNORECASE,
    )
    if m_bc_txt:
        fecha_buro_dt = datetime(int(m_bc_txt.group(3)), meses_es[m_bc_txt.group(2).lower()], int(m_bc_txt.group(1)))
    elif isinstance(ws_val["C5"].value, datetime):
        fecha_buro_dt = ws_val["C5"].value

    if fecha_buro_dt:
        dias_buro = (datetime.now() - fecha_buro_dt).days
        if dias_buro > 92:
            registrar_error(
                hoja_modelo, None, None, None,
                f"[Vigencia Buró] La consulta del Buró ({fecha_buro_dt.strftime('%Y-%m-%d')}) tiene {dias_buro} días de antigüedad (excede los 3 meses permitidos).",
                campo="Vigencia Buró", val_antes=fecha_buro_dt.strftime("%d/%m/%Y"), val_despues="Consulta nueva requerida", soporte="Normativa CUB (92 días)"
            )

    def extraer_metrica_buro(nombre_campo):
        m = re.search(rf"{nombre_campo}\s+(\d+(?:\.\d+)?)", texto_buro_completo)
        return float(m.group(1)) if m else None

    bk_sat = extraer_metrica_buro("BK12_PCT_SAT")
    nbk_sat = extraer_metrica_buro("NBK12_PCT_SAT")
    total_cred_bancarios = (extraer_metrica_buro("BK12_NUM_CRED") or 0) + (extraer_metrica_buro("BK12_NUM_TC_ACT") or 0)
    nbk_num = extraer_metrica_buro("NBK12_NUM_CRED") or 0
    m_qcra = re.search(r"BK12_IND_QCRA\s+([01\-])", texto_buro_completo)
    bk_qcra = m_qcra.group(1) if m_qcra else None

    fila_encabezado = 26 if "Corporativos" in hoja_modelo else 25
    col_sector_inicio = next((c for c in range(1, ws_val.max_column + 1) if sector_activo.lower()[:6] in str(ws_val.cell(fila_encabezado, c).value or "").lower()), None)

    def obtener_mejor_opcion_tabla(fila_inicio, col_rango_idx):
        mejor_op, mejor_pts, r_t = None, -9999, fila_inicio
        while ws_val.cell(r_t, col_rango_idx).value is not None:
            op_txt = str(ws_val.cell(r_t, col_rango_idx).value).strip()
            pts_val = ws_val.cell(r_t, col_rango_idx + 1).value
            if isinstance(pts_val, (int, float)) and "sin informaci" not in op_txt.lower() and pts_val > mejor_pts:
                mejor_pts, mejor_op = pts_val, op_txt
            r_t += 1
        return mejor_op, mejor_pts

    peso_cuant = 0.85 if ("Corporativos" in hoja_modelo and ventas_udis >= 54000) else 1.0

    if col_sector_inicio:
        col_rango, col_sel, col_pts = col_sector_inicio, col_sector_inicio + 3, col_sector_inicio + 4
        letra_sel = openpyxl.utils.get_column_letter(col_sel)

        fila_1a_bk = 28 if "Corporativos" in hoja_modelo else 27
        fila_1a_nbk = 35 if "Corporativos" in hoja_modelo else 34
        sel_bk = str(ws_val.cell(fila_1a_bk, col_sel).value or "").strip()
        sel_nbk = str(ws_val.cell(fila_1a_nbk, col_sel).value or "").strip()
        pts_act_bk = ws_val.cell(fila_1a_bk, col_pts).value
        pts_act_nbk = ws_val.cell(fila_1a_nbk, col_pts).value
        mejor_bk, pts_bk = obtener_mejor_opcion_tabla(fila_1a_bk, col_rango)
        mejor_nbk, pts_nbk = obtener_mejor_opcion_tabla(fila_1a_nbk, col_rango)

        if total_cred_bancarios > 0 and bk_sat == 1.0 and mejor_bk and sel_bk != mejor_bk:
            dp_bk = ((pts_bk - float(pts_act_bk)) * peso_cuant) if isinstance(pts_act_bk, (int, float)) else 0.0
            registrar_error(
                hoja_modelo, fila_1a_bk, col_sel, mejor_bk,
                f"[Celda {letra_sel}{fila_1a_bk}] Factor 1-A Bancos tiene '{sel_bk}', debe ser '{mejor_bk}' ({pts_bk} pts) conforme a Buró (BK12_PCT_SAT = 1).",
                campo=f"{letra_sel}{fila_1a_bk} (1-A Bancos)", val_antes=sel_bk, val_despues=mejor_bk, soporte="Buró BK12_PCT_SAT = 1", delta_pond=dp_bk
            )
        if nbk_num > 0 and nbk_sat == 1.0 and mejor_nbk and sel_nbk != mejor_nbk:
            dp_nbk = ((pts_nbk - float(pts_act_nbk)) * peso_cuant) if isinstance(pts_act_nbk, (int, float)) else 0.0
            registrar_error(
                hoja_modelo, fila_1a_nbk, col_sel, mejor_nbk,
                f"[Celda {letra_sel}{fila_1a_nbk}] Factor 1-A No Bancos tiene '{sel_nbk}', debe ser '{mejor_nbk}' ({pts_nbk} pts) conforme a Buró (NBK12_PCT_SAT = 1).",
                campo=f"{letra_sel}{fila_1a_nbk} (1-A No Bancos)", val_antes=sel_nbk, val_despues=mejor_nbk, soporte="Buró NBK12_PCT_SAT = 1", delta_pond=dp_nbk
            )
        if "Pymes" in hoja_modelo and bk_qcra is not None:
            fila_1a_qcra = 40
            sel_qcra = str(ws_val.cell(fila_1a_qcra, col_sel).value or "").strip()
            esperado_qcra = "Sin información" if bk_qcra == "-" else bk_qcra
            if sel_qcra.lower() != esperado_qcra.lower():
                registrar_error(
                    hoja_modelo, fila_1a_qcra, col_sel, esperado_qcra,
                    f"[Celda {letra_sel}{fila_1a_qcra}] Factor 1-A Quitas/Reestructuras tiene '{sel_qcra}', debe ser '{esperado_qcra}' (BK12_IND_QCRA = '{bk_qcra}').",
                    campo=f"{letra_sel}{fila_1a_qcra} (1-A Quitas)", val_antes=sel_qcra, val_despues=esperado_qcra, soporte=f"Buró BK12_IND_QCRA = {bk_qcra}"
                )

        filas_1b = [44, 50] if "Corporativos" in hoja_modelo else [48, 53, 54]
        for r_1b in filas_1b:
            num_ind = ws_val.cell(r_1b, col_rango - 2).value
            nom_ind = str(ws_val.cell(r_1b, col_rango - 1).value or "").strip()
            if num_ind in [4, 5, 4.0, 5.0] and nom_ind:
                sel_1b = str(ws_val.cell(r_1b, col_sel).value or "").strip()
                mejor_op_1b, mejor_pts_1b = obtener_mejor_opcion_tabla(r_1b, col_rango)
                pts_act_1b = ws_val.cell(r_1b, col_pts).value
                coord_1b = f"{letra_sel}{r_1b}"
                if mejor_op_1b and sel_1b != mejor_op_1b and pts_act_1b != mejor_pts_1b:
                    dp_1b = ((mejor_pts_1b - float(pts_act_1b)) * peso_cuant) if isinstance(pts_act_1b, (int, float)) else 0.0
                    registrar_error(
                        hoja_modelo, r_1b, col_sel, mejor_op_1b,
                        f"[Celda {coord_1b}] Factor 1-B ('{nom_ind}') tiene '{sel_1b}' ({pts_act_1b} pts), debe ser '{mejor_op_1b}' ({mejor_pts_1b} pts) por política de precalificación.",
                        campo=f"{coord_1b} ({nom_ind})", val_antes=sel_1b, val_despues=mejor_op_1b, soporte="Política Precalificación CUB", delta_pond=dp_1b
                    )

    # 6. Validar Gobierno Corporativo (Base OnBase + Respaldos .tif / .html)
    def pts_cualitativo(fila_ini, texto_op):
        if not texto_op:
            return None
        t_low = texto_op.strip().lower()
        for r_q in range(fila_ini, fila_ini + 5):
            op_t = str(ws_val.cell(r_q, 3).value or "").strip().lower()
            p_t = ws_val.cell(r_q, 4).value
            if op_t and t_low == op_t and isinstance(p_t, (int, float)):
                return int(p_t)
        return None

    num_cliente_car = str(wb_vac["Carátula"]["G14"].value or "").strip() if "Carátula" in wb_vac.sheetnames else ""
    fecha_str_gob = ""
    opcion_cli_esperada, evidencia_cli = None, ""
    opcion_aud_esperada, evidencia_aud = None, ""
    opcion_gob_esperada, evidencia_gob = None, ""
    opcion_acc_esperada, evidencia_acc = None, ""
    encontrado_vigente_en_base = False

    if "Corporativos" in hoja_modelo and ventas_udis >= 54000:
        df_gob = obtener_base_gobierno_corporativo()
        if df_gob is not None:
            coinc = pd.DataFrame()
            if num_cliente_car and num_cliente_car.isdigit():
                coinc = df_gob[df_gob["Numero"].astype(str).str.strip() == num_cliente_car]
            if coinc.empty:
                nombre_limpio = re.sub(
                    r"\b(s\.?a\.?p?\.?i?\.?|de\s+c\.?v\.?|s\.?\s*de\s+r\.?l\.?)\b",
                    "",
                    nombre_cliente,
                    flags=re.IGNORECASE,
                ).strip()
                palabras_clave = [p for p in nombre_limpio.split() if len(p) > 2][:2]
                if palabras_clave:
                    patron = ".*".join(map(re.escape, palabras_clave))
                    coinc = df_gob[df_gob["Nombre"].astype(str).str.contains(patron, case=False, na=False, regex=True)]

            if not coinc.empty:
                registro_gob = coinc.iloc[0]
                fecha_doc_gob = registro_gob["Fecha_dt"]
                fecha_str_gob = str(registro_gob["Fecha_Emision"])
                fecha_venc_str = str(registro_gob.get("Fecha_Vencimiento") or "")

                fecha_ref_dt = ws_val["C5"].value if isinstance(ws_val["C5"].value, datetime) else datetime.now()
                meses_gob = (fecha_ref_dt.year - fecha_doc_gob.year) * 12 + (fecha_ref_dt.month - fecha_doc_gob.month) if pd.notna(fecha_doc_gob) else 0
                dias_rest = registro_gob.get("Dias_Restantes", None)

                if (meses_gob > 18 or (pd.notna(dias_rest) and float(dias_rest) < 0)) and not gob_extra_bytes:
                    registrar_error(
                        hoja_modelo, None, None, None,
                        f"[Gobierno Corporativo VENCIDO] El cuestionario en OnBase fue emitido el {fecha_str_gob} (venció el {fecha_venc_str}, supera los 18 meses CUB); requiere actualización.",
                        campo="Vigencia OnBase", val_antes=fecha_str_gob, val_despues="Actualización requerida (>18 meses)", soporte="OnBase CUB"
                    )
                elif not (meses_gob > 18 or (pd.notna(dias_rest) and float(dias_rest) < 0)):
                    encontrado_vigente_en_base = True
                    est_txt = str(registro_gob.get("Estatus_Vigencia") or "")
                    if any(k in est_txt for k in ["PRÓXIMO", "CRÍTICO"]):
                        avisos_preventivos.append(
                            f"Vigencia Gobierno Corporativo (OnBase): {est_txt} — emitido el {fecha_str_gob}, vence el {fecha_venc_str}. Aún es válido para esta precalificación, pero conviene recabar actualización."
                        )

                    if pd.notna(registro_gob.get("PorcentajeClientes")):
                        pct_c = float(registro_gob["PorcentajeClientes"])
                        if pct_c < 15:
                            opcion_cli_esperada = "Menos del 15% de las ventas totales anuales de la empresa están concentradas en los tres principales clientes al cierre del ejercicio anual."
                        elif pct_c <= 35:
                            opcion_cli_esperada = "Entre 15% y 35% de las ventas totales anuales de la empresa están concentradas en los tres principales clientes al cierre del ejercicio anual."
                        else:
                            opcion_cli_esperada = "Más del 35% de las ventas totales anuales de la empresa están concentradas en los tres principales clientes al cierre del ejercicio anual."
                        evidencia_cli = f"concentración reportada: {pct_c:.0f}%"

                    aud_val_b = str(registro_gob.get("Auditados") or "").strip()
                    if "2" in aud_val_b or "dos" in aud_val_b.lower():
                        opcion_aud_esperada = "Estados financieros auditados durante los 2 últimos años."
                        evidencia_aud = f"reportado: '{aud_val_b}'"
                    elif "no auditados" in aud_val_b.lower() or "último año" in aud_val_b.lower():
                        opcion_aud_esperada = "Estados financieros auditados durante el último año o no auditados."
                        evidencia_aud = f"reportado: '{aud_val_b}'"

                    gob_val_b = str(registro_gob.get("EstructuraOrganizacional") or "").strip()
                    if "alineada" in gob_val_b.lower():
                        opcion_gob_esperada = "La estructura organizacional está alineada con los objetivos del negocio y el entorno de control interno es sólido."
                        evidencia_gob = "reportado: alineada y control interno sólido"
                    elif "inconsistente" in gob_val_b.lower():
                        opcion_gob_esperada = "La estructura organizacional se encuentra de alguna manera inconsistente con respecto a los actuales objetivos del negocio. "
                        evidencia_gob = f"reportado: '{gob_val_b}'"
                    elif "debilidades" in gob_val_b.lower():
                        opcion_gob_esperada = "Existen claras debilidades en la estructura organizacional que ponen en alto riesgo la capacidad de generar flujos de efectivo sostenible para enfrentar sus obligaciones de deuda."
                        evidencia_gob = f"reportado: '{gob_val_b}'"

                    if pd.notna(registro_gob.get("ComposicionAccionaria")):
                        pct_a = float(registro_gob["ComposicionAccionaria"])
                        if pct_a > 33:
                            opcion_acc_esperada = "Un solo grupo o persona tiene más del 33% de la tenencia accionaria."
                        elif pct_a >= 10:
                            opcion_acc_esperada = "Un solo grupo o persona tiene entre el 10% y el 33% de la tenencia accionaria."
                        else:
                            opcion_acc_esperada = "Un solo grupo o persona tiene menos del 10% de la tenencia accionaria."
                        evidencia_acc = f"participación mayoritaria: {pct_a:.0f}%"

        # Lectura de archivo .tif o .html subido en recuadro 4
        if gob_extra_bytes:
            if gob_extra_name.lower().endswith((".tif", ".tiff")) and OCR_DISPONIBLE:
                with Image.open(io.BytesIO(gob_extra_bytes)) as img_gob:
                    texto_tif_gob = "\n".join(
                        pytesseract.image_to_string(frame.convert("L"), lang="spa")
                        for frame in ImageSequence.Iterator(img_gob)
                    )
                if not fecha_str_gob:
                    fecha_str_gob = datetime.now().strftime("%d/%m/%Y")
                if re.search(r"consejo de administraci[oó]n|administrador [uú]nico|comisario|asamblea", texto_tif_gob, re.IGNORECASE):
                    opcion_gob_esperada = "La estructura organizacional está alineada con los objetivos del negocio y el entorno de control interno es sólido."
                    evidencia_gob = "acreditado en cuestionario .tif adjunto"
                if re.search(r"([3-9][4-9]|[4-9]\d|100)\s*%", texto_tif_gob):
                    opcion_acc_esperada = "Un solo grupo o persona tiene más del 33% de la tenencia accionaria."
                    evidencia_acc = "participación >33% en cuestionario .tif adjunto"
            else:
                html_txt = gob_extra_bytes.decode("utf-8", errors="ignore")
                m_f_h = re.search(r"Fecha\s+Documento[^<]*</[^>]+>\s*<[^>]+>(\d{2}/\d{2}/\d{4})", html_txt, re.IGNORECASE)
                if m_f_h:
                    fecha_str_gob = m_f_h.group(1)
        elif not encontrado_vigente_en_base:
            avisos_preventivos.append(
                "No se tiene cuestionario vigente de Gobierno Corporativo para este cliente. "
                "Sube el archivo de OnBase (.tif o .html) en el recuadro 4 para validar los criterios cualitativos."
            )

        if not opcion_aud_esperada and es_dictaminado:
            opcion_aud_esperada = "Estados financieros auditados durante los 2 últimos años."
            evidencia_aud = evidencia_dictamen

        if not opcion_acc_esperada and "Carátula" in wb_vac.sheetnames:
            ws_car = wb_vac["Carátula"]
            for r_c in range(15, 32):
                nom_acc = str(ws_car.cell(r_c, 1).value or "").strip()
                for c_p in range(6, 10):
                    val_p = ws_car.cell(r_c, c_p).value
                    if nom_acc and isinstance(val_p, (int, float)):
                        pct_real = val_p * 100.0 if val_p <= 1.0001 else float(val_p)
                        if 33.0 < pct_real <= 100.0:
                            col_l_acc = openpyxl.utils.get_column_letter(c_p)
                            opcion_acc_esperada = "Un solo grupo o persona tiene más del 33% de la tenencia accionaria."
                            evidencia_acc = f"Carátula!A{r_c}:{col_l_acc}{r_c} reporta '{nom_acc}' con {pct_real:.2f}%"
                            break
                if opcion_acc_esperada:
                    break

        sel_cli = str(ws_val["F103"].value or "").strip()
        sel_aud = str(ws_val["F108"].value or "").strip()
        sel_gob = str(ws_val["F112"].value or "").strip()
        sel_acc = str(ws_val["F117"].value or "").strip()

        cualitativos_revisar = [
            (103, "Clientes", sel_cli, opcion_cli_esperada, evidencia_cli),
            (108, "EEFF Auditados", sel_aud, opcion_aud_esperada, evidencia_aud),
            (112, "Estructura Organizacional", sel_gob, opcion_gob_esperada, evidencia_gob),
            (117, "Composición Accionaria", sel_acc, opcion_acc_esperada, evidencia_acc),
        ]
        for fila_q, nom_q, val_act_q, val_esp_q, dato_q in cualitativos_revisar:
            if val_esp_q and val_act_q.strip() != val_esp_q.strip():
                p_act = pts_cualitativo(fila_q, val_act_q)
                p_esp = pts_cualitativo(fila_q, val_esp_q)
                efecto_txt = ""
                dp_q_pond = 0.0
                if p_act is not None and p_esp is not None:
                    diff_p = p_esp - p_act
                    dp_q_pond = diff_p * 0.15
                    signo = "+" if diff_p > 0 else ""
                    efecto_txt = f" | {'Sube' if diff_p > 0 else 'Baja'} de {p_act} a {p_esp} pts ({signo}{diff_p} pts)"
                msg = f"[Celda F{fila_q}] ({nom_q}): Tiene '{val_act_q}', debe ser '{val_esp_q}' ({dato_q}{efecto_txt})."
                registrar_error(
                    hoja_modelo, fila_q, 6, val_esp_q, msg,
                    campo=f"F{fila_q} ({nom_q})", val_antes=val_act_q, val_despues=val_esp_q,
                    soporte=f"OnBase ({dato_q}{efecto_txt})", delta_pond=dp_q_pond
                )

    # 7. Validar Etapa 1 (C11), Línea (C7) y Factor 1-C (Corporativos)
    etapa_val = str(ws_val["C11"].value or "").strip()
    if etapa_val and "etapa 1" not in etapa_val.lower():
        registrar_error(
            hoja_modelo, 11, 3, "Etapa 1",
            f"[Celda C11] Dice '{etapa_val}'. Para precalificaciones debe ser 'Etapa 1'.",
            campo="C11 (Etapa)", val_antes=etapa_val, val_despues="Etapa 1", soporte="Normativa Precalificación"
        )

    linea_c7 = float(ws_val["C7"].value or 0)
    if linea_c7 <= 0:
        registrar_error(
            hoja_modelo, 7, 3, None,
            "[Celda C7] El Monto de la Línea solicitada está en 0.",
            campo="C7 (Monto Línea)", val_antes="0", val_despues="Capturar monto", soporte="Validación General"
        )

    if "Corporativos" in hoja_modelo:
        hoja_bal_gral = next(
            (wb_vac[h] for h in wb_vac.sheetnames if h.strip().lower() in ["bal. gral.", "bal gral", "balance general"]),
            None,
        )
        if hoja_bal_gral and col_periodo_res:
            def indexar_hoja_completa(ws_obj):
                mapa_conceptos = {}
                for r in range(1, ws_obj.max_row + 1):
                    txt_a = str(ws_obj.cell(r, 1).value or "").strip()
                    txt_b = str(ws_obj.cell(r, 2).value or "").strip()
                    nombre_fila = txt_a if txt_a and not txt_a.replace(".", "").isdigit() else txt_b
                    if nombre_fila:
                        valores_cols = {
                            c: float(ws_obj.cell(r, c).value) * factor_conv
                            for c in range(2, ws_obj.max_column + 1)
                            if isinstance(ws_obj.cell(r, c).value, (int, float))
                        }
                        clave_norm = re.sub(r"\s+", " ", nombre_fila.lower()).strip()
                        mapa_conceptos.setdefault(clave_norm, []).append((r, nombre_fila, valores_cols))
                return mapa_conceptos

            mapa_res = indexar_hoja_completa(hoja_edo_res)
            mapa_bal = indexar_hoja_completa(hoja_bal_gral)

            def obtener_valor_exacto(mapa, nombre_hoja, col_periodo, lista_nombres_exactos):
                for nombre_buscado in lista_nombres_exactos:
                    clave = nombre_buscado.lower().strip()
                    if clave in mapa:
                        for fila_r, _, cols_dict in mapa[clave]:
                            if fila_r < 88 and col_periodo in cols_dict:
                                coord = f"{openpyxl.utils.get_column_letter(col_periodo)}{fila_r}"
                                return abs(cols_dict[col_periodo]), f"{nombre_hoja}!{coord}"
                return None, None

            col_rango_1c = None
            clave_sec = sector_activo.lower()[:6]
            for r in range(20, 35):
                for c in range(1, ws_val.max_column + 1):
                    txt = str(ws_val.cell(r, c).value or "").lower()
                    if "sector" in txt and clave_sec in txt:
                        col_rango_1c = c
                        break
                if col_rango_1c:
                    break

            if col_rango_1c:
                col_num = col_rango_1c - 2
                col_nombre = col_rango_1c - 1
                col_sel_1c = col_rango_1c + 3
                col_pts_1c = col_rango_1c + 4
                col_calc_1c = col_rango_1c + 6
                col_insumo = col_rango_1c + 7
                col_etiqueta = col_insumo + 1

                fila_inicio_1c, fila_fin_1c = 55, 85
                for r in range(1, ws_val.max_row + 1):
                    t_nom = str(ws_val.cell(r, col_nombre).value or "").lower()
                    t_tot = str(ws_val.cell(r, col_rango_1c + 1).value or "").lower()
                    if "i-c" in t_nom or "factor de riesgo financiero" in t_nom:
                        fila_inicio_1c = r
                    elif "total de puntaje" in t_tot:
                        fila_fin_1c = r
                        break

                filas_indicadores_1c = [
                    r for r in range(fila_inicio_1c, fila_fin_1c)
                    if isinstance(ws_val.cell(r, col_num).value, int) and ws_val.cell(r, col_nombre).value
                ]

                reglas_exactas_insumos = [
                    (["ingresos anuales", "ventas netas"], mapa_res, hoja_edo_res.title, ["ventas netas", "ventas"]),
                    (["costo de ventas"], mapa_res, hoja_edo_res.title, ["costo de ventas"]),
                    (["gasto por interes"], mapa_res, hoja_edo_res.title, ["interés pagado", "interes pagado", "gastos financieros"]),
                    (["utilidad bruta"], mapa_res, hoja_edo_res.title, ["utilidad bruta"]),
                    (["activo total"], mapa_bal, hoja_bal_gral.title, ["activo total", "total activo"]),
                    (["activo circulante"], mapa_bal, hoja_bal_gral.title, ["total activos circulantes", "total activo circulante"]),
                    (["pasivo circulante"], mapa_bal, hoja_bal_gral.title, ["total pasivos circulantes", "total pasivo circulante"]),
                    (["efectivo"], mapa_bal, hoja_bal_gral.title, ["efectivo", "efectivo y equivalentes"]),
                    (["inversiones a corto plazo", "inversiones temporales"], mapa_bal, hoja_bal_gral.title, ["inversiones temporales", "inversiones a corto plazo"]),
                    (["clientes", "cuentas y documentos por cobrar"], mapa_bal, hoja_bal_gral.title, ["clientes"]),
                    (["proveedores", "acreedores"], mapa_bal, hoja_bal_gral.title, ["proveedores"]),
                ]

                insumos_corregidos = {}
                discrepancias_insumos = []

                for r_ins in range(fila_inicio_1c, fila_fin_1c):
                    etiqueta_raw = str(ws_val.cell(r_ins, col_etiqueta).value or "").strip()
                    etiqueta = etiqueta_raw.lower()
                    val_excel = ws_val.cell(r_ins, col_insumo).value
                    if etiqueta and isinstance(val_excel, (int, float)):
                        coord_ins = f"{openpyxl.utils.get_column_letter(col_insumo)}{r_ins}"
                        for claves_et, mapa_fuente, nom_hoja, nombres_exactos in reglas_exactas_insumos:
                            if any(k in etiqueta for k in claves_et):
                                val_v, ref_celda = obtener_valor_exacto(mapa_fuente, nom_hoja, col_periodo_res, nombres_exactos)
                                if val_v is not None and abs(float(val_excel) - val_v) > 1.5:
                                    r_ind_padre = max([ri for ri in filas_indicadores_1c if ri <= r_ins], default=None)
                                    rango_actual_ind = str(ws_val.cell(r_ind_padre, col_sel_1c).value or "").strip() if r_ind_padre else ""
                                    insumos_corregidos[coord_ins] = val_v
                                    discrepancias_insumos.append({
                                        "fila": r_ins, "col": col_insumo, "coord": coord_ins,
                                        "etiqueta": etiqueta_raw, "val_excel": float(val_excel),
                                        "val_v": val_v, "ref": ref_celda,
                                        "r_ind_padre": r_ind_padre, "rango_actual": rango_actual_ind,
                                    })
                                break

                def evaluar_formula_dinamica(formula_str):
                    expr = formula_str.lstrip("=").strip()
                    def reemplazar_celda(match):
                        coord_c = match.group(0).upper()
                        if coord_c in insumos_corregidos:
                            return str(insumos_corregidos[coord_c])
                        val_c = ws_val[coord_c].value
                        return str(float(val_c)) if isinstance(val_c, (int, float)) else "0.0"
                    expr_num = re.sub(r"\b[A-Z]+\d+\b", reemplazar_celda, expr, flags=re.IGNORECASE)
                    return float(eval(expr_num, {"__builtins__": None}, {}))

                indicadores_con_error = set()
                for idx, r_ind in enumerate(filas_indicadores_1c):
                    nombre_ind = ws_val.cell(r_ind, col_nombre).value
                    r_limite_sig = filas_indicadores_1c[idx + 1] if (idx + 1) < len(filas_indicadores_1c) else fila_fin_1c
                    fila_sel = r_ind if ws_val.cell(r_ind, col_sel_1c).value is not None else (r_ind + 1)
                    sel_actual = str(ws_val.cell(fila_sel, col_sel_1c).value or "").strip()
                    pts_act_1c = ws_val.cell(fila_sel, col_pts_1c).value

                    fila_f, formula_excel = None, ""
                    for f_cand in range(r_ind, r_limite_sig):
                        f_txt = str(ws_form.cell(f_cand, col_calc_1c).value or "").strip()
                        if f_txt.startswith("=") and "VLOOKUP" not in f_txt.upper():
                            fila_f = f_cand
                            formula_excel = f_txt
                            break

                    val_calc = None
                    if formula_excel:
                        try:
                            val_calc = evaluar_formula_dinamica(formula_excel)
                        except Exception:
                            val_raw = ws_val.cell(fila_f, col_calc_1c).value if fila_f else None
                            val_calc = float(val_raw) if isinstance(val_raw, (int, float)) else None

                    if val_calc is not None:
                        rango_esperado, pts_esp_1c = None, None
                        for r_tab in range(r_ind, r_limite_sig):
                            val_r = ws_val.cell(r_tab, col_rango_1c).value
                            if val_r is not None and evaluar_intervalo(val_calc, str(val_r)):
                                rango_esperado = str(val_r).strip()
                                pts_esp_1c = ws_val.cell(r_tab, col_rango_1c + 1).value
                                break

                        coord_sel = f"{openpyxl.utils.get_column_letter(col_sel_1c)}{fila_sel}"
                        es_porcentaje = ("%" in sel_actual) or (rango_esperado and "%" in rango_esperado)
                        val_fmt = f"{val_calc*100:.2f}%" if es_porcentaje else f"{val_calc:.2f}"

                        if rango_esperado and sel_actual != rango_esperado:
                            indicadores_con_error.add(r_ind)
                            dp_1c = ((float(pts_esp_1c) - float(pts_act_1c)) * peso_cuant) if isinstance(pts_esp_1c, (int, float)) and isinstance(pts_act_1c, (int, float)) else 0.0
                            registrar_error(
                                hoja_modelo, fila_sel, col_sel_1c, rango_esperado,
                                f"[Celda {coord_sel}] '{nombre_ind}': Cálculo = {val_fmt}. Tiene '{sel_actual}', debe ser '{rango_esperado}'.",
                                campo=f"{coord_sel} ({nombre_ind})", val_antes=sel_actual, val_despues=rango_esperado,
                                soporte=f"Cálculo EEFF = {val_fmt}", delta_pond=dp_1c
                            )

                for d in discrepancias_insumos:
                    if d["r_ind_padre"] not in indicadores_con_error:
                        rango_tag = f" ('{d['rango_actual']}')" if d["rango_actual"] else ""
                        alertas_sin_impacto.append(
                            f"[Celda {d['coord']}] Insumo '{d['etiqueta']}' tiene '{d['val_excel']:,.2f}' vs {d['ref']} ('{d['val_v']:,.2f}'). No requiere ajuste porque continúa dentro del mismo intervalo normativo{rango_tag}."
                        )
                    else:
                        registrar_error(
                            hoja_modelo, d["fila"], d["col"], round(d["val_v"], 2),
                            f"[Celda {d['coord']}] Insumo '{d['etiqueta']}' tiene '{d['val_excel']:,.2f}', debe ser '{d['val_v']:,.2f}' ({d['ref']}).",
                            campo=f"{d['coord']} ({d['etiqueta']})", val_antes=f"{d['val_excel']:,.2f}",
                            val_despues=f"{d['val_v']:,.2f}", soporte=d["ref"]
                        )

    # Generar archivo corregido en memoria
    excel_corregido_bytes = None
    if errores_llenado:
        wb_salida = openpyxl.load_workbook(io.BytesIO(bytes_pre), data_only=False)
        for e in errores_llenado:
            if e["fila"] and e["col"] and e["nuevo_val"] is not None:
                escribir_celda_segura(wb_salida[e["hoja"]], e["fila"], e["col"], e["nuevo_val"])
        buf = io.BytesIO()
        wb_salida.save(buf)
        excel_corregido_bytes = buf.getvalue()

    resumen_calif = calcular_nuevo_resultado_cub(ws_val, hoja_modelo, delta_pts_ponderado_total)

    return {
        "nombre_cliente": nombre_cliente,
        "hoja_modelo": hoja_modelo,
        "resumen_calif": resumen_calif,
        "delta_pond": round(delta_pts_ponderado_total, 2),
        "errores": errores_llenado,
        "avisos_preventivos": avisos_preventivos,
        "alertas_sin_impacto": list(dict.fromkeys(alertas_sin_impacto)),
        "fecha_str_gob": fecha_str_gob,
        "excel_bytes": excel_corregido_bytes,
    }


# ==============================================================================
# INTERFAZ VISUAL MINIMALISTA PARA EL ANALISTA (4 RECUADROS EN UNA SOLA FILA)
# ==============================================================================
st.title("🛡️ Autocontrol de Precalificación (CUB)")
st.caption("🔒 **Privacidad garantizada:** Los archivos se procesan exclusivamente en memoria temporal y se eliminan al limpiar la sesión.")

k = st.session_state["uploader_key"]
col1, col2, col3, col4 = st.columns(4)

with col1:
    file_vaciado = st.file_uploader(
        "1️⃣ Vaciado / EEFF",
        type=["xlsx", "xlsm", "pdf"],
        key=f"vac_{k}",
    )
with col2:
    file_buro = st.file_uploader(
        "2️⃣ Buró de Crédito (PDF)",
        type=["pdf"],
        key=f"bur_{k}",
    )
with col3:
    file_precalif = st.file_uploader(
        "3️⃣ Modelo Precalificación",
        type=["xlsx", "xlsm"],
        key=f"pre_{k}",
    )
with col4:
    file_gob_nuevo = st.file_uploader(
        "4️⃣ Gob. Corporativo (Opcional)",
        type=["tif", "tiff", "html", "htm"],
        key=f"gob_{k}",
        help="Súbelo en .tif o .html únicamente si el sistema te indica que no hay registro vigente para este cliente.",
    )

st.markdown("")
if st.button("🔍 Validar mi Precalificación", type="primary", use_container_width=True):
    if not (file_vaciado and file_buro and file_precalif):
        st.error("⚠️ Sube los 3 documentos obligatorios (Vaciado/EEFF, Buró de Crédito y Modelo de Precalificación) para continuar.")
    else:
        with st.spinner("Auditando expediente contra normativa CUB y Gobierno Corporativo..."):
            gob_extra_bytes = file_gob_nuevo.read() if file_gob_nuevo else None
            gob_extra_name = file_gob_nuevo.name if file_gob_nuevo else ""
            st.session_state["resultado_auditoria"] = ejecutar_auditoria(
                file_vaciado.read(),
                file_vaciado.name,
                file_buro.read(),
                file_precalif.read(),
                gob_extra_bytes=gob_extra_bytes,
                gob_extra_name=gob_extra_name,
            )

# ==============================================================================
# RESULTADOS CON TARJETAS CORREGIDAS Y PESTAÑAS DE BITÁCORA
# ==============================================================================
res = st.session_state["resultado_auditoria"]
if res:
    if res.get("error_fatal"):
        st.error(res["error_fatal"])
    else:
        st.divider()
        st.subheader(f"🏢 {res['nombre_cliente']}")

        rc = res["resumen_calif"]
        errores = res["errores"]

        calif_act = rc["calif_act"]
        calif_nva = rc["calif_nuevo"]
        res_act_txt = f"{float(rc['res_act'])*100:.2f}%" if isinstance(rc["res_act"], (int, float)) else str(rc["res_act"] or "N/A")
        res_nva_txt = f"{float(rc['res_nuevo'])*100:.2f}%" if isinstance(rc["res_nuevo"], (int, float)) else str(rc["res_nuevo"] or "N/A")
        pi_act_txt = f"{float(rc['pi_act'])*100:.2f}%" if isinstance(rc["pi_act"], (int, float)) else "N/A"
        pi_nva_txt = f"{float(rc['pi_nuevo'])*100:.2f}%" if isinstance(rc["pi_nuevo"], (int, float)) else "N/A"

        m1, m2, m3, m4 = st.columns(4)
        m1.metric("Pestaña CUB", res["hoja_modelo"])
        m2.metric(
            "Calificación Correcta",
            calif_nva,
            delta=f"Antes: {calif_act}" if calif_nva != calif_act else "Sin cambio",
            delta_color="off",
        )
        m3.metric(
            "% Reserva Correcta",
            res_nva_txt,
            delta=f"Antes: {res_act_txt}" if res_nva_txt != res_act_txt else "Sin cambio",
            delta_color="off",
        )
        m4.metric("Ajustes Aplicados", len(errores))

        for av in res["avisos_preventivos"]:
            st.warning(f"⚠️ **{av}**")

        tab_resumen, tab_detalle = st.tabs([
            "📊 Resultado Correcto y Descarga",
            f"🔍 Bitácora de Correcciones ({len(errores)})",
        ])

        with tab_resumen:
            if not errores:
                st.success(
                    f"✅ **¡Precalificación aprobada!** Todos los campos coinciden con la documentación soporte. "
                    f"Calificación final: **{calif_nva}** | PI: **{pi_nva_txt}** | Reserva: **{res_nva_txt}**."
                )
            else:
                signo_p = "+" if res["delta_pond"] > 0 else ""
                pts_act_f = f"{float(rc['pts_act']):.2f}" if isinstance(rc["pts_act"], (int, float)) else "N/A"
                pts_nvo_f = f"{float(rc['pts_nuevo']):.2f}" if isinstance(rc["pts_nuevo"], (int, float)) else "N/A"

                st.info(
                    f"📌 **Resultado después de correcciones ({len(errores)} ajuste(s)):**\n\n"
                    f"* **Puntaje Total:** `{pts_act_f}` → **`{pts_nvo_f} pts`** ({signo_p}{res['delta_pond']} pts netos)\n"
                    f"* **Calificación CUB:** `{calif_act}` → **`{calif_nva}`**\n"
                    f"* **Probabilidad de Incumplimiento (PI):** `{pi_act_txt}` → **`{pi_nva_txt}`**\n"
                    f"* **Porcentaje de Reserva:** `{res_act_txt}` → **`{res_nva_txt}`**"
                )

                if res["excel_bytes"]:
                    nombre_limpio = re.sub(r'[\\/*?:"<>|]', "", res["nombre_cliente"]).strip()
                    st.download_button(
                        label="⬇️ Descargar Modelo de Precalificación Corregido (.xlsx)",
                        data=res["excel_bytes"],
                        file_name=f"Modelo Precalificación - {nombre_limpio} (Corregido).xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        type="primary",
                    )

        with tab_detalle:
            if not errores:
                st.success("✅ No se encontraron errores que corregir en el expediente.")
            else:
                df_bitacora = pd.DataFrame([
                    {
                        "Celda / Campo": e["campo"] or f"Fila {e['fila']}",
                        "Valor Capturado (Antes)": e["val_antes"],
                        "Valor Corregido (Después)": e["val_despues"],
                        "Soporte Documental": e["soporte"],
                    }
                    for e in errores
                ])
                st.dataframe(df_bitacora, use_container_width=True, hide_index=True)

                errores_onbase = [e for e in errores if e.get("fila") in [103, 108, 112, 117]]
                if errores_onbase:
                    f_ob = res["fecha_str_gob"] or "vigente"
                    st.markdown(f"#### 📋 Detalle Cuestionario de Gobierno Corporativo (OnBase — emitido el {f_ob})")
                    for e in errores_onbase:
                        st.markdown(f"* **{e['campo']}:** `{e['val_antes']}` → `{e['val_despues']}` *({e['soporte']})*")

            if res["alertas_sin_impacto"]:
                with st.expander(f"ℹ️ Ver {len(res['alertas_sin_impacto'])} observación(es) preventiva(s) sin impacto en calificación"):
                    for al in res["alertas_sin_impacto"]:
                        st.write(f"• {al}")

    st.divider()
    st.button(
        "🗑️ Borrar expediente de memoria y limpiar pantalla",
        on_click=limpiar_memoria_y_reiniciar,
        use_container_width=True,
    )
