import streamlit as st
import pandas as pd
import io
import re
import traceback
import unicodedata
from datetime import datetime, timedelta
from src.utils import leer_datos_completos

# --- 1. UTILIDADES ---
def limpiar_codificacion(texto):
    if not isinstance(texto, str): return texto
    return ''.join(c for c in unicodedata.normalize('NFD', texto) if unicodedata.category(c) != 'Mn')

def sanitizar_datos(lista_datos):
    datos_limpios = []
    for fila in lista_datos:
        if any(fila.values()): 
            fila_limpia = {limpiar_codificacion(str(k)).upper().strip(): limpiar_codificacion(str(v)).strip() for k, v in fila.items()}
            datos_limpios.append(fila_limpia)
    return datos_limpios

def obtener_valor_seguro(fila_dict, palabra_clave):
    pk = palabra_clave.replace(" ", "").replace("_", "")
    for k, v in fila_dict.items():
        if pk in str(k).replace(" ", "").replace("_", ""): return v
    return ""

def parsear_importe(imp_str):
    if pd.isna(imp_str) or not imp_str: return 0.0
    imp_cln = re.sub(r'[^\d,.]', '', str(imp_str))
    if not imp_cln: return 0.0
    if ',' in imp_cln and '.' in imp_cln:
        if imp_cln.rfind(',') > imp_cln.rfind('.'): imp_cln = imp_cln.replace('.', '').replace(',', '.')
        else: imp_cln = imp_cln.replace(',', '')
    elif ',' in imp_cln: imp_cln = imp_cln.replace(',', '.')
    try: return float(imp_cln)
    except: return 0.0

def formato_argentino(valor):
    if pd.isna(valor): return "$ 0,00"
    return f"$ {float(valor):,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")

def normalizar_cheque(series):
    s = series.astype(str).str.strip()
    s = s.str.replace(r"\.0$", "", regex=True)
    s = s.str.extract(r"(\d+)", expand=False)
    return s.fillna("").str.zfill(8)

# --- 2. LECTOR DE CARTERA ---
def extraer_cheques_csv(csv_buffer):
    csv_buffer.seek(0)
    bytes_data = csv_buffer.getvalue()
    texto_limpio = bytes_data.decode('latin-1', errors='replace')
    df = pd.read_csv(io.StringIO(texto_limpio), sep=',', on_bad_lines='skip')
    
    cheques = []
    df.columns = [limpiar_codificacion(str(c)).upper().strip() for c in df.columns]
    hoy = datetime.now().replace(hour=0, minute=0, second=0, microsecond=0)

    for _, row in df.iterrows():
        cartera = next((str(row[c]).upper() for c in df.columns if "CARTERA" in c or "NOMBRE" in c), "")
        if not cartera or cartera == "NAN" or "NOMBRE CARTERA" in cartera: continue
            
        venc = next((str(row[c]).strip() for c in df.columns if "FECHAVENC" in c), "")
        nro = next((str(row[c]).strip() for c in df.columns if ("NRO" in c or "CHEQUE" in c) and "CARTERA" not in c), "S/N")
        imp_s = next((str(row[c]).strip() for c in df.columns if "IMPORTE" in c), "0")
        imp_f = parsear_importe(imp_s)
        
        emp = "CTSA" if "CTSA" in cartera else ("3H" if any(x in cartera for x in ["3H", "3 H", "TRES H"]) else "OTRA")
        tip = "E-CHEQ" if "E-CHEQ" in cartera or "ECHEQ" in cartera else "FISICO"
        
        if imp_f > 0 and venc:
            try:
                v_dt = datetime.strptime(venc.replace('-', '/'), "%d/%m/%Y")
                cheques.append({
                    "empresa": emp, "tipo": tip, "nro": nro, 
                    "vencimiento_dt": v_dt, "importe": imp_f, 
                    "disponible": True, "es_corriente": v_dt <= hoy
                })
            except: pass
    return cheques

# --- 3. INSTRUCCIONES DE PAGO ---
def generar_instruccion_pago(fila_pago, cheques_usados, saldo):
    f_pago = str(obtener_valor_seguro(fila_pago, "FORMA DE PAGO")).upper()
    empresa = str(obtener_valor_seguro(fila_pago, "EMPRESA")).upper()
    
    if "EFECTIVO" in f_pago: return f"Pagar en efectivo ({empresa})"
    if "DOLAR" in f_pago: return f"Utilizar billetes de Dolar ({empresa})"
    if "BANCO" in f_pago: return "CUBRIR BANCO - Cheques propios emitidos"
    if "TRANSFERENCIA" in f_pago: return "Transferir desde Banco"
    
    if not cheques_usados:
        if "FISICO" in f_pago:
            if "CTSA" in empresa: return f"Sin calce. FIMEX: $ {saldo / 1.016:,.2f}"
            return "Sin calce relevante. Transferir"
        return "Sin calce. Transferir"
    
    detalles = [f"{ch['nro']} ($ {ch['importe']:,.2f})" + (" (Corr)" if ch['es_corriente'] else "") for ch in cheques_usados]
    txt = f"Endosar/Transferir {len(detalles)} val.: {', '.join(detalles)} por un total de $ {sum(c['importe'] for c in cheques_usados):,.2f}."
    
    if saldo > 0.01:
        if "FISICO" in f_pago and "CTSA" in empresa: txt += f" Diferencia FIMEX: $ {saldo / 1.016:,.2f}"
        else: txt += f" Saldo restante: $ {saldo:,.2f} (Transferir)"
    return txt

# --- 4. EXCEL MULTIPESTANA ---
def generar_excel_pro(df_det, df_res, df_sob):
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='xlsxwriter') as writer:
        workbook = writer.book
        fmt_money = workbook.add_format({'num_format': '#,##0.00', 'font_name': 'Arial', 'font_size': 10})
        fmt_text = workbook.add_format({'font_name': 'Arial', 'font_size': 10})
        fmt_wrap = workbook.add_format({'font_name': 'Arial', 'font_size': 10, 'text_wrap': True})
        
        df_det.to_excel(writer, index=False, sheet_name='Liquidacion')
        ws1 = writer.sheets['Liquidacion']
        
        for i, col in enumerate(df_det.columns):
            if col == "Instruccion":
                ws1.set_column(i, i, 45, fmt_wrap) 
            elif "Proveedor" in col:
                ws1.set_column(i, i, 30, fmt_text)
            else:
                ws1.set_column(i, i, max(len(col), 14), fmt_money if "Importe" in col else fmt_text)
                
        ws1.set_landscape() 
        ws1.set_paper(9) 
        ws1.set_margins(left=0.4, right=0.4, top=0.5, bottom=0.5)
        ws1.fit_to_pages(1, 0) 
        ws1.repeat_rows(0)
        
        df_res.to_excel(writer, index=False, sheet_name='Resumen_Caja')
        ws2 = writer.sheets['Resumen_Caja']
        ws2.set_column('A:A', 15, fmt_text)
        ws2.set_column('B:B', 35, fmt_text)
        ws2.set_column('C:C', 22, fmt_money)
        ws2.set_landscape()
        ws2.set_paper(9)
        ws2.fit_to_pages(1, 0)
        ws2.repeat_rows(0)
        
        df_sob.to_excel(writer, index=False, sheet_name='Cheques_Restantes')
        ws3 = writer.sheets['Cheques_Restantes']
        for i, col in enumerate(df_sob.columns):
            ws3.set_column(i, i, 16, fmt_money if "Importe" in col else fmt_text)
        ws3.set_landscape()
        ws3.set_paper(9)
        ws3.fit_to_pages(1, 0)
        ws3.repeat_rows(0)
            
    return output.getvalue()

# --- 5. INTERFAZ ---
st.set_page_config(page_title="Tesoreria Inteligente", layout="wide")
st.title("Optimizador de Tesoreria")

try:
    with st.spinner("Conectando con base de deudas..."):
        deudas_raw = sanitizar_datos(leer_datos_completos())
        todos_prov = sorted(list(set([obtener_valor_seguro(d, "PROVEEDOR") for d in deudas_raw if obtener_valor_seguro(d, "PROVEEDOR")])))
except Exception as e:
    st.error("Error grave al conectar con la base de Google Sheets:")
    st.code(traceback.format_exc(), language="python")
    st.stop()

with st.sidebar:
    st.header("Entrada de Datos")
    csv_file = st.file_uploader("Subir Cartera Sistema (CSV)", type="csv")
    st.divider()
    max_ch = st.slider("Max cheques por pago", 1, 10, 8)
    porc_impacto = st.slider("Impacto minimo (%)", 1, 100, 20)
    st.divider()
    excluidos = st.multiselect("Excluir proveedores:", todos_prov)

# --- CREACION DE PESTANAS ---
tab_pagos, tab_conciliacion = st.tabs(["Optimizador de Pagos", "Conciliacion de E-Cheqs"])

# ==========================================
# PESTANA 1: OPTIMIZADOR DE PAGOS
# ==========================================
with tab_pagos:
    if st.button("Procesar Plan de Pagos", type="primary"):
        if not csv_file: 
            st.error("Falta el CSV de la cartera. Subilo en el menu lateral.")
            st.stop()
        
        with st.spinner("Liquidando operaciones..."):
            try:
                cheques = extraer_cheques_csv(csv_file)
                if not cheques: st.stop()
                
                hoy = datetime.now().replace(hour=0, minute=0, second=0, microsecond=0)
                pagos = []
                
                for d in deudas_raw:
                    if obtener_valor_seguro(d, "PROVEEDOR") in excluidos: continue
                    try:
                        v_dt = datetime.strptime(obtener_valor_seguro(d, "VENCIMIENTO"), "%d/%m/%Y")
                        if v_dt <= hoy + timedelta(days=12):
                            pagos.append({"fila": d, "v_dt": v_dt, "importe": parsear_importe(obtener_valor_seguro(d, "IMPORTE")), "usados": [], "saldo": 0.0})
                    except: continue

                pagos.sort(key=lambda x: x['importe'], reverse=True)
                
                res_totales = {
                    "CTSA": {"TRANSFERENCIA": 0.0, "FIMEX (VALOR REAL)": 0.0, "CAJA EFECTIVO": 0.0, "DOLAR": 0.0, "CUBRIR BANCO": 0.0, "AHORRO FIMEX (1.6%)": 0.0},
                    "3H": {"TRANSFERENCIA": 0.0, "FIMEX (VALOR REAL)": 0.0, "CAJA EFECTIVO": 0.0, "DOLAR": 0.0, "CUBRIR BANCO": 0.0, "AHORRO FIMEX (1.6%)": 0.0}
                }

                for p in pagos:
                    p['saldo'] = p['importe']
                    fp = str(obtener_valor_seguro(p['fila'], "FORMA DE PAGO")).upper()
                    emp_n = "CTSA" if "CTSA" in str(obtener_valor_seguro(p['fila'], "EMPRESA")).upper() else "3H"
                    
                    if any(x in fp for x in ["CHEQUE", "ECHEQ", "E-CHEQ"]):
                        plazo = int(re.search(r'(\d+)', fp).group(1)) if re.search(r'(\d+)', fp) else 0
                        tgt = max(p['v_dt'], hoy) + timedelta(days=plazo)
                        t_req = "E-CHEQ" if "E-CHEQ" in fp or "ECHEQ" in fp else "FISICO"
                        
                        if emp_n == "3H":
                            cands = [c for c in cheques if c['disponible'] and c['empresa'] == emp_n and (c['es_corriente'] or (tgt-timedelta(days=7)) <= c['vencimiento_dt'] <= (tgt+timedelta(days=7)))]
                        else:
                            cands = [c for c in cheques if c['disponible'] and c['empresa'] == emp_n and c['tipo'] == t_req and (c['es_corriente'] or (tgt-timedelta(days=7)) <= c['vencimiento_dt'] <= (tgt+timedelta(days=7)))]
                        
                        cands.sort(key=lambda x: (not x['es_corriente'], -x['importe']))
                        t_usu, t_sum = [], 0.0
                        for c in cands:
                            if len(t_usu) < max_ch and (p['importe'] - t_sum) >= c['importe']:
                                t_usu.append(c); t_sum += c['importe']
                        
                        impacto = (t_sum / p['importe'] * 100) if p['importe'] > 0 else 0
                        
                        if impacto < porc_impacto:
                            cands.sort(key=lambda x: -x['importe'])
                            t_usu2, t_sum2 = [], 0.0
                            for c in cands:
                                if len(t_usu2) < max_ch and (p['importe'] - t_sum2) >= c['importe']:
                                    t_usu2.append(c); t_sum2 += c['importe']
                            
                            impacto2 = (t_sum2 / p['importe'] * 100) if p['importe'] > 0 else 0
                            if impacto2 > impacto:
                                t_usu, t_sum, impacto = t_usu2, t_sum2, impacto2

                        if impacto >= porc_impacto:
                            p['usados'] = t_usu
                            p['saldo'] = p['importe'] - t_sum
                            for ch in t_usu: ch['disponible'] = False
                        
                        if p['saldo'] > 0.01:
                            if "FISICO" in fp and emp_n == "CTSA":
                                res_totales[emp_n]["FIMEX (VALOR REAL)"] += p['saldo'] / 1.016
                                res_totales[emp_n]["AHORRO FIMEX (1.6%)"] += p['saldo'] - (p['saldo'] / 1.016)
                            else: res_totales[emp_n]["TRANSFERENCIA"] += p['saldo']
                    else:
                        key = "CAJA EFECTIVO" if "EFECTIVO" in fp else ("DOLAR" if "DOLAR" in fp else ("CUBRIR BANCO" if "BANCO" in fp else "TRANSFERENCIA"))
                        res_totales[emp_n][key] += p['importe']

                df_det = pd.DataFrame([{ 
                    "Empresa": obtener_valor_seguro(p['fila'], "EMPRESA"), 
                    "Vencimiento": p['v_dt'].strftime("%d/%m/%Y"), 
                    "Proveedor": obtener_valor_seguro(p['fila'], "PROVEEDOR"), 
                    "Importe": p['importe'], 
                    "Linea": obtener_valor_seguro(p['fila'], "LINEA"), 
                    "Forma Pago": obtener_valor_seguro(p['fila'], "FORMA DE PAGO"), 
                    "Instruccion": generar_instruccion_pago(p['fila'], p['usados'], p['saldo']) 
                } for p in pagos])
                
                lista_resumen = []
                for emp in ["CTSA", "3H"]:
                    for k, v in res_totales[emp].items():
                        if v != 0:
                            lista_resumen.append({"Empresa": emp, "Concepto": k, "Monto": v})
                
                df_res = pd.DataFrame(lista_resumen)
                df_sob = pd.DataFrame([{ "Empresa": c['empresa'], "Tipo": c['tipo'], "Nro": c['nro'], "Vencimiento": c['vencimiento_dt'].strftime("%d/%m/%Y"), "Importe": c['importe'] } for c in cheques if c['disponible']])

                st.success("Liquidacion procesada con exito!")
                
                df_det_vis = df_det.copy()
                df_det_vis['Importe'] = df_det_vis['Importe'].apply(formato_argentino)
                
                df_res_vis = df_res.copy()
                if not df_res_vis.empty:
                    df_res_vis['Monto'] = df_res_vis['Monto'].apply(formato_argentino)
                
                df_sob_vis = df_sob.copy()
                df_sob_vis['Importe'] = df_sob_vis['Importe'].apply(formato_argentino)
                
                col1, col2 = st.columns([2, 1])
                with col1:
                    st.subheader("Liquidacion Operativa")
                    st.dataframe(df_det_vis, use_container_width=True)
                with col2:
                    st.subheader("Resumen por Empresa")
                    st.dataframe(df_res_vis, use_container_width=True)
                    
                st.subheader("Cartera Sobrante")
                st.dataframe(df_sob_vis, use_container_width=True)

                excel_file = generar_excel_pro(df_det, df_res, df_sob)
                st.download_button("Descargar Reporte Completo", excel_file, "Liquidacion_Tesoreria.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", type="primary")

            except Exception as e:
                st.error("SE DETECTO UN ERROR EN EL SISTEMA. Mandame captura de esto:")
                st.code(traceback.format_exc(), language="python")

    st.divider()
    st.subheader("Como calcula y calza los pagos el sistema?")
    st.markdown("""
    El optimizador no empareja cheques al azar. Sigue reglas financieras estrictas para cuidar la liquidez de la empresa:

    1. **Prioridad por Volumen:** Las deudas se ordenan y atacan de mayor a menor importe.
    2. **Logica Hibrida de Cajas:** - **CTSA:** Es estrictamente rigurosa. Solo cruza cheques fisicos con deudas que pidan cheques fisicos, y e-cheqs con e-cheqs.
       - **3H:** Tiene calce universal. Si la deuda pide cualquier tipo de cheque, el sistema absorbe y utiliza cualquier valor disponible en la cartera de 3H (sin importar si es de papel o digital).
    3. **Ventana Financiera:** El vencimiento del cheque a entregar debe caer en una ventana de +/- 7 dias respecto a la fecha objetivo de pago del proveedor. 
    4. **Doble Motor de Calce:** Primero intenta armar el pago priorizando sacarse de encima los cheques que ya estan al dia. Si por culpa de los cheques chicos no logra llegar al impacto minimo, enciende el segundo motor y busca priorizar los cheques mas grandes para asegurar que el pago se haga.
    5. **Escudo Anti-Monedas:** Agrupa hasta el maximo de cheques permitidos. Si la combinacion no logra cubrir el % de impacto minimo de la deuda, el sistema rechaza el pago y manda la deuda entera a FIMEX o Transferencia.
    6. **Calculo FIMEX Inteligente:** Para deudas de CTSA, todo saldo sobrante se calcula automaticamente enviandolo a FIMEX (descontando el 1.6%).
    """)

# ==========================================
# PESTANA 2: CONCILIACION DE E-CHEQS
# ==========================================
with tab_conciliacion:
    st.write("Subi el reporte del banco para detectar e-cheqs faltantes en el sistema.")
    
    archivo_banco = st.file_uploader("Subir Excel/CSV del Banco", type=["csv", "xlsx"])
    
    if archivo_banco:
        if not csv_file:
            st.warning("[!] Primero subi el CSV de tu sistema (Cartera) en el menu lateral izquierdo.")
        else:
            try:
                if archivo_banco.name.endswith('.csv'):
                    df_banco = pd.read_csv(archivo_banco, encoding='latin-1', sep=None, engine='python')
                else:
                    df_banco = pd.read_excel(archivo_banco)
            except Exception as e:
                st.error(f"Error al leer el archivo del banco: {e}")
                st.stop()
                
            try:
                csv_file.seek(0)
                df_sistema = pd.read_csv(io.StringIO(csv_file.getvalue().decode('latin-1', errors='replace')), sep=',', on_bad_lines='skip')
            except Exception as e:
                st.error(f"Error al procesar el archivo del sistema: {e}")
                st.stop()

            col_banco = "Numero de ECHEQ"
            col_sistema = "Nro. Cheque"
            
            faltan_cols = []
            if col_banco not in df_banco.columns:
                faltan_cols.append(f"Banco (Falta '{col_banco}')")
            if col_sistema not in df_sistema.columns:
                faltan_cols.append(f"Sistema (Falta '{col_sistema}')")
                
            if not faltan_cols:
                df_banco['match_id'] = normalizar_cheque(df_banco[col_banco])
                df_sistema['match_id'] = normalizar_cheque(df_sistema[col_sistema])
                
                cheques_faltantes = df_banco[~df_banco['match_id'].isin(df_sistema['match_id'])].copy()
                cheques_faltantes = cheques_faltantes.drop(columns=['match_id'])
                
                st.subheader(f"[!] Cheques faltantes en el sistema: {len(cheques_faltantes)}")
                
                if not cheques_faltantes.empty:
                    st.dataframe(cheques_faltantes)
                    
                    output_faltantes = io.BytesIO()
                    with pd.ExcelWriter(output_faltantes, engine='xlsxwriter') as writer:
                        cheques_faltantes.to_excel(writer, index=False, sheet_name='Faltantes')
                    
                    st.download_button(
                        label="Descargar Faltantes (Excel)",
                        data=output_faltantes.getvalue(),
                        file_name="echeqs_faltantes.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    )
                else:
                    st.success("La cartera esta conciliada. No hay E-Cheqs pendientes de carga.")
            else:
                st.error(f"Error de formato. Revisar columnas: {', '.join(faltan_cols)}")