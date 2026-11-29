import os
import re
import io
import pandas as pd
from datetime import datetime
from google.oauth2 import service_account
from googleapiclient.discovery import build
from googleapiclient.http import MediaIoBaseDownload
from supabase import create_client, Client

# 1. CREDENCIALES Y CONEXIÓN
SCOPES = [
    'https://www.googleapis.com/auth/drive.readonly',
    'https://www.googleapis.com/auth/spreadsheets.readonly'
]
creds = service_account.Credentials.from_service_account_file('credenciales_google.json', scopes=SCOPES)
drive_service = build('drive', 'v3', credentials=creds)
sheets_service = build('sheets', 'v4', credentials=creds)

SUPABASE_URL = "https://ycookurixsbiugothhcm.supabase.co"
SUPABASE_KEY = os.environ.get("SUPABASE_SERVICE_ROLE_KEY", "").strip()
supabase: Client = create_client(SUPABASE_URL, SUPABASE_KEY)

# 2. IDs REALES DE TUS ARCHIVOS EN GOOGLE DRIVE
ID_CALLCENTER       = "1tgogZ1mvkUrH8xSrjJGov4_5XcJR0ENP4ALHx5EdABo"
ID_VENTAS           = "1WJByk3Dc6GyA7-OFjiKoppYuVm_eroteHagcxT-SORk"
ID_OPERACIONES_XLSX = "1-h8F-26f2OekmJrW5RG9sqy-zeZzeJpa"

# --- FUNCIONES DE LIMPIEZA Y UTILIDADES ---
def limpiar_rif(val):
    if pd.isna(val) or val is None: return ""
    return re.sub(r'[^A-Z0-9]', '', str(val).upper())

def limpiar_moneda(val):
    if pd.isna(val) or val is None or str(val).strip() == "": return 0.0
    txt = str(val).replace("Bs.S", "").replace("Bs.", "").replace("$", "").strip()
    if "," in txt and "." in txt:
        txt = txt.replace(".", "").replace(",", ".")
    elif "," in txt:
        txt = txt.replace(",", ".")
    try:
        return round(float(txt), 4)
    except ValueError:
        return 0.0

def limpiar_fecha(val):
    if pd.isna(val) or val is None: return None
    txt = str(val).strip()
    if txt in ["", "-", "N/A", "SS", "PROCESADO", "PENDIENTE"]:
        return None
    if isinstance(val, (datetime, pd.Timestamp)):
        return None if val.year < 2000 else val.strftime("%Y-%m-%d")
    for fmt in ("%d/%m/%Y", "%m/%d/%Y", "%d/%m/%y", "%Y-%m-%d"):
        try:
            dt = datetime.strptime(txt.split(" ")[0], fmt)
            return None if dt.year < 2000 else dt.strftime("%Y-%m-%d")
        except ValueError:
            continue
    return None

def insertar_en_lotes(tabla, registros, tamano=500):
    for i in range(0, len(registros), tamano):
        supabase.table(tabla).insert(registros[i:i + tamano]).execute()

def obtener_nombres_pestanas(spreadsheet_id):
    meta = sheets_service.spreadsheets().get(spreadsheetId=spreadsheet_id).execute()
    return [s['properties']['title'] for s in meta.get('sheets', [])]

def leer_pestana_sheet(spreadsheet_id, nombre_pestana, columnas="A1:Z"):
    # Usa comillas simples alrededor del nombre de pestaña para soportar espacios
    rango = f"'{nombre_pestana}'!{columnas}"
    res = sheets_service.spreadsheets().values().get(spreadsheetId=spreadsheet_id, range=rango).execute()
    filas = res.get('values', [])
    if len(filas) < 2: return pd.DataFrame()
    # Buscar la primera fila que realmente tenga encabezados (ej. RIF o FECHA)
    idx_header = 0
    for idx, fila in enumerate(filas[:5]):
        texto_fila = " ".join([str(c).upper() for c in fila])
        if "RIF" in texto_fila or "CLIENTES" in texto_fila or "RAZON SOCIAL" in texto_fila:
            idx_header = idx
            break
    headers = [str(h).strip().upper() for h in filas[idx_header]]
    data = [f + [None]*(len(headers)-len(f)) if len(f) < len(headers) else f[:len(headers)] for f in filas[idx_header+1:]]
    return pd.DataFrame(data, columns=headers)

def descargar_excel(file_id):
    # Intenta descargar como archivo binario (.xlsx); si fue convertido a Google Sheet, lo exporta como .xlsx
    meta = drive_service.files().get(fileId=file_id, fields="mimeType").execute()
    mime = meta.get("mimeType", "")
    if mime == "application/vnd.google-apps.spreadsheet":
        req = drive_service.files().export_media(
            fileId=file_id,
            mimeType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )
    else:
        req = drive_service.files().get_media(fileId=file_id)
    fh = io.BytesIO()
    downloader = MediaIoBaseDownload(fh, req)
    done = False
    while not done:
        _, done = downloader.next_chunk()
    fh.seek(0)
    return fh

# --- SINCRONIZACIÓN DE LAS 3 ÁREAS ---
def sincronizar_call_center():
    pestanas = obtener_nombres_pestanas(ID_CALLCENTER)
    print("Pestañas detectadas en Call Center:", pestanas)
    registros = []
    for p in pestanas:
        df = leer_pestana_sheet(ID_CALLCENTER, p)
        if df.empty or "RIF" not in df.columns:
            continue
        for _, r in df.iterrows():
            rif = limpiar_rif(r.get("RIF"))
            if not rif: continue
            registros.append({
                "rif_normalizado": rif,
                "razon_social": str(r.get("RAZON SOCIAL", "") or "").strip(),
                "afiliado": str(r.get("AFILIADO", "") or "").strip(),
                "telefono": str(r.get("TLF", "") or "").strip(),
                "origen": str(r.get("ORIGEN", "") or "").strip(),
                "motivo_contacto": str(r.get("MOTIVO DE CONTACTO", "") or "").strip(),
                "analista": str(r.get("ANLISTA", "") or r.get("ANALISTA", "") or "").strip(),
                "fecha_contacto": limpiar_fecha(r.get("FECHA DE CONTACTO") or r.get("FECHA")),
                "tipificacion": str(r.get("TIPIFICACION", "") or "").strip(),
                "observacion": str(r.get("OBSERVACION", "") or "").strip()
            })
    if registros:
        supabase.table("call_center").delete().neq("rif_normalizado", "").execute()
        insertar_en_lotes("call_center", registros)
    print(f"Call Center sincronizado: {len(registros)} registros.")

def sincronizar_ventas():
    pestanas = obtener_nombres_pestanas(ID_VENTAS)
    print("Pestañas detectadas en Ventas:", pestanas)
    registros = []
    vistos_serial = set()
    for p in pestanas:
        df = leer_pestana_sheet(ID_VENTAS, p)
        if df.empty or ("RIF DEL COMERCIO" not in df.columns and "SERIAL EQUIPO" not in df.columns):
            continue
        for _, r in df.iterrows():
            rif = limpiar_rif(r.get("RIF DEL COMERCIO"))
            serial = str(r.get("SERIAL EQUIPO", "") or "").strip()
            if not rif or not serial or serial in ["", "N/A", "NONE"] or serial in vistos_serial:
                continue
            vistos_serial.add(serial)
            registros.append({
                "mes": str(r.get("MESES", p) or p).strip(),
                "rif_normalizado": rif,
                "cliente": str(r.get("CLIENTES", "") or "").strip(),
                "banco": str(r.get("BANCO", "") or "").strip(),
                "serial_equipo": serial,
                "serial_simcard": str(r.get("SERIAL SIMCARD", "") or "").strip(),
                "modelo": str(r.get("MODELO", "") or "").strip(),
                "vendedor": str(r.get("VENDEDOR", "") or "").strip(),
                "costo_usd": limpiar_moneda(r.get("COSTO")),
                "pago_bs": limpiar_moneda(r.get("PAGO")),
                "tasa_dia": limpiar_moneda(r.get("TASA DEL DIA")),
                "comision_usd": limpiar_moneda(r.get("COMISIÒN") or r.get("COMISION") or r.get("COMISIÓN")),
                "estatus_comision": str(r.get("ESTATUS COMISION", "") or "").strip(),
                "status_venta": str(r.get("STATUS", "") or "").strip(),
                "fecha_parametros": limpiar_fecha(r.get("FECHA DE PARAMETROS")),
                "condicion_venta": str(r.get("CONDICION VENTA", "") or "").strip(),
                "analista_responsable": str(r.get("ANALISTA RESPONSABLE", "") or "").strip()
            })
    if registros:
        for i in range(0, len(registros), 500):
            supabase.table("ventas").upsert(registros[i:i+500], on_conflict="serial_equipo").execute()
    print(f"Ventas sincronizadas: {len(registros)} registros.")

def sincronizar_operaciones():
    excel_io = descargar_excel(ID_OPERACIONES_XLSX)
    xls = pd.ExcelFile(excel_io)
    print("Pestañas detectadas en Operaciones:", xls.sheet_names)
    registros = []

    for sname in xls.sheet_names:
        s_clean = sname.strip().upper()
        if s_clean == "HOJA3":
            df_h3 = pd.read_excel(xls, sheet_name=sname)
            df_h3.columns = [re.sub(r'\s+', ' ', str(c)).strip().upper() for c in df_h3.columns]
            for _, r in df_h3.iterrows():
                rif = limpiar_rif(r.get("CEDULA O RIF") or r.get("RIF"))
                comercio = str(r.get("NOMBRE DEL COMERCIO", "") or "").strip()
                if not rif or comercio in ["", "-", "nan", "None"]: continue
                registros.append({
                    "origen_pestana": "Hoja3",
                    "estatus_recepcion": str(r.get("ESTATUS", "") or "").strip(),
                    "fecha_enviado": limpiar_fecha(r.get("FECHA ENVIADO")),
                    "fecha_recibido": limpiar_fecha(r.get("FECHA RECIBIDO")),
                    "fecha_limite_sla": limpiar_fecha(r.get("AVANZAR")),
                    "estatus_activacion": str(r.get("ACTIVACION", "") or "").strip(),
                    "fecha_activacion_pos": limpiar_fecha(r.get("FECHA DE ACTIVACIÓN POS") or r.get("FECHA DE ACTIVACION POS")),
                    "banco": str(r.get("BANCO", "") or "").strip(),
                    "modelo_pos": str(r.get("MODELO POS", "") or "").strip(),
                    "operadora": str(r.get("OPERADORA", "") or "").strip(),
                    "serial_saliente": str(r.get("SERIAL SALIENTE", "") or "").strip(),
                    "serial_entrante": str(r.get("SERIAL ENTRANTE", "") or "").strip(),
                    "nombre_comercio": comercio,
                    "afiliado": str(r.get("AFILIADO", "") or "").strip(),
                    "rif_normalizado": rif,
                    "tipo_gestion": str(r.get("TIPO DE GESTIÓN") or r.get("TIPO DE GESTION", "") or "").strip(),
                    "observaciones": str(r.get("OBSERVACIONES1", "") or "").strip()
                })
        elif s_clean == "REGULAR":
            df_reg = pd.read_excel(xls, sheet_name=sname)
            df_reg.columns = [re.sub(r'\s+', ' ', str(c)).strip().upper() for c in df_reg.columns]
            for _, r in df_reg.iterrows():
                rif = limpiar_rif(r.get("RIF"))
                if not rif: continue
                registros.append({
                    "origen_pestana": "REGULAR",
                    "estatus_recepcion": "RECIBIDO",
                    "fecha_enviado": limpiar_fecha(r.get("FECHA")),
                    "fecha_recibido": limpiar_fecha(r.get("FECHA DE PARAMETROS")),
                    "estatus_activacion": str(r.get("OBSERVACIONES SOPORTE TECNICO", "") or "").strip(),
                    "fecha_activacion_pos": limpiar_fecha(r.get("FECHA DE ACTIVACION")),
                    "banco": str(r.get("BANCO", "") or "").strip(),
                    "modelo_pos": str(r.get("MODELOS POS", "") or "").strip(),
                    "operadora": str(r.get("OPERADORA", "") or "").strip(),
                    "serial_entrante": str(r.get("SERIAL ENTRANTE", "") or "").strip(),
                    "nombre_comercio": str(r.get("NOMBRE DEL COMERCIO", "") or "").strip(),
                    "afiliado": str(r.get("AFILIADO", "") or "").strip(),
                    "rif_normalizado": rif,
                    "tipo_gestion": str(r.get("TIPO DE GESTION", "") or "").strip(),
                    "observaciones": str(r.get("OBSERVACION", "") or "").strip()
                })

    if registros:
        supabase.table("operaciones").delete().neq("rif_normalizado", "").execute()
        insertar_en_lotes("operaciones", registros)
    print(f"Operaciones sincronizadas: {len(registros)} registros.")

if __name__ == "__main__":
    sincronizar_call_center()
    sincronizar_ventas()
    sincronizar_operaciones()
