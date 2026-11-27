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

# --- FUNCIONES DE LIMPIEZA Y LOTES ---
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

def leer_google_sheet(spreadsheet_id, rango):
    res = sheets_service.spreadsheets().values().get(spreadsheetId=spreadsheet_id, range=rango).execute()
    filas = res.get('values', [])
    if len(filas) < 2: return pd.DataFrame()
    headers = filas[0]
    data = [f + [None]*(len(headers)-len(f)) for f in filas[1:]]
    return pd.DataFrame(data, columns=headers)

def descargar_excel(file_id):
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
    df = leer_google_sheet(ID_CALLCENTER, "CONTACTAR!A1:P")
    registros = []
    for _, r in df.iterrows():
        rif = limpiar_rif(r.get("RIF"))
        if not rif: continue
        registros.append({
            "rif_normalizado": rif,
            "razon_social": str(r.get("RAZON SOCIAL", "")).strip(),
            "afiliado": str(r.get("AFILIADO", "")).strip(),
            "telefono": str(r.get("TLF", "")).strip(),
            "origen": str(r.get("ORIGEN ", "")).strip(),
            "motivo_contacto": str(r.get("MOTIVO DE CONTACTO", "")).strip(),
            "analista": str(r.get("ANLISTA ", "")).strip(),
            "fecha_contacto": limpiar_fecha(r.get("FECHA DE CONTACTO")),
            "tipificacion": str(r.get("TIPIFICACION ", "")).strip(),
            "observacion": str(r.get("OBSERVACION ", "")).strip()
        })
    if registros:
        supabase.table("call_center").delete().neq("rif_normalizado", "").execute()
        insertar_en_lotes("call_center", registros)
    print(f"Call Center sincronizado: {len(registros)} registros.")

def sincronizar_ventas():
    df = leer_google_sheet(ID_VENTAS, "ENERO 2026!A1:T")
    registros = []
    vistos_serial = set()
    for _, r in df.iterrows():
        rif = limpiar_rif(r.get("RIF del Comercio"))
        serial = str(r.get("SERIAL EQUIPO", "")).strip()
        if not rif or not serial or serial in vistos_serial: continue
        vistos_serial.add(serial)
        registros.append({
            "mes": str(r.get("MESES", "")).strip(),
            "rif_normalizado": rif,
            "cliente": str(r.get("CLIENTES", "")).strip(),
            "banco": str(r.get("BANCO ", "")).strip(),
            "serial_equipo": serial,
            "serial_simcard": str(r.get("SERIAL SIMCARD ", "")).strip(),
            "modelo": str(r.get("Modelo ", "")).strip(),
            "vendedor": str(r.get("Vendedor ", "")).strip(),
            "costo_usd": limpiar_moneda(r.get("Costo ")),
            "pago_bs": limpiar_moneda(r.get("PAGO ")),
            "tasa_dia": limpiar_moneda(r.get("Tasa del dia ")),
            "comision_usd": limpiar_moneda(r.get("Comisiòn ")),
            "estatus_comision": str(r.get("Estatus Comision ", "")).strip(),
            "status_venta": str(r.get("STATUS ", "")).strip(),
            "fecha_parametros": limpiar_fecha(r.get("fecha de parametros ")),
            "condicion_venta": str(r.get("Condicion Venta ", "")).strip(),
            "analista_responsable": str(r.get("ANALISTA RESPONSABLE", "")).strip()
        })
    if registros:
        for i in range(0, len(registros), 500):
            supabase.table("ventas").upsert(registros[i:i+500], on_conflict="serial_equipo").execute()
    print(f"Ventas sincronizadas: {len(registros)} registros.")

def sincronizar_operaciones():
    excel_io = descargar_excel(ID_OPERACIONES_XLSX)
    registros = []

    df_h3 = pd.read_excel(excel_io, sheet_name="Hoja3")
    for _, r in df_h3.iterrows():
        rif = limpiar_rif(r.get("Cedula o RIF"))
        comercio = str(r.get("Nombre del Comercio", "")).strip()
        if not rif or comercio in ["", "-", "nan"]: continue
        registros.append({
            "origen_pestana": "Hoja3",
            "estatus_recepcion": str(r.get("ESTATUS", "")).strip(),
            "fecha_enviado": limpiar_fecha(r.get("Fecha \nEnviado") or r.get("Fecha Enviado")),
            "fecha_recibido": limpiar_fecha(r.get("Fecha \nRecibido") or r.get("Fecha Recibido")),
            "fecha_limite_sla": limpiar_fecha(r.get("AVANZAR")),
            "estatus_activacion": str(r.get("ACTIVACION", "")).strip(),
            "fecha_activacion_pos": limpiar_fecha(r.get("FECHA DE\nACTIVACIÓN POS") or r.get("FECHA DE ACTIVACIÓN POS")),
            "banco": str(r.get("Banco", "")).strip(),
            "modelo_pos": str(r.get("Modelo \nPOS") or r.get("Modelo POS", "")).strip(),
            "operadora": str(r.get("Operadora", "")).strip(),
            "serial_saliente": str(r.get("Serial saliente", "")).strip(),
            "serial_entrante": str(r.get("Serial entrante", "")).strip(),
            "nombre_comercio": comercio,
            "afiliado": str(r.get("Afiliado", "")).strip(),
            "rif_normalizado": rif,
            "tipo_gestion": str(r.get("Tipo de Gestión", "")).strip(),
            "observaciones": str(r.get("Observaciones1", "")).strip()
        })

    excel_io.seek(0)
    df_reg = pd.read_excel(excel_io, sheet_name="REGULAR ")
    for _, r in df_reg.iterrows():
        rif = limpiar_rif(r.get("RIF"))
        if not rif: continue
        registros.append({
            "origen_pestana": "REGULAR",
            "estatus_recepcion": "RECIBIDO",
            "fecha_enviado": limpiar_fecha(r.get("FECHA")),
            "fecha_recibido": limpiar_fecha(r.get("FECHA DE PARAMETROS")),
            "estatus_activacion": str(r.get("OBSERVACIONES  SOPORTE TECNICO", "")).strip(),
            "fecha_activacion_pos": limpiar_fecha(r.get("FECHA DE ACTIVACION")),
            "banco": str(r.get("BANCO", "")).strip(),
            "modelo_pos": str(r.get("MODELOS POS", "")).strip(),
            "operadora": str(r.get("OPERADORA", "")).strip(),
            "serial_entrante": str(r.get("SERIAL ENTRANTE", "")).strip(),
            "nombre_comercio": str(r.get("NOMBRE DEL COMERCIO", "")).strip(),
            "afiliado": str(r.get("AFILIADO", "")).strip(),
            "rif_normalizado": rif,
            "tipo_gestion": str(r.get("TIPO DE GESTION", "")).strip(),
            "observaciones": str(r.get("OBSERVACION", "")).strip()
        })

    if registros:
        supabase.table("operaciones").delete().neq("rif_normalizado", "").execute()
        insertar_en_lotes("operaciones", registros)
    print(f"Operaciones sincronizadas: {len(registros)} registros.")

if __name__ == "__main__":
    sincronizar_call_center()
    sincronizar_ventas()
    sincronizar_operaciones()
