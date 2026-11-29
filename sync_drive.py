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

# --- FUNCIONES BLINDADAS DE LIMPIEZA ---
def val_celda(val):
    """Si hay columnas duplicadas y llega una Serie, toma el primer valor no vacío."""
    if isinstance(val, pd.Series):
        for item in val:
            if pd.notna(item) and str(item).strip() != "":
                return item
        return None
    return val

def deduplicar_columnas(cols):
    """Renombra columnas repetidas (ej. ESTATUS, ESTATUS_2) manteniendo la primera intacta."""
    vistas = {}
    nuevas = []
    for c in cols:
        base = re.sub(r'\s+', ' ', str(c)).strip().upper()
        if not base:
            base = "COL_VACIA"
        if base in vistas:
            vistas[base] += 1
            nuevas.append(f"{base}_{vistas[base]}")
        else:
            vistas[base] = 1
            nuevas.append(base)
    return nuevas

def limpiar_rif(val):
    val = val_celda(val)
    if val is None or pd.isna(val): return ""
    return re.sub(r'[^A-Z0-9]', '', str(val).upper())

def limpiar_texto(val):
    val = val_celda(val)
    if val is None or pd.isna(val): return ""
    txt = str(val).strip()
    return "" if txt.lower() in ["nan", "none"] else txt

def limpiar_moneda(val):
    val = val_celda(val)
    if val is None or pd.isna(val) or str(val).strip() == "": return 0.0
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
    val = val_celda(val)
    if val is None or pd.isna(val): return None
    txt = str(val).strip()
    if txt in ["", "-", "N/A", "SS", "PROCESADO", "PENDIENTE", "nan", "None"]:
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
    if nombre_pestana.strip() in ["", ","]:
        return pd.DataFrame()
    nombre_escapado = nombre_pestana.replace("'", "''")
    rango = f"'{nombre_escapado}'!{columnas}"
    try:
        res = sheets_service.spreadsheets().values().get(spreadsheetId=spreadsheet_id, range=rango).execute()
    except Exception as e:
        print(f"Saltando pestaña '{nombre_pestana}': {e}")
        return pd.DataFrame()

    filas = res.get('values', [])
    if len(filas) < 2: return pd.DataFrame()

    idx_header = 0
    for idx, fila in enumerate(filas[:5]):
        texto_fila = " ".join([str(c).upper() for c in fila])
        if "RIF" in texto_fila or "CLIENTES" in texto_fila or "RAZON SOCIAL" in texto_fila:
            idx_header = idx
            break

    headers = deduplicar_columnas(filas[idx_header])
    data = [f + [None]*(len(headers)-len(f)) if len(f) < len(headers) else f[:len(headers)] for f in filas[idx_header+1:]]
    return pd.DataFrame(data, columns=headers)

def descargar_excel(file_id):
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
            if not rif or rif == "RIF": continue
            registros.append({
                "rif_normalizado": rif,
                "razon_social": limpiar_texto(r.get("RAZON SOCIAL") or r.get("COMERCIO") or r.get("CLIENTE")),
                "afiliado": limpiar_texto(r.get("AFILIADO")),
                "telefono": limpiar_texto(r.get("TLF") or r.get("TELEFONO")),
                "origen": limpiar_texto(r.get("ORIGEN")) or p.strip(),
                "motivo_contacto": limpiar_texto(r.get("MOTIVO DE CONTACTO")) or p.strip(),
                "analista": limpiar_texto(r.get("ANLISTA") or r.get("ANALISTA")),
                "fecha_contacto": limpiar_fecha(r.get("FECHA DE CONTACTO") or r.get("FECHA")),
                "tipificacion": limpiar_texto(r.get("TIPIFICACION") or r.get("ESTATUS")),
                "observacion": limpiar_texto(r.get("OBSERVACION") or r.get("OBSERVACIONES"))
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
            rif = limpiar_rif(r.get("RIF DEL COMERCIO") or r.get("RIF"))
            serial = limpiar_texto(r.get("SERIAL EQUIPO"))
            if not rif or not serial or serial.upper() in ["", "N/A", "NONE", "SERIAL EQUIPO"] or serial in vistos_serial:
                continue
            vistos_serial.add(serial)
            registros.append({
                "mes": limpiar_texto(r.get("MESES")) or p.strip(),
                "rif_normalizado": rif,
                "cliente": limpiar_texto(r.get("CLIENTES") or r.get("CLIENTE")),
                "banco": limpiar_texto(r.get("BANCO")),
                "serial_equipo": serial,
                "serial_simcard": limpiar_texto(r.get("SERIAL SIMCARD")),
                "modelo": limpiar_texto(r.get("MODELO")),
                "vendedor": limpiar_texto(r.get("VENDEDOR")),
                "costo_usd": limpiar_moneda(r.get("COSTO")),
                "pago_bs": limpiar_moneda(r.get("PAGO")),
                "tasa_dia": limpiar_moneda(r.get("TASA DEL DIA")),
                "comision_usd": limpiar_moneda(r.get("COMISIÒN") or r.get("COMISION") or r.get("COMISIÓN")),
                "estatus_comision": limpiar_texto(r.get("ESTATUS COMISION")),
                "status_venta": limpiar_texto(r.get("STATUS")),
                "fecha_parametros": limpiar_fecha(r.get("FECHA DE PARAMETROS")),
                "condicion_venta": limpiar_texto(r.get("CONDICION VENTA")),
                "analista_responsable": limpiar_texto(r.get("ANALISTA RESPONSABLE"))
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
            df_h3.columns = deduplicar_columnas(df_h3.columns)
            for _, r in df_h3.iterrows():
                rif = limpiar_rif(r.get("CEDULA O RIF") or r.get("RIF"))
                comercio = limpiar_texto(r.get("NOMBRE DEL COMERCIO"))
                # En Hoja3 la columna A es "Estatus" (vacía) y la B es "ESTATUS" (que queda como ESTATUS_2)
                est_rec = limpiar_texto(r.get("ESTATUS_2")) or limpiar_texto(r.get("ESTATUS"))
                if not rif or comercio in ["", "-"]: continue
                registros.append({
                    "origen_pestana": "Hoja3",
                    "estatus_recepcion": est_rec,
                    "fecha_enviado": limpiar_fecha(r.get("FECHA ENVIADO")),
                    "fecha_recibido": limpiar_fecha(r.get("FECHA RECIBIDO")),
                    "fecha_limite_sla": limpiar_fecha(r.get("AVANZAR")),
                    "estatus_activacion": limpiar_texto(r.get("ACTIVACION")),
                    "fecha_activacion_pos": limpiar_fecha(r.get("FECHA DE ACTIVACIÓN POS") or r.get("FECHA DE ACTIVACION POS")),
                    "banco": limpiar_texto(r.get("BANCO")),
                    "modelo_pos": limpiar_texto(r.get("MODELO POS")),
                    "operadora": limpiar_texto(r.get("OPERADORA")),
                    "serial_saliente": limpiar_texto(r.get("SERIAL SALIENTE")),
                    "serial_entrante": limpiar_texto(r.get("SERIAL ENTRANTE")),
                    "nombre_comercio": comercio,
                    "afiliado": limpiar_texto(r.get("AFILIADO")),
                    "rif_normalizado": rif,
                    "tipo_gestion": limpiar_texto(r.get("TIPO DE GESTIÓN") or r.get("TIPO DE GESTION")),
                    "observaciones": limpiar_texto(r.get("OBSERVACIONES1"))
                })
        elif s_clean == "REGULAR":
            df_reg = pd.read_excel(xls, sheet_name=sname)
            df_reg.columns = deduplicar_columnas(df_reg.columns)
            for _, r in df_reg.iterrows():
                rif = limpiar_rif(r.get("RIF"))
                if not rif: continue
                registros.append({
                    "origen_pestana": "REGULAR",
                    "estatus_recepcion": "RECIBIDO",
                    "fecha_enviado": limpiar_fecha(r.get("FECHA")),
                    "fecha_recibido": limpiar_fecha(r.get("FECHA DE PARAMETROS")),
                    "estatus_activacion": limpiar_texto(r.get("OBSERVACIONES SOPORTE TECNICO")),
                    "fecha_activacion_pos": limpiar_fecha(r.get("FECHA DE ACTIVACION")),
                    "banco": limpiar_texto(r.get("BANCO")),
                    "modelo_pos": limpiar_texto(r.get("MODELOS POS")),
                    "operadora": limpiar_texto(r.get("OPERADORA")),
                    "serial_entrante": limpiar_texto(r.get("SERIAL ENTRANTE")),
                    "nombre_comercio": limpiar_texto(r.get("NOMBRE DEL COMERCIO")),
                    "afiliado": limpiar_texto(r.get("AFILIADO")),
                    "rif_normalizado": rif,
                    "tipo_gestion": limpiar_texto(r.get("TIPO DE GESTION")),
                    "observaciones": limpiar_texto(r.get("OBSERVACION"))
                })

    if registros:
        supabase.table("operaciones").delete().neq("rif_normalizado", "").execute()
        insertar_en_lotes("operaciones", registros)
    print(f"Operaciones sincronizadas: {len(registros)} registros.")

if __name__ == "__main__":
    sincronizar_call_center()
    sincronizar_ventas()
    sincronizar_operaciones()
