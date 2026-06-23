import gspread
from oauth2client.service_account import ServiceAccountCredentials

def leer_datos_completos():
    # Definimos el alcance para Google Drive y Sheets
    scope = ["https://spreadsheets.google.com/feeds", "https://www.googleapis.com/auth/drive"]
    
    try:
        # CORRECCIÓN CLAVE: Le decimos que el archivo está adentro de la carpeta 'auth'
        creds = ServiceAccountCredentials.from_json_keyfile_name("auth/credentials.json", scope)
        client = gspread.authorize(creds)
        
        # Abrimos el archivo COMPLETO usando su ID (a prueba de fallos)
        id_planilla = "1Wlwl-YBJ77VzjygBYENEL4KbVZrzQtlaPaPsUg_fDis"
        spreadsheet = client.open_by_key(id_planilla)
        
        # Seleccionamos la hoja exacta
        sheet = spreadsheet.worksheet("EGRESOS")
        
        # Traemos todos los datos crudos
        datos = sheet.get_all_records()
        
        return datos
        
    except Exception as e:
        # Si llega a fallar algo (ej. Google Drive se cae), imprime el error real en la consola negra
        print(f"\nError interno al conectar con Google Sheets: {e}")
        return []