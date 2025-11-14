import os
import shutil
import re
import glob
import win32com.client
import papermill as pm
import time
from datetime import datetime

# Configuración
CARPETA_DESTINO = r"C:\Users\ry35055\OneDrive - YPF\Procesamiento_Automatizado_Data_Sheet Parte BM"
CARPETA_PROCESADOS = os.path.join(CARPETA_DESTINO, "procesados")
CARPETA_LOGS = os.path.join(CARPETA_DESTINO, "logs")
NOTEBOOK_PATH = os.path.join(CARPETA_DESTINO, "PROGRAMAS BM_SIN WIDGETS_CON TIEMPOS_Automatizado.ipynb")

REMITENTES_PERMITIDOS = [
    "jorge.quintero@ypf.com",
    "leonardo.cermeno@ypf.com",
    "quintero"
]

os.makedirs(CARPETA_PROCESADOS, exist_ok=True)
os.makedirs(CARPETA_LOGS, exist_ok=True)

# Función para mover archivos con validación
def mover_archivo(origen, destino):
    if os.path.exists(origen):
        shutil.move(origen, destino)
        print(f"📦 Archivo movido a: {destino}")
    else:
        print(f"⚠️ Archivo no encontrado: {origen}")

# Función para registrar log
def registrar_log(nombre_pozo, remitente, asunto, estado):
    log_path = os.path.join(CARPETA_LOGS, f"log_{nombre_pozo}.txt")
    with open(log_path, "w", encoding="utf-8") as f:
        f.write(f"Fecha: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n")
        f.write(f"Remitente: {remitente}\n")
        f.write(f"Asunto: {asunto}\n")
        f.write(f"Estado: {estado}\n")

# Conexión a Outlook
print("📧 Conectando a Outlook...")
outlook = win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")
inbox = outlook.GetDefaultFolder(6)
items = inbox.Items
items.Sort("[ReceivedTime]", True)

MAX_CORREOS = 50
contador = 0
procesados = 0

for mail in items:
    contador += 1
    if contador > MAX_CORREOS:
        print("✅ Revisión limitada a los últimos 50 correos.")
        break

    if mail.Subject and mail.Subject.lower().startswith("hoja datos"):
        remitente_email = mail.SenderEmailAddress.lower() if mail.SenderEmailAddress else ""
        remitente_nombre = mail.SenderName.lower() if mail.SenderName else ""

        if any(r in remitente_email or r in remitente_nombre for r in REMITENTES_PERMITIDOS):
            print(f"📨 Procesando correo: {mail.Subject} de {mail.SenderName}")

            # Extraer nombre del pozo
            match = re.search(r"^\s*hoja\s*datos\s+(.+?)\s*$", mail.Subject, flags=re.IGNORECASE)
            if not match:
                print("⚠️ No se pudo extraer el nombre del pozo desde el asunto.")
                continue
            nombre_pozo = match.group(1).strip().replace(" ", "-")e

            nombre_pozo = match.group(1).strip().replace(" ", "-")
            estado_final = ""

            if mail.Attachments.Count > 0:
                for i in range(mail.Attachments.Count):
                    adjunto = mail.Attachments.Item(i + 1)
                    if adjunto.FileName.endswith(".xlsm"):
                        nombre_archivo = f"hoja_datos_{nombre_pozo}.xlsm"
                        ruta_archivo = os.path.join(CARPETA_DESTINO, nombre_archivo)
                        adjunto.SaveAsFile(ruta_archivo)
                        print(f"📎 Guardado adjunto como: {nombre_archivo}")

                        output_path = os.path.join(CARPETA_DESTINO, f"{nombre_pozo}_programa_con_tiempos.ipynb")

                        try:
                            print("📊 Ejecutando notebook...")
                            pm.execute_notebook(NOTEBOOK_PATH, output_path)  # Sin parámetros
                            print("✅ Notebook ejecutado correctamente.")
                        except Exception as e:
                            print(f"❌ Error al ejecutar notebook: {e}")
                            estado_final = f"Error notebook: {e}"
                            continue

                        # Buscar archivo generado dinámicamente
                        candidatos_tiempos = glob.glob(os.path.join(CARPETA_DESTINO, "*_con_tiempos.xlsx"))
                        resultado_excel = max(candidatos_tiempos, key=os.path.getmtime) if candidatos_tiempos else None

                        if resultado_excel:
                            respuesta = mail.Reply()
                            respuesta.Subject = f"Programa generado para {nombre_pozo}"
                            respuesta.Body = "Adjunto el programa generado con tiempos estimados."
                            respuesta.Attachments.Add(resultado_excel)
                            respuesta.Send()
                            print(f"📤 Resultado enviado: {os.path.basename(resultado_excel)}")
                            estado_final = "Enviado correctamente"
                        else:
                            print("⚠️ No se encontró el archivo de salida esperado.")
                            estado_final = "Archivo resultado no encontrado"

                        # Mover archivos a procesados
                        mover_archivo(ruta_archivo, os.path.join(CARPETA_PROCESADOS, nombre_archivo))
                        if resultado_excel:
                            mover_archivo(resultado_excel, os.path.join(CARPETA_PROCESADOS, os.path.basename(resultado_excel)))
                        mover_archivo(output_path, os.path.join(CARPETA_PROCESADOS, os.path.basename(output_path)))

                        # Mover archivo *_program.xlsx
                        candidatos_program = glob.glob(os.path.join(CARPETA_DESTINO, "*_program.xlsx"))
                        archivo_program = max(candidatos_program, key=os.path.getmtime) if candidatos_program else None
                        if archivo_program:
                            mover_archivo(archivo_program, os.path.join(CARPETA_PROCESADOS, os.path.basename(archivo_program)))

                        # Registrar log
                        registrar_log(nombre_pozo, mail.SenderName, mail.Subject, estado_final)
                        procesados += 1

                        print("⏳ Esperando antes de continuar...")
                        time.sleep(1)

print(f"✅ Correos procesados: {procesados}")