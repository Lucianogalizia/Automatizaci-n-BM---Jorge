import os
import shutil
import re
import glob
import win32com.client
import papermill as pm
import time
from datetime import datetime
from validator import validar_excel_contra_reglas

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

def mover_archivo(origen, destino):
    if os.path.exists(origen):
        shutil.move(origen, destino)
        print(f"📦 Archivo movido a: {destino}")
    else:
        print(f"⚠️ Archivo no encontrado: {origen}")

def registrar_log(nombre_pozo, remitente, asunto, estado):
    log_path = os.path.join(CARPETA_LOGS, f"log_{nombre_pozo}.txt")
    with open(log_path, "w", encoding="utf-8") as f:
        f.write(f"Fecha: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n")
        f.write(f"Remitente: {remitente}\n")
        f.write(f"Asunto: {asunto}\n")
        f.write(f"Estado: {estado}\n")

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
            match = re.search(r"^\s*hoja\s*datos\s+(.+?)\s*$", mail.Subject, flags=re.IGNORECASE)
            if not match:
                print("⚠️ No se pudo extraer el nombre del pozo desde el asunto.")
                continue
            nombre_pozo = match.group(1).strip().replace(" ", "-")

            # ... dentro del for mail in items: (ya con nombre_pozo calculado)
            estado_final = ""
            
            # 1) Si no hay adjuntos, responder y seguir con el próximo mail
            if mail.Attachments.Count == 0:
                respuesta = mail.Reply()
                respuesta.Subject = f"Falta adjunto para {nombre_pozo}"
                respuesta.Body = "No se adjuntó el archivo Excel necesario para generar el programa."
                respuesta.Send()
                print("⚠️ Correo enviado: falta adjunto.")
                estado_final = "Falta adjunto"
                registrar_log(nombre_pozo, mail.SenderName, mail.Subject, estado_final)
                continue
            
            # 2) Recorro adjuntos y valido el .xlsm
            ejecutar_notebook = False  # <-- DECLARAR LA BANDERA AQUÍ
            
            for i in range(mail.Attachments.Count):
                adjunto = mail.Attachments.Item(i + 1)
                if adjunto.FileName.endswith(".xlsm"):
                    nombre_archivo = f"hoja_datos_{nombre_pozo}.xlsm"
                    ruta_archivo = os.path.join(CARPETA_DESTINO, nombre_archivo)
                    adjunto.SaveAsFile(ruta_archivo)
                    print(f"📎 Guardado adjunto como: {nombre_archivo}")
            
                    # VALIDACIÓN
                    resultado_validacion = validar_excel_contra_reglas(
                        ruta_archivo, mail.SenderName, mail.Subject, nombre_archivo
                    )
            
                    if not resultado_validacion["valido"]:
                        errores = "\n".join(resultado_validacion["errores"])
                        respuesta = mail.Reply()
                        respuesta.Subject = f"Errores en hoja de datos para {nombre_pozo}"
                        respuesta.Body = f"Se encontraron errores en el archivo adjunto:\n\n{errores}"
                        respuesta.Send()
                        print("⚠️ Correo enviado: errores de validación.")
                        estado_final = "Errores de validación"
            
                        # Mover a procesados y registrar
                        mover_archivo(ruta_archivo, os.path.join(CARPETA_PROCESADOS, nombre_archivo))
                        registrar_log(nombre_pozo, mail.SenderName, mail.Subject, estado_final)
            
                        # NO ejecuto notebook para este mail
                        break  # salgo del loop de adjuntos
                    else:
                        # OK para ejecutar notebook con este adjunto
                        ejecutar_notebook = True
                        break  # ya tengo adjunto válido; salgo del loop
            
            # 3) Si no hay adjunto válido o la validación falló, continuar con el próximo mail
            if not ejecutar_notebook:
                continue
            
            # 4) Ejecutar notebook (fijando cwd para que encuentre los archivos)
            output_path = os.path.join(CARPETA_DESTINO, f"{nombre_pozo}_programa_con_tiempos.ipynb")
            try:
                print("📊 Ejecutando notebook...")
                pm.execute_notebook(NOTEBOOK_PATH, output_path, cwd=CARPETA_DESTINO)
                print("✅ Notebook ejecutado correctamente.")
            except Exception as e:
                print(f"❌ Error al ejecutar notebook: {e}")
                estado_final = f"Error notebook: {e}"
                continue
            
            # 5) Buscar archivo generado, enviar y mover a procesados (lo que ya tenés)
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
            
            # Mover archivos y log (como ya tenés)
            mover_archivo(ruta_archivo, os.path.join(CARPETA_PROCESADOS, nombre_archivo))
            if resultado_excel:
                mover_archivo(resultado_excel, os.path.join(CARPETA_PROCESADOS, os.path.basename(resultado_excel)))
            mover_archivo(output_path, os.path.join(CARPETA_PROCESADOS, os.path.basename(output_path)))
            candidatos_program = glob.glob(os.path.join(CARPETA_DESTINO, "*_program.xlsx"))
            archivo_program = max(candidatos_program, key=os.path.getmtime) if candidatos_program else None
            if archivo_program:
                mover_archivo(archivo_program, os.path.join(CARPETA_PROCESADOS, os.path.basename(archivo_program)))
            
            registrar_log(nombre_pozo, mail.SenderName, mail.Subject, estado_final)
            procesados += 1
            print("⏳ Esperando antes de continuar...")
            time.sleep(1)

print(f"✅ Correos procesados: {procesados}")