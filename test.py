import smtplib
import re
from datetime import datetime
from email.mime.image import MIMEImage
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart
import openpyxl
from openpyxl import load_workbook
import sys
sys.stdout.reconfigure(encoding='utf-8')


# Datos del remitente
REMITENTE = "marcela.coluccio@municipalidadarica.cl"
PASSWORD = "irxpkloaunmrfaoa"

# Ubicacion del archivo
ARCHIVO_EXCEL = "excels/socios.xlsx"  

# Obtener fecha actual
hoy = datetime.now()
dia_actual = 27
mes_actual = 1
año_actual = 2026

def leer_excel(ruta_archivo):
    """Lee el archivo Excel y retorna una lista de diccionarios"""
    try:
        # Cargar el archivo Excel
        workbook = load_workbook(ruta_archivo, data_only=True)
        sheet = workbook.active
        

        # Obtener la primera fila mediante sheet[1] (los encabezados), son de tipo objecto
        encabezados = []
        for cell in sheet[1]:
            encabezados.append(cell.value)
        
        # Leer datos
        personas = []
        #Recorre el excel fila por fila (empezando desde la fila 2) y row es una tupla ("c1","c2","c3")
        #Luego recorre cada celda de esa fila, enumerate produce pares con la columna (i) y su valor (valor)
        #i < len para no salir de los encabezados y encabrados[i] para ver si existe
        #Asigna tantas columnas existan por fila (restringidas por el encabezado)
        for row in sheet.iter_rows(min_row=2, values_only=True):
            persona = {}
            for i, valor in enumerate(row):
                if i < len(encabezados) and encabezados[i]:
                    persona[encabezados[i]] = valor

            
            # Solo agregar si tiene al menos nombre
            if persona.get('Nombre'):
                personas.append(persona)
        
        print(f"Se cargaron {len(personas)} registros desde el Excel\n")
        return personas
        
    except FileNotFoundError:
        print(f"Error: No se encontró el archivo '{ruta_archivo}'")
        print(f"   Asegúrate de que el archivo esté en la misma carpeta que correo.py")
        return []
    except Exception as e:
        print(f"Error al leer el archivo Excel: {e}")
        return []

def validar_email(email):
    """Valida si un correo tiene formato válido"""
    if not email:
        return False
    patron = r'^[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}$'
    return re.match(patron, str(email)) is not None

def calcular_edad(fecha_nacimiento):
    """Calcula la edad que cumple hoy"""
    return año_actual - fecha_nacimiento.year

#Fecha de tipo AAAA-MM-DD HH:MM:SS para 07/01/2026
def convertir_fecha(fecha_valor):
    """Convierte diferentes formatos de fecha a datetime"""
    #Si ya es datetima entoces solo lo devuelve datetime(2003, 1, 5, 0, 0) e imprime 2003-01-05 00:00:00
    if isinstance(fecha_valor, datetime):
        return fecha_valor
    
    #Si la fecha como tipo texto
    if isinstance(fecha_valor, str):
        # Intentar formato DD/MM/AAAA
        try:
            return datetime.strptime(fecha_valor.strip(), "%d/%m/%Y")
        except:
            pass
        
        # Intentar formato DD-MM-AAAA
        try:
            return datetime.strptime(fecha_valor.strip(), "%d-%m-%Y")
        except:
            pass
    
    return None

def cargar_plantilla_html():
    """Carga la plantilla HTML desde archivo"""
    try:
        with open("plantilla_correo.html", "r", encoding="utf-8") as archivo:
            return archivo.read()
    except FileNotFoundError:
        print(f"Error: No se encontró el archivo 'plantilla_correo.html'")
        return None

def procesar_plantilla(plantilla, nombre, edad):
    """Reemplaza las variables en la plantilla HTML"""
    meses_es = {
        1: "enero", 2: "febrero", 3: "marzo", 4: "abril",
        5: "mayo", 6: "junio", 7: "julio", 8: "agosto",
        9: "septiembre", 10: "octubre", 11: "noviembre", 12: "diciembre"
    }
    
    fecha_formateada = f"{hoy.day} de {meses_es[hoy.month]} de {hoy.year}"
    
    return plantilla.replace("{{nombre}}", nombre)\
                    .replace("{{edad}}", str(edad))\
                    .replace("{{fecha_actual}}", fecha_formateada)

def enviar_correo(nombre, destinatario, edad):
    # Cargar plantilla
    plantilla = cargar_plantilla_html()
    if not plantilla:
        return False
    
    # Procesar plantilla con los datos
    cuerpo_html = procesar_plantilla(plantilla, nombre, edad)
    
    mensaje = MIMEMultipart("related")
    mensaje["From"] = REMITENTE
    mensaje["To"] = destinatario
    mensaje["Subject"] = f"Feliz Cumpleaños {nombre}"
    
    mensaje.attach(MIMEText(cuerpo_html, "html"))

    # Adjuntar imagen con Content-ID
    ruta_imagen = "imagenes/feliz_cumpleanos.png"
    try:
        with open(ruta_imagen, "rb") as img:
            imagen = MIMEImage(img.read())
            imagen.add_header("Content-ID", "<imagen_cumple>")
            imagen.add_header("Content-Disposition", "inline", filename="feliz_cumpleanos.png")
            mensaje.attach(imagen)
    except FileNotFoundError:
        print(f"No se encontró la imagen en {ruta_imagen}")
        return False

    # Adjuntar GIF de globos
    ruta_globos = "imagenes/globos.gif"
    try:
        with open(ruta_globos, "rb") as globos:
            imagen_globos = MIMEImage(globos.read(), _subtype="gif")
            imagen_globos.add_header("Content-ID", "<globos_gif>")
            imagen_globos.add_header("Content-Disposition", "inline", filename="globos.gif")
            mensaje.attach(imagen_globos)
    except FileNotFoundError:
        print(f"No se encontró el GIF de globos en {ruta_globos}")

    #Adjuntar logo de la municipalidad
    ruta_logo = "imagenes/firma_email.png"
    try:
        with open(ruta_logo, "rb") as logo:
            imagen_logo = MIMEImage(logo.read())
            imagen_logo.add_header("Content-ID", "<logo_municipalidad>")
            imagen_logo.add_header("Content-Disposition", "inline", filename="firma_email.png")
            mensaje.attach(imagen_logo)
    except FileNotFoundError:
        print(f"No se encontró el logo en {ruta_logo}")

    # Enviar correo
    try:
        with smtplib.SMTP("smtp.gmail.com", 587) as servidor:
            servidor.starttls()
            servidor.login(REMITENTE, PASSWORD)
            servidor.send_message(mensaje)
        print(f"Correo enviado a {nombre} ({destinatario})")
        return True
    except Exception as e:
        print(f"Error al enviar correo a {nombre}: {e}")
        return False
    
# ========== PROGRAMA PRINCIPAL ==========

print("="*60)
print("SISTEMA DE ENVÍO DE FELICITACIONES DE CUMPLEAÑOS")
print("="*60)
print(f"Fecha actual: {hoy.strftime('%d/%m/%Y')}\n")

# Leer archivo Excel
personas = leer_excel(ARCHIVO_EXCEL)
if not personas:
    print("No se pudieron cargar los datos. Verifica el archivo Excel.")
    exit()

# Revisar cumpleaños
cumpleañeros_hoy = []
sin_correo = []
errores_fecha = []

print("Buscando cumpleaños del día...\n")

for persona in personas:
    nombre = persona.get("Nombre", "Desconocido").title()
    
    try:
        fecha_valor = persona.get("Fec.Nac.")
        fecha = convertir_fecha(fecha_valor)
        
        if not fecha:
            errores_fecha.append(nombre)
            print(f"  {nombre} - Formato de fecha inválido: {fecha_valor}")
            continue

        if fecha.day == dia_actual and fecha.month == mes_actual:
            correo = str(persona.get("email", "")).strip()
            edad = calcular_edad(fecha)
            
            # Validar si tiene correo valido
            if not correo or correo.upper() in ["N/T", "N/A", "NO TIENE", "NONE"]:
                sin_correo.append(nombre)
                print(f"  {nombre} - No tiene correo registrado")
                continue
            
            if not validar_email(correo):
                sin_correo.append(nombre)
                print(f"  {nombre} - Correo inválido: {correo}")
                continue
            
            # Si llegó aquí, el correo es valido
            print(nombre,correo,edad)
            #if enviar_correo(nombre, correo, edad):
                #cumpleañeros_hoy.append(nombre)
            
            
    except Exception as e:
        errores_fecha.append(nombre)
        print(f"  Error al procesar {nombre}: {e}")
        continue

# Resumen final
"""
print("\n" + "="*60)
print(" RESUMEN DE ENVÍOS")
print("="*60)
"""

if cumpleañeros_hoy:
    print(f"\n Correos enviados exitosamente ({len(cumpleañeros_hoy)}):")
    for i, nombre in enumerate(cumpleañeros_hoy, 1):
        print(f"   {i}. {nombre}")
#else:
    print("\n No hay cumpleaños hoy con correos válidos.")

if sin_correo:
    print(f"\n Personas sin correo válido ({len(sin_correo)}):")
    for i, nombre in enumerate(sin_correo, 1):
        print(f"   {i}. {nombre}")

if errores_fecha:
    print(f"\n Errores en fechas ({len(errores_fecha)}):")
    for i, nombre in enumerate(errores_fecha, 1):
        print(f"   {i}. {nombre}")

print("="*60)