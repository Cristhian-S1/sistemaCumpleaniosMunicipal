import imaplib #Librería para comunicación con servidores IMAP y gestión de correos
import time #Para pausas temporales en ejecución
import smtplib #Protocolo para envío de correos electrónicos
import re #Expresiones regulares para validación
import os #Interacción con el sistema operativas, usado en rutas y variables de entorno 
from datetime import datetime #Manejo de fechas y horas 
from email.mime.image import MIMEImage #Para adjuntar imágenes a correos
from email.mime.text import MIMEText #Para el contenido en texto en correos
from email.mime.multipart import MIMEMultipart # Para mensjaes con múltiples partes *Compone todo el mensaje*
import openpyxl #Librería para leer archivos excel
from openpyxl import load_workbook #Función específica para cargar libros de excel

BASE_DIR = os.path.dirname(os.path.abspath(__file__))

REMITENTE = os.environ.get("EMAIL_REMITENTE", "marcela.coluccio@municipalidadarica.cl")
PASSWORD = os.environ.get("EMAIL_PASSWORD", "")
if not PASSWORD:
    exit(1)

# Ubicacion del archivo para tener la ruta absoluta al archivo excel
ARCHIVO_EXCEL = os.path.join(BASE_DIR, "excels", "socios.xlsx")

hoy = datetime.now()
dia_actual = hoy.day
mes_actual = hoy.month
año_actual = hoy.year

def leer_excel(ruta_archivo):
    """Lee el archivo Excel y retorna una lista de diccionarios y
    cada diccionario representa una persona con sus datos"""
    try:
        workbook = load_workbook(ruta_archivo, data_only=True)
        sheet = workbook.active
 
        encabezados = []
        for cell in sheet[1]:
            encabezados.append(cell.value)
        
        personas = []
        for row in sheet.iter_rows(min_row=2, values_only=True): #Itera desde la fila 2 y row es una tupla con los valores de la fila 
            persona = {} # Diccionario para almacenar datos de la persona
            for i, valor in enumerate(row): #enumerate(row) genera pares de indice de la columna y valor de la celda
                if i < len(encabezados) and encabezados[i]:
                    persona[encabezados[i]] = valor
            if persona.get('Nombre'):
                personas.append(persona) #Nombre del encabezado como clave para persona["Nombre"] en vez de persona[0]

        return personas
    except FileNotFoundError:
        return [] # El archivo no existe en la ruta especificada
    except Exception as e:
        return [] #Cualquier otro error

def validar_email(email):
    """Valida que un correo electrónico tenga formato válido usando expresiones regulares """
    
    if not email:
        return False
    patron = r'^[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}$'
    return re.match(patron, str(email)) is not None  #re.match verifica si el patrón coincide desde el inicio de la cadena, is Not None verifica que hubo coincidencia

def calcular_edad(fecha_nacimiento):
    """calcula la edad restando el año de nacimineto con el año actual"""
    return año_actual - fecha_nacimiento.year

def convertir_fecha(fecha_valor):
    """Convierte diferentes formatos de fecha a objeto datetime donde se manejan fechas de tipo DD/MM/YYYY o DD-MM-YYYY"""

    if isinstance(fecha_valor, datetime): # #Si ya es datetima no necesita conversión
        return fecha_valor
    if isinstance(fecha_valor, str): ##Si es texto se intentan varios formatos de fecha comunes
        try:
            return datetime.strptime(fecha_valor.strip(), "%d/%m/%Y") #Primer intento en formato DD/MM/YYYY
        except:
            pass
        try:
            return datetime.strptime(fecha_valor.strip(), "%d-%m-%Y") #Segundo intento en formato DD-MM-YYYY
        except:
            pass #Si este también falla continua
    return None #Retorna None si ningún formato funcionó

def cargar_plantilla_html():
    """Carga el contenido completo del archivo HTML, lo lee el y lo devuelve como string"""
    try:
        ruta_plantilla = os.path.join(BASE_DIR, "plantilla_correo.html") #Construye la ruta absoluta "/" al archivo de plantilla_correo 
        #with asegura que el archivo se cierra automaticamente y es el estandar para abrir archivos
        with open(ruta_plantilla, "r", encoding="utf-8") as archivo:
            return archivo.read() # .read() lee todo el contenido del archivo como un string 
    except FileNotFoundError:
        return None #No encontro el archivo

def procesar_plantilla(plantilla, nombre, edad):
    """Reemplaza las variables dinámicas de tipo {{variable}} dentro del HTML con los valores específicos de cada persona"""

    meses_es = {  # Diccionario que mapea números de mes a nombres
        1: "enero", 2: "febrero", 3: "marzo", 4: "abril",
        5: "mayo", 6: "junio", 7: "julio", 8: "agosto",
        9: "septiembre", 10: "octubre", 11: "noviembre", 12: "diciembre"
    }
    #{meses_es[hoy.month]} convierte el mes númerico a un string mediante el diccionario
    fecha_formateada = f"{hoy.day} de {meses_es[hoy.month]} de {hoy.year}"
    
    #.replace busca la primera cadena y la reemplaza por la segunda y se utilizan
    return plantilla.replace("{{nombre}}", nombre)\
                    .replace("{{edad}}", str(edad))\
                    .replace("{{fecha_actual}}", fecha_formateada)

def limpiar_ultimo_enviado(email, password, espera_segundos=5):
    """Mueve el último correo enviado a la papelera de gmail mediante el protoloco IMAP
    para vitar acumulación en la seccion de la carpeta Enviados"""

    try:
        time.sleep(espera_segundos) # Gmail necesita unos segundos para sincronizar el mensaje
        
        # Conectar al servidor IMAP de gmail con SSL para el cifrado y IMAP4_SSL crea la conexión segura en el puerto 993
        imap = imaplib.IMAP4_SSL("imap.gmail.com")
        imap.login(email, password)
        
        carpetas_enviados = ['"[Gmail]/Sent Mail"', '"[Gmail]/Enviados"'] #Probar en ambos idiomas, depende del lenguaje de la cuenta
        carpeta_seleccionada = None
        for carpeta in carpetas_enviados: # Probar ambas variantes para el nombre de la carpeta 
            try:
                resultado = imap.select(carpeta) # .select intenta seleccionar la carpeta para operarla 
                if resultado[0] == 'OK':
                    carpeta_seleccionada = carpeta
                    break
            except:
                continue # Si falla continuar con el siguiente nombre
        
        if not carpeta_seleccionada: #Validación en caso de que no encontrar la carpeta de "Enviados"
            return False
        
        _, message_numbers = imap.search(None, 'ALL') ##Buscar TODOS los mensajes en la seccion de "Enviados"
        if not message_numbers[0]: #Verificar que hay al menos uno
            return False
        message_ids = message_numbers[0].split() 
        last_message = message_ids[-1] # Obtener el último número de mensaje que viene siendo el mensaje más reciente
        
        # Paso 1: Mover a papelera usando copy
        carpetas_papelera = ['"[Gmail]/Trash"', '"[Gmail]/Papelera"']
        carpeta_papelera = None
        for papelera in carpetas_papelera:
            try:
                resultado = imap.copy(last_message, papelera) # copy crea una copia del mensaje en la carpeta destino 
                if resultado[0] == 'OK':
                    carpeta_papelera = papelera
                    break
            except Exception as e:
                continue
        
        if not carpeta_papelera: #Validar que se pudo copiar a la papelera
            return False
        
        # Paso 2: Marcar mensaje como eliminado para eliminarlo
        imap.store(last_message, '+FLAGS', '\\Deleted')
        imap.expunge() # Esto limpia físicamente el mensaje de la carpeta enviados
        
        imap.close() # Cerrar conexión
        imap.logout()
        
        return True #Correo movido a papelera exitosamente
    except imaplib.IMAP4.error as e:
        return False #Errores específicos del protocolo IMAP
    except Exception as e:
        return False #Cualquier otro tipo de error

def enviar_correo(nombre, destinatario, edad):
    """Se construye y envía un correo de cumplaños personalizado
    con contenido HTTML e imágenes embebidas"""

    plantilla = cargar_plantilla_html() #Cargar plantilla HTML base
    if not plantilla:
        return False
    cuerpo_html = procesar_plantilla(plantilla, nombre, edad) # Personalizar plantilla con datos específicos de la persona
    mensaje = MIMEMultipart("related") #Crear mensaje multipart "related" o relacionado

    #Se establecen los encabezados del correo
    mensaje["From"] = REMITENTE
    mensaje["To"] = destinatario
    mensaje["Subject"] = f"🎂 Feliz Cumpleaños {nombre} 🎂"

    mensaje.attach(MIMEText(cuerpo_html, "html")) #Adjuntar el cuerpo HTML al mensaje, es HTML y texto no plano
    imagenes = [ # Cada tupla contiene la ruta del archivo, CID para HTML, nombre del archivo y subtipo MIME
        ("imagenes/feliz_cumpleanos.png", "imagen_cumple", "feliz_cumpleanos.png", "png"),
        ("imagenes/globos.gif", "globos_gif", "globos.gif", "gif"),
        ("imagenes/logo_municipal.jpg", "logo_municipalidad", "logo_municipal.jpg", "jpeg")
    ]
    for ruta_rel, content_id, filename, subtype in imagenes: # Procesar cada imagen
        try:
            ruta_abs = os.path.join(BASE_DIR, ruta_rel) 
            with open(ruta_abs, "rb") as img: #Abrir imagen en modo binario donde rb es read binary y lee el contenido entero
                if subtype == "gif":
                    imagen = MIMEImage(img.read(), _subtype="gif")
                else:
                    imagen = MIMEImage(img.read()) #PNG y JPEG se detectan automáticamente
                imagen.add_header("Content-ID", f"<{content_id}>") # Content-ID permite referenciar la imagen en HTML como src="cid:image_cumple"
                imagen.add_header("Content-Disposition", "inline", filename=filename)
                mensaje.attach(imagen) # Agregar imagen al mensaje principal 

        except FileNotFoundError:
            print(f"No se encontró: {ruta_rel}") # Si no encuentra una imagen, imprimir advertencia pero continuar 
    try: # Enviar correo mediante SMTP
        # smtp.gmail.com con 587 es el servidor SMTP de gmail con TLS
        with smtplib.SMTP("smtp.gmail.com", 587) as servidor: # with asegura que la conexión se cierre automáticamente
            servidor.starttls() # STARTTLS actualiza conexión no cifrada a cifrada 
            servidor.login(REMITENTE, PASSWORD) 
            servidor.send_message(mensaje) # Enviar mensaje construido
        
        print(f"Correo enviado a {nombre} ({destinatario})")
        limpiar_ultimo_enviado(REMITENTE, PASSWORD, espera_segundos=7)
        return True
    
    except Exception as e:
        print(f"Error al enviar: {e}") # Capturar cualquier error en el proceso de envío
        return False

#PROGRAMA PRINCIPAL
def main():    
    personas = leer_excel(ARCHIVO_EXCEL) #personas es una lista de diccionarios
    if not personas: #Si no se pudo leer el archivo, se termina la ejecución
        return
    
    sin_correo = [] # Personas sin correo válido
    errores_fecha = [] # Personas con fechas mal formateadas
    for persona in personas: # Procesar cada persona del archivo excel
        nombre = persona.get("Nombre", " ").title() #Primera letra en mayúscula
        try:
            fecha_valor = persona.get("Fec.Nac.")
            fecha = convertir_fecha(fecha_valor) #Bypass en caso de que ya venga formateada * Puede optimizarse *
            
            if not fecha: #Si no se pudo convertir la fecha
                errores_fecha.append(nombre)
                continue
            if fecha.day == dia_actual and fecha.month == mes_actual:
                correo = str(persona.get("email", "")).strip() #Convierte a String para strip() que limpia los espacios en blanco
                edad = calcular_edad(fecha)
                if not correo or correo.upper() in ["N/T", "N/A", "NO TIENE"]: #Si falta correo o tiene valores que indican ausencia
                    sin_correo.append(nombre)
                    continue # Saltar al siguiente registro en caso de
                if not validar_email(correo):
                    sin_correo.append(nombre)
                    continue
                enviar_correo(nombre, correo, edad) #Si pasó todas las validaciones, enviar correo de cumpleaños
        except Exception as e:
            errores_fecha.append(nombre) #Cualquier otro tipo de error, se registra y continua
    
# Es True solo cuando el archivo se ejecuta directamente y no se importa como módulo
if __name__ == "__main__":
    main()