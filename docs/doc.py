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

# Configuración de rutas (se han de usar rutas absolutas en la nube)
#/home/runner/proyecto
#__file__ es la ruta del archivo actual
# os.path.abspath convierte rutas relativas a absolutas y or.path.dirname obtiene el directorio que contiene el archivo
# De esta manera se asegura que las rutas funcinoen independiente de dónde se ejecute el programa.
BASE_DIR = os.path.dirname(os.path.abspath(__file__))

# Datos del remitente, donde las variables de entorno son seteadas por seguridad en github
# os.environ.get busca una variable de entorno, las credenciales se inyectan desde GitHub Sectrets
REMITENTE = os.environ.get("EMAIL_REMITENTE", "marcela.coluccio@municipalidadarica.cl")
PASSWORD = os.environ.get("EMAIL_PASSWORD", "")

# Validación donde si no hay contraseña el programa termina donde exit(1) indica error
if not PASSWORD:
    exit(1)

# Ubicacion del archivo para tener la ruta absoluta al archivo excel
# os.path.join concatena rutas de forma compatible con el sistema operativo
ARCHIVO_EXCEL = os.path.join(BASE_DIR, "excels", "socios.xlsx")

# Obtener fecha actual junto a sus parámetros 
hoy = datetime.now()
dia_actual = hoy.day
mes_actual = hoy.month
año_actual = hoy.year

def leer_excel(ruta_archivo):
    """Lee el archivo excel y retorna una lista de diccionarios.
    
    Cada diccionario representa una persona con sus datos, usando los encabezados
    de la primera fila del excel como claves del diccionario.
    
    Args:
        ruta_archivo (str): Ruta completa al archivo excel que contiene
        la información de las personas con columnas como Nombre, email, Fec.Nac.
    
    Returns:
        list[dict]: Lista de diccionarios donde cada diccionario contiene los datos
        de una persona. Retorna lista vacía si hay error, el archivo no existe o no se puede leer.
    """
    try:
        # Cargar el archivo Excel y el data_only=True lee valores y no fórmulas
        workbook = load_workbook(ruta_archivo, data_only=True)
        # .active obtiene la hoja activa, primera hoja por defecto
        sheet = workbook.active
        
        # Se obtiene la primera fila mediante sheet[1] que corresponde a los encabezados 
        encabezados = []
        for cell in sheet[1]:
            #cell.value extrae el contenido de cada celda y lo agregamos a la lista
            encabezados.append(cell.value)
        
        #Lista que almacenará todos los registros de personas
        personas = []

        #Itera sobre todas las filas excepto la primera porque corresponde al encabezado
        #Empieza desde la fila 2 con min__row = 2
        #Values _only=True devuelve solo valores, no se quiere elementos especiales de excel
        #row es una tupla con los valores de cada columna en esa fila
        for row in sheet.iter_rows(min_row=2, values_only=True):
            persona = {} # Diccionario para almacenar datos de la persona

            # enumerate(row) genera pares de indice de la columna y valor de la celda
            for i, valor in enumerate(row):

                #Verificamos que el índice no exceda los encabezados disponibles
                #y que el encabezado no sea None o vacío
                if i < len(encabezados) and encabezados[i]:
                    #Usar el nombre del encabezado como clave del diccionario ya que esto permite
                    #de un acceso descriptivo: persona['Nombre'] en vez de persona[0]
                    persona[encabezados[i]] = valor
            
            #Solo agrega si tiene nombre, el .get retorna None si la clave no existe, evitando KeyError
            if persona.get('Nombre'):
                personas.append(persona)
        
        return personas
        
    except FileNotFoundError:
        # El archivo no existe en la ruta especificada
        return []
    except Exception as e:
        #Cualquier otro error 
        return []

def validar_email(email):
    """Valida que un correo electrónico tenga formato válido usando expresiones regulares.
    
    Verifica la estructura sintáctica básica del email COMO usuario@dominio.extension.
    No verifica que el email exista realmente, solo que tenga formato correcto.
    
    Args:
        email (str, optional): Dirección de correo electrónico a validar.
        Puede ser None, vacío, o cualquier tipo que se convierta a string.
    
    Returns:
        bool: True si el email tiene formato válido según el patrón definido por las expresiones regulares,
        False si es inválido, None, vacío, o no cumple el patrón.
    """
    
    if not email:
        return False
    patron = r'^[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}$'

    #re.match verifica si el patrón coincide desde el inicio de la cadena
    #is Not None verifica que hubo coincidencia
    return re.match(patron, str(email)) is not None

def calcular_edad(fecha_nacimiento):
    """Calcula la edad en años restando el año de nacimiento del año actual.
    
    Args:
        fecha_nacimiento (datetime): Objeto datetime con la fecha de nacimiento completa.
    
    Returns:
        int: Edad aproximada en años completos.
    """
    return año_actual - fecha_nacimiento.year

def convertir_fecha(fecha_valor):
    """Convierte diferentes formatos de fecha a objeto datetime.
    
    Intenta convertir fechas que pueden venir en múltiples formatos:
    - Ya como objeto datetime realiza un bypass
    - String en formato DD/MM/YYYY
    - String en formato DD-MM-YYYY
    
    Args:
        fecha_valor (datetime or str or None): Valor de fecha a convertir.
        Puede ser objeto datetime, string con formato de fecha, o None.
    
    Returns:
        datetime or None: Objeto datetime si la conversión fue exitosa,
        None si no se pudo interpretar el formato o el valor es inválido.
    
    Example:
        >>> convertir_fecha(datetime(2000, 5, 15))
        datetime.datetime(2000, 5, 15, 0, 0)
        >>> convertir_fecha("15/05/2000")
        datetime.datetime(2000, 5, 15, 0, 0)
        >>> convertir_fecha("15-05-2000")
        datetime.datetime(2000, 5, 15, 0, 0)
        >>> convertir_fecha("fecha_invalida")
        None
    """

    #Si ya es datetima no necesita conversión, solo lo devuelve datetime(2003, 1, 5, 0, 0) e imprime 2003-01-05 00:00:00
    if isinstance(fecha_valor, datetime):
        return fecha_valor
    
    #Si es texto ses intentan varios formatos sde fecha comunes
    if isinstance(fecha_valor, str):
        try:
            ##Primer intento en formato DD/MM/YYYY
            #.strip() elimina espacios en blanco al inicio y final 
            # strptime convierte string a datetime según formato especificado
            return datetime.strptime(fecha_valor.strip(), "%d/%m/%Y")
        except:
            pass
        try:
            #Segundo intento en formato DD-MM-YYYY
            return datetime.strptime(fecha_valor.strip(), "%d-%m-%Y")
        except:
            #Si este también falla continua
            pass
    #Retorna None si ningún formato funcionó
    return None

def cargar_plantilla_html():
    """Carga el contenido completo del archivo HTML de plantilla para correos.
    
    Lee el archivo plantilla_correo.html que contiene el diseño del correo
    con marcadores {{variable}} para reemplazo dinámico.
    
    Returns:
        str or None: Contenido completo del archivo HTML como string,
            incluyendo CSS inline y estructura completa.
            Retorna None si el archivo no se encuentra.
    """
    #Abre el archivo, lo lee completo y lo devuelve como string, EL HTML ENTERO, CON CSS CON todo
    try:
        #Construye la ruta absoluta "/" al archivo de plantilla_correo 
        ruta_plantilla = os.path.join(BASE_DIR, "plantilla_correo.html")

        #Abrir archivo en modo lectura con codificación UTF-8 que asegura la lectura de caracteres especiales
        #with asegura que el archivo se cierra automaticamente y es el estandar para abrir archivos
        with open(ruta_plantilla, "r", encoding="utf-8") as archivo:
            # .read() lee todo el contenido del archivo como un string 
            return archivo.read()
    except FileNotFoundError:
        #No encontro el archivo
        return None

def procesar_plantilla(plantilla, nombre, edad):
    """Reemplaza variables dinámicas en la plantilla HTML con valores específicos.
    
    Busca marcadores de tipo {{variable}} en el HTML y los reemplaza con:
    - {{nombre}}: Nombre del destinatario
    - {{edad}}: Edad calculada
    - {{fecha_actual}}: Fecha formateada en español
    
    Args:
        plantilla (str): Contenido HTML con marcadores {{variable}} a reemplazar.
        nombre (str): Nombre completo del destinatario del correo.
        edad (int): Edad en años del destinatario.
    
    Returns:
        str: HTML procesado con todas las variables reemplazadas por valores reales,
        listo para ser enviado como cuerpo del correo.
    """

    # Diccionario que mapea números de mes a nombres
    meses_es = {
        1: "enero", 2: "febrero", 3: "marzo", 4: "abril",
        5: "mayo", 6: "junio", 7: "julio", 8: "agosto",
        9: "septiembre", 10: "octubre", 11: "noviembre", 12: "diciembre"
    }
    
    #Formatear fecha donde f-string permite la aparición de variables con {}
    fecha_formateada = f"{hoy.day} de {meses_es[hoy.month]} de {hoy.year}"
    
    #Encadenas múltiples .replace() para sustituir todas las variables
    #.replace busca la primera cadena y la reemplaza por la segunda y se utilizan
    #\ al final de línea para continuar en la siguiente 
    return plantilla.replace("{{nombre}}", nombre)\
                    .replace("{{edad}}", str(edad))\
                    .replace("{{fecha_actual}}", fecha_formateada)

def limpiar_ultimo_enviado(email, password, espera_segundos=5):
    """Mueve el último correo enviado a la papelerade Gmail mediate protocolo IMAP.
    Esta función es necesaria porque los correos de difusión masiva se acumulan en la 
    carpeta de *Enviados* y pueden opacar correspondencias importantes.
    
    Proceso:
    1. Espera a que gmail procese el envío
    2. Se conecta vía IMAP a gmail
    3. Encuentra la carpeta de envidos 
    4. Localiza el último mensaje enviado 
    5. Lo copia a la papelera
    6. Lo marca como eliminado

    Args:
        email (str): Correo del remitente
        password (str): Contraseña de aplicación de gmail
        espera_segundos (int): Tiemp de espera para que gmail procese, mínimo son 5 segundos
    Returns:
        bool: True si se limpió correctamente, False en caso contrario
    """

    try:
        # Esperar a que Gmail procese y guarde el correo enviado
        # gmail necesita unos segundos para sincronizar el mensaje
        print(f"Esperando {espera_segundos} segundos para que Gmail procese el envío...")
        time.sleep(espera_segundos)
        
        # Conectar al servidor IMAP de gmail con SSL para el cifrado
        # IMAP4_SSL crea la conexión segura en el puerto 993
        imap = imaplib.IMAP4_SSL("imap.gmail.com")
        # Autenticarse con credenciales
        imap.login(email, password)
        
        #Gmail puede tener nombres de carpeta en inglés o español y es relevante
        #intentar ambas variantes reducir la propabilidad de errores 
        carpetas_enviados = ['"[Gmail]/Sent Mail"', '"[Gmail]/Enviados"']
        carpeta_seleccionada = None
        
        # Probar ambas variantes para el nombre de la carpeta 
        for carpeta in carpetas_enviados:
            try:
                # .select intenta seleccionar la carpeta para operarla 
                resultado = imap.select(carpeta)
                #resultado[0] contiene 'OK' si tuvo éxito 
                if resultado[0] == 'OK':
                    carpeta_seleccionada = carpeta
                    print(f"Carpeta de enviados encontrada: {carpeta}")
                    break
            except:
                # Si falla continuar con el siguiente nombre
                continue
        
        #Validación en caso de que no encontrar la carpeta de "Enviados"
        if not carpeta_seleccionada:
            print("Error: No se pudo acceder a la carpeta de enviados")
            return False
        
        #Buscar TODOS los mensajes en la seccion de "Enviados"
        # None = sin criterios de búsqueda específicos
        # 'ALL' = buscar todos los mensajes 
        _, message_numbers = imap.search(None, 'ALL')
        
        #Verificar que hay al menos 
        if not message_numbers[0]:
            print("No hay mensajes en la carpeta de enviados")
            return False
        
        # message_numbers[0] son bytes con IDs seperados por espacios: b'1 2 3 4'
        # .split() los convierte en lista: [b'1', b'2', b'3', b'4']
        # Obtener el último número de mensaje
        message_ids = message_numbers[0].split()
        # [-1] obtiene el último elemento que viene siendo el mensaje más reciente
        last_message = message_ids[-1]
        
        print(f"Encontrado mensaje ID: {last_message.decode()}")
        
        # MÉTODO 1: Mover a Papelera usando COPY
        # Intentar mover a la papelera donde tambien se tiene en cuenta ambos tipos de nombres para la carpeta
        carpetas_papelera = ['"[Gmail]/Trash"', '"[Gmail]/Papelera"']
        carpeta_papelera = None
        
        for papelera in carpetas_papelera:
            try:
                # COPY crea una copia del mensjae en la carpeta destino 
                resultado = imap.copy(last_message, papelera)
                if resultado[0] == 'OK':
                    carpeta_papelera = papelera
                    print(f"Mensaje copiado a papelera: {papelera}")
                    break
            except Exception as e:
                print(f"Intento fallido con {papelera}: {e}")
                continue
        
        #Validar que se pudo copiar a la papelera
        if not carpeta_papelera:
            print("Error: No se pudo copiar a la papelera")
            return False
        
        # MÉTODO 2: Marcar como eliminado y expurgar
        #Marca el mensaje como eliminado en la carpeta original 
        #'+FLAGS' = agregar flags y '\\Deleted' = flag estándar de IMAP para marcar como eliminado
        imap.store(last_message, '+FLAGS', '\\Deleted')
        print("Mensaje marcado como eliminado")
        
        #Expurgar consiste en eliminar permanentemente mensajes marcados como eliminados
        # Esto limpia físicamente el mensaje de la carpeta enviados
        imap.expunge()
        print("Expurgado completado")
        
        # Cerrar conexión
        imap.close()
        imap.logout()
        
        print("Correo movido a papelera exitosamente")
        return True
        

    except imaplib.IMAP4.error as e:
        #Errores específicos del protocolo IMA
        print(f"Error IMAP: {e}")
        return False
    except Exception as e:
        #Cualquier otro tipo de error
        print(f"Advertencia: No se pudo limpiar el último enviado: {e}")
        return False

def enviar_correo(nombre, destinatario, edad):
    """Construye y envía un correo de cumpleaños personalizado con HTML e imágenes.
    
    Proceso completo:
    1. Carga y procesa plantilla HTML con datos personalizados
    2. Crea mensaje MIME multipart con contenido HTML
    3. Adjunta imágenes embebidas (cumpleaños, globos, logo)
    4. Envía mediante SMTP con cifrado TLS
    5. Limpia la carpeta de enviados
    
    Args:
        nombre (str): Nombre completo del destinatario para personalización.
        destinatario (str): Dirección de correo electrónico del destinatario.
        edad (int): Edad del destinatario para incluir en el mensaje.
    
    Returns:
        bool: True si el correo se envió exitosamente,
            False si hubo error en cualquier etapa del proceso.
    
    Note:
        - Requiere imágenes en: imagenes/feliz_cumpleanos.png, globos.gif, logo_municipal.jpg
        - Usa Content-ID para embeber imágenes directamente en HTML
        - Las imágenes se muestran inline, no como adjuntos descargables
    
    Example:
        >>> enviar_correo("Alexis Sánchez", "alexis@example.com", 37)
        Correo enviado a Alexis Sánchez (alexis@example.com)
        True
    """

    # Cargar plantilla HTML base
    plantilla = cargar_plantilla_html()
    if not plantilla:
        return False
    
    # Personalizar plantilla con datos específicos de la persona
    cuerpo_html = procesar_plantilla(plantilla, nombre, edad)

    #Crear mensaje multipart "related"
    mensaje = MIMEMultipart("related")

    #Se establecen los encabezados del correo
    mensaje["From"] = REMITENTE
    mensaje["To"] = destinatario
    mensaje["Subject"] = f"🎂 Feliz Cumpleaños {nombre} 🎂"

    ##Adjuntar el cuerpo HTML al mensaje y se indica que es formato html y no texto plano
    mensaje.attach(MIMEText(cuerpo_html, "html"))

    # Lista de imágenes a insertar en el correo 
    # Cada tupla contiene la ruta, id, nombre y subtipo
    imagenes = [
        ("imagenes/feliz_cumpleanos.png", "imagen_cumple", "feliz_cumpleanos.png", "png"),
        ("imagenes/globos.gif", "globos_gif", "globos.gif", "gif"),
        ("imagenes/logo_municipal.jpg", "logo_municipalidad", "logo_municipal.jpg", "jpeg")
    ]
    
    # Procesar cada imagen
    for ruta_rel, content_id, filename, subtype in imagenes:
        try:
            #Abrir imagen en modo binario donde rb es read binary
            ruta_abs = os.path.join(BASE_DIR, ruta_rel)
            with open(ruta_abs, "rb") as img:
                #Leer contenido binario completo de la imagen
                #Los gifs requieren especificar el subtipo explicitamente
                if subtype == "gif":
                    imagen = MIMEImage(img.read(), _subtype="gif")
                else:
                    #PNG y JPEG se detectan automáticamente
                    imagen = MIMEImage(img.read())
                
                # Content-ID permite referenciar la imagen en HTML como src="cid:image_cumple"
                # Los <> son obligatorios en el formato
                imagen.add_header("Content-ID", f"<{content_id}>")
                imagen.add_header("Content-Disposition", "inline", filename=filename)

                # Agregar imagen al mensaje principal 
                mensaje.attach(imagen)
        except FileNotFoundError:
            # Si no encuentra una imagen, imprimir advertencia pero continuar 
            print(f"No se encontró: {ruta_rel}")

    # Enviar correo mediante SMTP
    try:

        # with asegura que la conexión se cierre automáticamente
        # smtp.gmail.com con 587 es el servidor SMTP de gmail con TLS
        with smtplib.SMTP("smtp.gmail.com", 587) as servidor:
            # STARTTLS actualiza conexión no cifrada a cifrada 
            servidor.starttls()
            # Autenticarse con credenciales 
            servidor.login(REMITENTE, PASSWORD)
            # Enviar mensaje construido 
            servidor.send_message(mensaje)
        
        print(f"  Correo enviado a {nombre} ({destinatario})")
        
        # Limpiar los mensajes enviados donde es el tiempo de espera son 7 segundos
        limpiar_ultimo_enviado(REMITENTE, PASSWORD, espera_segundos=7)
        
        return True
    except Exception as e:
        # Capturar cualquier error en el proceso de envío
        print(f"  Error al enviar: {e}")
        return False

#Programa principal
def main():    
    """Función principal que maneja el proceso completo de envío de cumpleaños.
    
    Flujo de ejecución:
    1. Lee datos de funcionarios mediante un archivo excel
    2. Identifica cumpleaños del día actual
    3. Valida correos electrónicos
    4. Envía felicitaciones personalizadas
    5. Registra errores y casos sin correo
    
    El proceso es completamente automatizado y diseñado para ejecución
    diaria mediante GitHub Actions sin necesidad intervención humana.
    
    Returns:
        None: No retorna valor. Los resultados se imprimen en consola
        y se registran en listas internas (sin_correo, errores_fecha).
    
    Note:
        - Se ejecuta diariamente a las 7:00 AM mediante cron schedule
        - Requiere variables de entorno: EMAIL_REMITENTE, EMAIL_PASSWORD
        - Continúa operando ante errores individuales
    """

    #Leer archivo excel con datos de funcinoarios donde personas es una lista de diccionarios
    personas = leer_excel(ARCHIVO_EXCEL)

    #Si no se pudo leer el archivo, se termina la ejecución
    if not personas:
        return
    
    # Si nose pudo leer el archivo, se termina la ejecución 
    sin_correo = [] # Personas sin correo válido
    errores_fecha = [] # Personas con fechas mal formateadas
    
    # Procesar cada persona del archivo excel
    for persona in personas:
        #Obtener nombre donde .get retorna " " si no existe la clave evitando un KeyError
        #.title hace el nombre lowercase con uppercase en la primera letra
        nombre = persona.get("Nombre", " ").title()
        
        try:
            #Obtener y convertir fecha de nacimiento
            #Si se sigue el formato, no es necesario convertir la fecha, de hecho, en primera instancia solo hara un bypass
            fecha_valor = persona.get("Fec.Nac.")
            fecha = convertir_fecha(fecha_valor)
            
            #Si no se pudo convertir la fecha y registrar la siguiente persona
            if not fecha:
                errores_fecha.append(nombre)
                continue
            
            #Verificar si la fecha de nacimiento coincide con el día actual

            if fecha.day == dia_actual and fecha.month == mes_actual:

                #Toma el correo y se asegura que sera str (string) y aplica el método strip() para limpiar los espacios en blanco al principio y final
                correo = str(persona.get("email", "")).strip()

                #Calcular edad actual
                edad = calcular_edad(fecha)
                
                #Verificar si falta correo o tiene valores que indican ausencia
                if not correo or correo.upper() in ["N/T", "N/A", "NO TIENE"]:
                    sin_correo.append(nombre)
                    continue # Saltar al siguiente registro
                
                # Validar formato del correo
                if not validar_email(correo):
                    sin_correo.append(nombre)
                    continue
                
                #Si pasó todas las validaciones, enviar correo de cumpleaños
                enviar_correo(nombre, correo, edad)
                
        except Exception as e:
            #Cualquier otro tipo de error, se registra y continua
            errores_fecha.append(nombre)
    
# es True solo cuando el archivo se ejecuta directamente y no se importa como módulo
if __name__ == "__main__":
    main()