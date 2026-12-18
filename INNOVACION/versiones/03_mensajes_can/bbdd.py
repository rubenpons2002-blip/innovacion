#CODIGO PARA LEER Y COPIAR EL EXCEL
from decimal import Decimal, InvalidOperation
from pathlib import Path  #Buscar archivos y trabajar con las rutas de las carpetas
from zipfile import ZipFile  # Abro el .xlsx porque por dentro contiene varios archivos.
from xml.etree import ElementTree as ET    #Sirve para leer los archivos XML que hay dentro del Excel.
import shutil #Sirve para copiar archivos, en nuestro caso crear un Excel igual al original.
import re #Sirve para comprobar que los textos tienen el formato correcto.
from tempfile import TemporaryDirectory

from estructuras import crear_mensaje, crear_senal


# Cojo la carpeta donde está este archivo, bbdd.py.
CARPETA = Path(__file__).resolve().parent
# Busco la entrada y guardo la salida en la subcarpeta excel de la v3.
ENTRADA = CARPETA / "excel" / "BBDD_entrada_ejemplo.xlsx"
SALIDA = CARPETA / "excel" / "BBDD_salida.xlsx"


# Estas son las columnas que debe tener nuestro Excel, en este orden.
COLUMNAS = ["Mensaje", "ID", "DLC", "Nº de señales"]
for i in range(1, 9):
    COLUMNAS += [f"Señal {i}", f"Bytes {i}", f"Type {i}",
                 f"Factor {i}", f"Endian {i}", f"Offset {i}",
                 f"Unidad {i}", f"Rango {i}"]
COLUMNAS += [f"B{i}" for i in range(8)]

NS = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"   # Esto me permite encontrar los datos dentro de los XML del Excel.

#Funcion para abrir el Excel y leer sus datos.
def leer_excel(ruta):
    # El .xlsx contiene archivos internos; leemos las celdas sin modificar el Excel.
    with ZipFile(ruta) as archivo:
        libro = ET.fromstring(archivo.read("xl/workbook.xml"))  
        hojas = libro.findall(f"{NS}sheets/{NS}sheet")
        if len(hojas) != 1:
            raise ValueError("El Excel debe tener exactamente UNA hoja")  # Con raise paro aquí y aviso de que hay un error.

        textos = []  # Leo los textos que hay guardados en el Excel.
        if "xl/sharedStrings.xml" in archivo.namelist():
            xml = ET.fromstring(archivo.read("xl/sharedStrings.xml"))
            for elemento in xml.findall(f"{NS}si"):
                textos.append("".join(t.text or "" for t in elemento.iter(f"{NS}t")))

        # Busco el archivo de la hoja donde estan las celdas.
        nombres_hojas = sorted(n for n in archivo.namelist()
                              if re.fullmatch(r"xl/worksheets/sheet\d+\.xml", n))
        if len(nombres_hojas) != 1:
            raise ValueError("No encuentro una única hoja de datos")
        hoja = ET.fromstring(archivo.read(nombres_hojas[0]))

        # Recorro las filas y las celdas para guardar su informacion.
        filas = {}
        for elemento_fila in hoja.findall(f"{NS}sheetData/{NS}row"):
            num_fila = int(elemento_fila.get("r"))
            celdas = {}
            for celda in elemento_fila.findall(f"{NS}c"):
                columna = re.match(r"[A-Z]+", celda.get("r")).group()
                indice = 0

                # Paso las letras de las columnas a numeros (A=0, B=1...).
                for letra in columna:
                    indice = indice * 26 + ord(letra) - ord("A") + 1
                indice -= 1  # A = 0, B = 1...
                # Leo el valor de la celda, tanto si es texto como numero.
                contenido = celda.find(f"{NS}v")
                valor = contenido.text if contenido is not None else ""
                if celda.get("t") == "s" and valor:
                    valor = textos[int(valor)]
                elif celda.get("t") == "inlineStr":
                    valor = "".join(t.text or "" for t in celda.iter(f"{NS}t"))
                celdas[indice] = valor or ""
            filas[num_fila] = celdas
        return filas


def numero_decimal(valor):
    # Leo el número tal como está escrito y acepto el punto y la coma decimal.
    try:
        numero = Decimal(str(valor).strip().replace(",", "."))
    except InvalidOperation as error:
        raise ValueError(f"«{valor}» no es un número") from error
    if not numero.is_finite():
        raise ValueError(f"«{valor}» debe ser un número finito")
    return numero


def entero(valor):  # Compruebo que el dato sea un numero entero y lo devuelvo.
    numero = numero_decimal(valor)
    if numero != numero.to_integral_value():
        raise ValueError(f"«{valor}» debe ser un número entero")
    return int(numero)


def leer_id(valor):
    # Acepto un ID hexadecimal con 0x o un entero decimal.
    if valor.lower().startswith("0x"):
        return int(valor, 16)
    return entero(valor)


def limites_rango(rango, nombre):
    # Leo el mínimo y el máximo del campo Rango del Excel.
    partes = rango.split()
    if len(partes) != 3 or partes[1].lower() != "a":
        raise ValueError(f"{nombre}: el rango debe estar escrito como «mínimo a máximo»")
    minimo, maximo = numero_decimal(partes[0]), numero_decimal(partes[2])
    if minimo > maximo:
        raise ValueError(f"{nombre}: el mínimo del rango es mayor que el máximo")
    return minimo, maximo


def leer_factor_offset(factor, offset, nombre):
    # Compruebo que ambos sean números y que el factor sirva para dividir.
    factor = numero_decimal(factor)
    if factor == 0:
        raise ValueError(f"{nombre}: el factor no puede ser cero")
    return factor, numero_decimal(offset)


def revisar(filas):
    # Compruebo primero que las 76 columnas tengan su nombre correcto.(Estructura exactamente igual al excel)
    cabecera = filas.get(1, {})
    for i, nombre in enumerate(COLUMNAS):
        if (cabecera.get(i) or "").strip() != nombre:
            raise ValueError(f"Columna {i+1} incorrecta: debe llamarse '{nombre}'")
    if any(v.strip() for i, v in cabecera.items() if i >= len(COLUMNAS)):
        raise ValueError("Hay columnas de más a la derecha de B7")

    mensajes = 0
    vacias = 0
    # Recorro las filas del Excel aunque encuentre alguna vacia.
    for numero in range(2, max(18, max(filas, default=1)) + 1):
        celdas = filas.get(numero, {})
        if not any(str(v).strip() for v in celdas.values()):
            vacias += 1
            continue
        # Cojo el dato de la columna que quiero revisar.
        def dato(i):
            return str(celdas.get(i, "")).strip()
        try:
            # Compruebo el nombre, ID, DLC y número de señales del mensaje.
            if not dato(0) or not dato(1):
                raise ValueError("faltan Mensaje o ID")
            identificador = leer_id(dato(1))
            if not 0 <= identificador <= 0x1FFFFFFF:
                raise ValueError("ID fuera del rango CAN")
            dlc = entero(dato(2))
            n = entero(dato(3))
            if not 0 <= dlc <= 8 or not 0 <= n <= 8:
                raise ValueError("DLC y Nº de señales deben estar entre 0 y 8")

            # Recorro las 8 señales y compruebo sus datos.
            for s in range(1, 9):
                i = 4 + 8 * (s - 1)
                bloque = [dato(i+j) for j in range(8)]
                # Compruebo que no haya señales de mas.
                if s > n:
                    if any(bloque):
                        raise ValueError(f"hay datos en Señal {s}, pero se declaran {n} señales")
                    continue
                nombre, bytes_, tipo, factor, endian, offset, unidad, rango = bloque
                
                # Compruebo que no falten campos y que sus valores sean correctos.
                if not nombre or not bytes_ or not tipo or not factor or not endian or not offset or not rango:
                    raise ValueError(f"faltan campos obligatorios en Señal {s}")
                if entero(bytes_) not in range(1, 9):
                    raise ValueError(f"Bytes {s} debe estar entre 1 y 8")
                if tipo not in ("signed", "unsigned"):
                    raise ValueError(f"Type {s} debe ser signed o unsigned")
                if endian not in ("Little", "Big"):
                    raise ValueError(f"Endian {s} debe ser Little o Big")
                leer_factor_offset(factor, offset, nombre)
                limites_rango(rango, nombre)
                # Unidad se puede dejar vacía si la señal no tiene unidad.

            # Recorro B0-B7 y compruebo que apunten a señales existentes.
            for b in range(8):
                referencia = dato(68+b)
                if referencia != "--" and not re.fullmatch(r"S[1-8]", referencia):
                    raise ValueError(f"B{b} debe contener S1...S8 o '--'")
                if b >= dlc and referencia != "--":
                    raise ValueError(f"B{b} está fuera del DLC={dlc}")
                if referencia != "--" and int(referencia[1:]) > n:
                    raise ValueError(f"B{b} apunta a una señal que no existe")
            #Compruebo que cada señal ocupe los bytes que dice el Excel y que esten seguidos.
            for s in range(1, n+1):
                posiciones = [b for b in range(8) if dato(68+b) == f"S{s}"]
                bytes_ = entero(dato(4+8*(s-1)+1))
                if len(posiciones) != bytes_:
                    raise ValueError(f"S{s} declara {bytes_} bytes, pero aparece en {len(posiciones)}")
                if posiciones != list(range(posiciones[0], posiciones[-1]+1)):
                    raise ValueError(f"S{s} debe ocupar bytes consecutivos")
        # Si encuentro un fallo, muestro en que fila esta y cual es.
        except (ValueError, IndexError, OverflowError) as error:
            raise ValueError(f"Error en la fila {numero}: {error}") from error
        mensajes += 1
    return mensajes, vacias


def guardar_mensajes(filas):
    # Creo una lista donde guardo todos los mensajes.
    mensajes = []

    # Recorro las filas en el mismo orden del Excel y salto la cabecera.
    for numero in sorted(filas):
        if numero == 1:
            continue

        celdas = filas[numero]
        if not any(str(valor).strip() for valor in celdas.values()):
            continue

        # Mantengo las posiciones de las celdas aunque alguna esté vacía.
        datos = [str(celdas.get(i, "")).strip() for i in range(len(COLUMNAS))]
        # Las cuatro primeras celdas son del mensaje. Las ocho últimas corresponden a B0-B7.
        nombre, identificador, dlc, num_senal = datos[:4]
        num_senal = entero(num_senal)
        distribucion = datos[-8:]
        mensaje = crear_mensaje(nombre, leer_id(identificador), entero(dlc), num_senal, distribucion)

        # Recorro solo las señales que declara el mensaje y las guardo de S1 en adelante.
        for s in range(num_senal):
            # Empiezo en la posición 4 y avanzo de 8 en 8 porque cada señal ocupa ocho celdas.
            i = 4 + 8 * s
            nombre, bytes_, tipo, factor, endian, offset, unidad, rango = datos[i:i+8]
            # Guardo factor y offset tal como se leen para calcular el raw con exactitud.
            factor, offset = leer_factor_offset(factor, offset, nombre)
            senal = crear_senal(nombre, entero(bytes_), tipo, factor, endian, offset, unidad, rango)
            mensaje["Senales"].append(senal)

        mensajes.append(mensaje)

    return mensajes


def copiar_excel(entrada, salida):
    # Preparo la carpeta y sustituyo la salida cuando la copia ya está completa.
    salida.parent.mkdir(parents=True, exist_ok=True)
    with TemporaryDirectory(dir=salida.parent) as carpeta:
        copia = Path(carpeta) / salida.name
        shutil.copy2(entrada, copia)  # Copia idéntica: datos, colores, desplegables y filas vacías.
        copia.replace(salida)


def mostrar_mensajes(mensajes):
    # Muestro los datos generales y la distribución en el orden de las columnas del Excel.
    cabecera = COLUMNAS[:4] + COLUMNAS[-8:]
    print("\t".join(cabecera))
    for mensaje in mensajes:
        fila = [
            mensaje["Nombre"], f'0x{mensaje["ID"]:X}', str(mensaje["DLC"]),
            str(mensaje["Num_Senal"]),
        ]
        print("\t".join(fila + mensaje["Distribucion"]))
