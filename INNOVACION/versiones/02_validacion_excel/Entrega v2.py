#CODIGO PARA LEER Y COPIAR EL EXCEL 
from pathlib import Path  #Buscar archivos y trabajar con las rutas de las carpeetas 
from zipfile import ZipFile, BadZipFile    # ZipFile sirve para abrir el Excel, porque un .xlsx por dentro contiene varios archivos.
                                           # BadZipFile sirve para detectar si el archivo esta dañado o no se puede abrir correctamente.
from xml.etree import ElementTree as ET    #Sirve para leer los archivos XML que hay dentro del Excel.
import shutil #Sirve para copiar archivos, en nuestro caso crear un Excel igual al original.
import re #Sirve para comprobar que los textos tienen el formato correcto.


# Busco el Excel en la misma carpeta donde tengo este Python.
CARPETA = Path(__file__).parent    
ENTRADA = CARPETA / "BBDD_entrada_ejemplo.xlsx"
SALIDA = CARPETA / "BBDD_salida.xlsx"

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
            raise ValueError("El Excel debe tener exactamente UNA hoja")  #Raise se utilza para lanzar un error si encontramos uno, aparece mucho en el codigo.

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


def entero(valor):  # Compruebo que el dato sea un numero entero y lo devuelvo.
    numero = float(str(valor).strip())
    if not numero.is_integer():
        raise ValueError
    return int(numero)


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
             # Compruebo el nombre, ID, DLC y numero de señales del mensaje.
            if not dato(0) or not dato(1):
                raise ValueError("faltan Mensaje o ID")
            identificador = int(dato(1), 0) if dato(1).lower().startswith("0x") else entero(dato(1))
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
                float(factor.replace(",", "."))
                float(offset.replace(",", "."))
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


def main():  # Compruebo primero que el Excel exista.
    if not ENTRADA.is_file():
        print(f"ERROR: no encuentro {ENTRADA.name} en la misma carpeta")
        raise SystemExit(1)
    try: # Leo el Excel y reviso sus datos. Si hay errores paro el programa.
        filas = leer_excel(ENTRADA)
        mensajes, vacias = revisar(filas)
    except (ValueError, BadZipFile, KeyError, ET.ParseError, OSError) as error:
        print("ERROR en el Excel:", error)
        print("No se ha generado una copia nueva.")
        raise SystemExit(1)
    shutil.copy2(ENTRADA, SALIDA)  # Copia idéntica: datos, colores, desplegables y filas vacías.
    print(f"OK: {mensajes} mensajes correctos; también se han revisado las filas vacías")
    print(f"Excel de salida creado: {SALIDA.name}")


if __name__ == "__main__":  #Cuando ejecutas un archivo Python directamente, esa variable contiene el texto main es decir name = main por lo tanto ese if seria correcto y llamaria al main...
    main()
