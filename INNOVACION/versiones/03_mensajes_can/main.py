from argparse import ArgumentParser
from xml.etree import ElementTree as ET
from zipfile import BadZipFile  # Detecto si el .xlsx está dañado.

from bbdd import ENTRADA, SALIDA, copiar_excel, guardar_mensajes, leer_excel, mostrar_mensajes, revisar
from conversion_can import mostrar_ejemplo


def main(entrada=ENTRADA, salida=SALIDA, *, ejemplo=False):  # Compruebo primero que el Excel exista.
    if not entrada.is_file():
        print(f"ERROR: no encuentro el Excel en {entrada}")
        raise SystemExit(1)

    try:  # Leo el Excel y reviso sus datos. Si hay errores paro el programa.
        filas = leer_excel(entrada)
        total, vacias = revisar(filas)
        mensajes = guardar_mensajes(filas)
        # Si ejecuto con --ejemplo, hago la prueba en memoria y dejo el Excel de salida como está.
        if not ejemplo:
            copiar_excel(entrada, salida)
    except (ValueError, BadZipFile, KeyError, ET.ParseError, OSError) as error:
        print("ERROR en el Excel:", error)
        print("No se ha generado una copia nueva.")
        raise SystemExit(1)

    print(f"OK: {total} mensajes correctos y {vacias} filas vacías")
    if not ejemplo:
        print(f"Excel de salida creado: {salida}")
    mostrar_mensajes(mensajes)

    if ejemplo:
        try:
            mostrar_ejemplo(mensajes)
        except ValueError as error:
            print("ERROR en el ejemplo:", error)
            raise SystemExit(1)


# Cuando ejecuto este archivo directamente, Python pone __name__ a "__main__".
if __name__ == "__main__":
    argumentos = ArgumentParser()
    argumentos.add_argument("--ejemplo", action="store_true", help="Prueba la conversión CAN en memoria")
    main(ejemplo=argumentos.parse_args().ejemplo)
