def crear_mensaje(nombre, identificador, dlc, num_senal, distribucion):
    # Creo un MensajeCAN con los datos de una fila y su distribución de B0 a B7.
    mensaje = {
        "Nombre": nombre,
        "ID": identificador,
        "DLC": dlc,
        "Num_Senal": num_senal,
        "Senales": [],
        "Distribucion": distribucion,
        "TramaCAN": None,
    }
    return mensaje


def crear_senal(nombre, bytes_, tipo, factor, endian, offset, unidad, rango):
    # Creo una Senal con sus ocho campos del Excel.
    # Dejo vacíos los valores que rellenaré cuando haga la conversión.
    senal = {
        "Nombre": nombre,
        "Bytes": bytes_,
        "Type": tipo,
        "Factor": factor,
        "Endian": endian,
        "Offset": offset,
        "Unidad": unidad,
        "Rango": rango,
        "Valor_fisico": None,
        # Aquí guardaré el entero que calculo antes de pasarlo a los bytes de la trama.
        "Valor_raw": None,
        "Valor_hex": None,
    }
    return senal
