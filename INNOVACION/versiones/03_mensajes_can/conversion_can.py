from fractions import Fraction


from bbdd import leer_factor_offset, limites_rango, numero_decimal


def conversion_Excel_CAN(mensaje, j, valor):
    # El índice j empieza en cero: j=0 es S1, j=1 es S2, etc.
    if not 0 <= j < len(mensaje["Senales"]):
        raise ValueError(f"No existe la señal S{j + 1} en {mensaje['Nombre']}")
    senal = mensaje["Senales"][j]
    nombre = senal["Nombre"]
    # Aquí valor es lo que quiero representar, por ejemplo 20 V o 30 grados.
    valor_fisico = numero_decimal(valor)

    minimo, maximo = limites_rango(senal["Rango"], nombre)
    if not minimo <= valor_fisico <= maximo:
        raise ValueError(f"{nombre}: {valor_fisico} está fuera del rango {senal['Rango']}")

    factor, offset = leer_factor_offset(senal["Factor"], senal["Offset"], nombre)

    # Calculo el raw con una división exacta. Si queda una fracción, paro la conversión.
    raw = (Fraction(valor_fisico) - Fraction(offset)) / Fraction(factor)
    # Si el denominador es 1, el raw es entero. Por ejemplo, 20 V dan un raw de 2000.
    if raw.denominator != 1:
        raise ValueError(f"{nombre}: {valor_fisico} no se puede representar con ese factor y offset")
    valor_raw = int(raw)

    # Formateo el hexadecimal con todos los bytes de la señal, de izquierda a derecha.
    # Si el raw es negativo, signed=True lo convierte a los bytes con complemento a dos.
    # Aquí escribo 07D0 para leer el número. Luego ordeno esos bytes al montar la trama.
    signed = senal["Type"] == "signed"
    try:
        valor_hex = valor_raw.to_bytes(senal["Bytes"], "big", signed=signed).hex().upper()
    except OverflowError as error:
        raise ValueError(f"{nombre}: el raw {valor_raw} no cabe en {senal['Bytes']} byte(s)") from error

    # Guardo lo que introduje, el entero que calculé y cómo se escribe ese entero en hex.
    senal["Valor_fisico"] = valor_fisico
    senal["Valor_raw"] = valor_raw
    senal["Valor_hex"] = f"0x{valor_hex}"
    # Si cambio una señal, vuelvo a montar la trama antes de usarla.
    mensaje["TramaCAN"] = None


def montar_trama_CAN(mensaje):
    # Reservo solo los bytes del DLC. En la prueba local los «--» del DLC quedan a 00.
    trama = bytearray(mensaje["DLC"])
    distribucion = mensaje["Distribucion"][:mensaje["DLC"]]

    for numero, senal in enumerate(mensaje["Senales"], start=1):
        raw = senal["Valor_raw"]
        if raw is None:
            raise ValueError(f"Falta convertir S{numero}: {senal['Nombre']}")

        # Al montar la trama, coloco los bytes en orden Little o Big según el Excel.
        orden = senal["Endian"].lower()
        datos = raw.to_bytes(senal["Bytes"], orden, signed=senal["Type"] == "signed")
        # Busco las posiciones de esta señal. En BMS_Estado, S1 ocupa B0 y B1.
        posiciones = [b for b, referencia in enumerate(distribucion) if referencia == f"S{numero}"]
        # Con zip junto cada posición con su byte. strict=True comprueba que haya uno para cada posición.
        for b, dato in zip(posiciones, datos, strict=True):
            trama[b] = dato

    # Guardo la trama completa cuando ya he colocado todos los bytes de las señales.
    mensaje["TramaCAN"] = bytes(trama)
    return mensaje["TramaCAN"]


def mostrar_ejemplo(mensajes):
    # Busco el mensaje del ejemplo y asigno los valores a las señales por su nombre.
    valores = {"Voltaje": 20, "Temperatura": 30}
    mensaje = next((m for m in mensajes if m["Nombre"] == "BMS_Estado"), None)
    if mensaje is None or sorted(s["Nombre"] for s in mensaje["Senales"]) != sorted(valores):
        raise ValueError("El ejemplo necesita BMS_Estado con las señales Voltaje y Temperatura")

    for j, senal in enumerate(mensaje["Senales"]):
        conversion_Excel_CAN(mensaje, j, valores[senal["Nombre"]])
    trama = montar_trama_CAN(mensaje)

    print(f"\nEjemplo de conversión: {mensaje['Nombre']} (DLC {mensaje['DLC']})")
    for senal in mensaje["Senales"]:
        print(
            f"{senal['Nombre']}: {senal['Valor_fisico']} {senal['Unidad']} "
            f"-> raw {senal['Valor_raw']} -> hex {senal['Valor_hex']}"
        )
    print("Trama CAN:", " ".join(f"B{b}={dato:02X}" for b, dato in enumerate(trama)))
