
#Codifo para leer.
from pathlib import Path
import can #recibir las tramas a través del adaptador CAN.
import cantools #Poder leer el DBC


INTERFAZ = "..." #Es el adaptaodor usb-can
CANAL = "..." #identifica la conexion CAN del adaptador que quiero abrir
BITRATE = None  #b/s


dbc = cantools.database.load_file(Path(__file__).with_name("ecu.dbc")) #__file__ es este archivo Python, with_name busca ecu.dbc a su lado(misma carpeta).

#Una vez abierta la conexion el with se encarga de cerrarla cuando se termine de ejecutarse el for
with can.Bus(interface=INTERFAZ, channel=CANAL, bitrate=BITRATE) as bus:
    # Voy recibiendo tramas continuamente, Cada vuelta procesa una trama nueva.
    for trama in bus:
        if trama.is_error_frame or trama.is_remote_frame:
            continue  #el continue sirve para poder saltar a la siguiente trama si la que ha llegado tiene error

        try:  #trama contiene lo recibido y mensaje contiene su definición en el DBC.
            mensaje = dbc.get_message_by_frame_id(trama.arbitration_id)
            if trama.is_extended_id != mensaje.is_extended_frame: #Si no coincide con el formato del DBC, saltamos esta trama.

                continue

            #decode extrae la señal en el mismo orden y trama.data contiene los bytes recibidos
            valores = mensaje.decode(
                trama.data, decode_choices=False, allow_excess=False
                #ExPLICACION: Cojo los bytes que me han llegado de la ECU y uso el DBC para interpretarlos.
                #Python calcula el valor real de cada señal aplicando su factor y su offset.
                #allow_excess es basicamnete si me llega algo con un formato o longuitud distitna al excel salto a la siguiente trama

            )
        except (KeyError, cantools.database.errors.DecodeError, ValueError) as error:
            print(f"No se pudo interpretar el ID {trama.arbitration_id:#x}: {error}")
            continue #que trama fallo y el porque


        # Guardo las señales según el byte donde empiezan
        señales_por_byte = {}

        for señal in mensaje.signals:

            if señal.name not in valores:
                continue

            inicio = señal.start // 8

            # Calculo cuantos bytes ocupa la señal
            if señal.byte_order == "little_endian":
                fin = (señal.start + señal.length - 1) // 8
            else:
                fin = inicio + (7 - señal.start % 8 + señal.length - 1) // 8

            señales_por_byte[inicio] = (señal, fin - inicio + 1)


        # CReo las columnas como en nuestro Excel
        columnas = ["MENSAJE", "DLC", "ID"]
        fila = [mensaje.name, trama.dlc, hex(trama.arbitration_id)]

        
        for i in range(8):

            columnas += [
                f"B{i}", f"Type{i}", f"Offset{i}", f"Factor{i}",
                f"Unidad{i}", "NºBytes Ocupa", f"M/L-Sb{i}",
                "Little/Big -Endi", f"Rango{i}"
            ]

            
            byte = trama.data[i] if i < len(trama.data) else ""

            if i in señales_por_byte:

                señal, numero_bytes = señales_por_byte[i]

                fila += [
                    byte,
                    señal.name,
                    señal.offset,
                    señal.scale,
                    señal.unit or "",
                    numero_bytes,
                    "",
                    señal.byte_order,
                    (señal.minimum, señal.maximum)
                ]

            else:
                
                fila += [byte, "", "", "", "", "", "", "", ""]


        
        print("\t".join(map(str, columnas)))
        print("\t".join(map(str, fila)))
