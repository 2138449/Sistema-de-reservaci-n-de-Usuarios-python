import pandas as pd
import datetime as dt
from tabulate import tabulate  # type: ignore
import json
import csv
import openpyxl
from openpyxl import Workbook
from openpyxl.styles import Font, Border, Side, Alignment
import os

salas = {}
claves_clientes = []
folios_eventos = []
eventos = {"sala" : [],
           "cliente" : [],
           "evento" : [],
           "turno" : [],
           "fecha" : []
           }

clientes = {"Apellidos" : [],
            "Nombres" : [],
            }

if os.path.exists("reservaciones.json"):
    print("Se cargaron datos guardados previamente desde un archivo existente")
    with open("reservaciones.json", "r") as archivo:
        datos = json.load(archivo)
        salas = datos.get("salas", {})
        folios_eventos = datos.get("folios_eventos", [])
        eventos = datos.get("eventos", {})
        claves_clientes = datos.get("claves_clientes", [])
        clientes = datos.get("clientes", [])
else:
    print("No se encontraron archivos previos, iniciando con datos vacíos")

fecha_hoy = dt.date.today()


if not folios_eventos:
    contador_eventos = 1
else:
    contador_eventos = len(folios_eventos) + 1
    
if not claves_clientes:
    contador_clientes = 1
else:
    contador_clientes = len(claves_clientes) + 1
if not salas:
    contador_salas = 1
else:
    salas_enteros = salas.copy()
    salas = {}
    for id_sala, datos_sala in salas_enteros.items():
        salas[int(id_sala)] = datos_sala
    contador_salas = len(salas) + 1

print("*"*70)
print("\t***Bienvenido al sistema de reservacion de eventos***")
print("*"*70)

while True:
    print("\n===============Menu===============")
    print("1.Registrar evento")
    print("2.Editar nombre del evento")
    print("3.Consultar reservaciones")
    print("4.Registrar cliente")
    print("5.Registrar sala")
    print("6.Salir")
    print("="*34)
    
    try:
        opcion = int(input("Ingrese una opcion: "))
    except ValueError:
        print("Favor de digitar un numero valido\n")
        continue
    
    match opcion:
        case 1:
            print("\n===============Registrar evento===============\n")
            if not salas:
                print("Favor de registrar una sala previamente para poder registrar un evento\n")
                continue
            
            if not claves_clientes:
                print("Favor de registrar un cliente previamente para poder registrar un evento\n")
                continue
                        
            df_clientes = pd.DataFrame(clientes)
            df_clientes.index = claves_clientes
            df_clientes.index.name = "Clave de cliente"
            df_clientes = df_clientes.sort_values(by="Apellidos")
            
            while True:
                print("\n***************Clientes registrados***************")
                print(tabulate(df_clientes, headers='keys', tablefmt="fancy_grid", stralign="center", numalign="center"))
                
                try:
                    clave_cliente_elegida = int(input("Ingresa tu clave de cliente: "))
                    if clave_cliente_elegida not in claves_clientes:
                        print("El cliente no existe\n")
                        salida = input("Escriba X si quiere regresar al menu principal, si no digita cualquier otro caracter: ")
                        if salida.upper() == "X":
                            break
                        continue
                    else:
                        while True:     
                            fecha_elegida = input("Ingrese la fecha del evento (dd/mm/aaaa): ")
                            try:
                                fecha_evento = dt.datetime.strptime(fecha_elegida, "%d/%m/%Y").date()
                                
                            except ValueError:
                                print("Favor de digitar una fecha valida\n")
                                continue

                            if (fecha_evento - fecha_hoy).days < 2:
                                print("La fecha debe ser al menos dos días después de la fecha actual\n")
                                continue
                            break
                        
                        print("\n")
                        eventos_df = pd.DataFrame(eventos)
                        eventos_df.index = folios_eventos
                        eventos_df.index.name = "Folio"
                        filtro_fecha = eventos_df["fecha"] == fecha_elegida
                        eventos_fecha = eventos_df[filtro_fecha]
                        
                        salas_turnos_disponibles = {}
                        for sala_id, sala_info in salas.items():
                            capacidad_sala = sala_info[1]
                            
                            turnos_ocupados = []
                            for _, ren in eventos_fecha.iterrows():
                                if ren["sala"] == sala_id:
                                    turnos_ocupados.append(ren["turno"])
                            
                            turnos_disponibles = [turno for turno in ["MATUTINO", "VESPERTINO", "NOCTURNO"] if turno not in turnos_ocupados]
                            
                            if fecha_elegida not in salas_turnos_disponibles:
                                salas_turnos_disponibles[fecha_elegida] = {}
                            salas_turnos_disponibles[fecha_elegida][sala_id] = [capacidad_sala, turnos_disponibles]

                        print(f"*****Salas disponibles para la fecha {fecha_elegida}*****")
                        filas_tabla_salas = []
                        for sala_id, info in salas_turnos_disponibles[fecha_elegida].items():
                            filas_tabla_salas.append([sala_id, salas[sala_id][0], info[0], ', '.join(info[1])])
                        
                        headers = ["Sala ID","Nombre Sala", "Cupo","TURNO"]
                        tabla = tabulate(filas_tabla_salas, headers, tablefmt="fancy_grid", stralign="center", numalign="center")
                        print(tabla)
                        
                        while True:
                            try:
                                sala_elegida = int(input("Ingrese el ID de la sala: "))
                            except:
                                print("Favor de digitar un numero valido\n")
                                continue
                            
                            sala_encontrada = False
                            for sala_id, sala_info in salas.items():
                                if sala_id == sala_elegida:
                                    sala_encontrada = True
                                    break
        
                            if not sala_encontrada:
                                print("La sala no existe\n")
                                continue
                            break

                        while True:
                            turno_elegido = input("Ingrese el turno: ")
                            if turno_elegido.upper() not in ["MATUTINO", "VESPERTINO", "NOCTURNO"]:
                                print("Turno no valido\n")
                                continue
                            
                            for turno_disponible in salas_turnos_disponibles[fecha_elegida][sala_elegida][1]:
                                if turno_elegido.upper() == turno_disponible.upper():
                                    turno_ocupado = False
                                    break
                                else:
                                    turno_ocupado = True
                            
                            if turno_ocupado:
                                print("Este turno ya está ocupado para la sala y fecha seleccionadas. Por favor, elija otro turno.\n")
                                continue
                            break
                        
                        while True:
                            nombre_evento = input("Ingrese el nombre del evento: ")
                            if not nombre_evento:
                                print("El nombre del evento no puede estar vacio\n") 
                                continue
                            if nombre_evento.isspace():
                                print("El nombre del evento no puede consistir solo en espacios en blanco\n")
                                continue
                            if nombre_evento.isdigit():
                                print("El nombre del evento no puede ser un numero\n")
                                continue
                            break

                        folios_eventos.append(contador_eventos)
                        eventos["sala"].append(sala_elegida)
                        eventos["cliente"].append(clave_cliente_elegida)
                        eventos["evento"].append(nombre_evento.upper())
                        eventos["turno"].append(turno_elegido.upper())
                        eventos["fecha"].append(fecha_elegida)
                        contador_eventos += 1
                        print("***Evento registrado con exito***")
                        
                        break      
                except ValueError:
                    print("Favor de digitar un numero valido\n")
                    salida = input("Escriba X si quiere regresar al menu principal, si no digita cualquier otro caracter: ")
                    if salida.upper() == "X":
                        break
                    continue
        
        case 2:
            print("\n===============Editar nombre del evento===============\n")
            while True:
                fecha_inicio = input("Ingrese desde que fecha consultar los eventos (dd/mm/aaaa): ")
                try:
                    fecha_inicio = dt.datetime.strptime(fecha_inicio, "%d/%m/%Y").date()
                    break
                except ValueError:
                    print("Favor de digitar una fecha valida\n")
                    continue

            while True:
                fecha_fin = input("Ingrese hasta que fecha consultar los eventos (dd/mm/aaaa): ")
                try:
                    fecha_fin = dt.datetime.strptime(fecha_fin, "%d/%m/%Y").date()
                    if fecha_fin < fecha_inicio:
                        print("La fecha final no puede menor a la fecha inicial\n")
                        continue
                    break
                except ValueError:
                    print("Favor de digitar una fecha valida\n")
                    continue

            eventos_df = pd.DataFrame(eventos)
            eventos_df.index = folios_eventos
            eventos_df.index.name = "Folio"
            
            eventos_df["fecha_dt"] = pd.to_datetime(eventos_df["fecha"], format="%d/%m/%Y").dt.date
            
            filtro_rango_fechas = (eventos_df["fecha_dt"] >= fecha_inicio) & (eventos_df["fecha_dt"] <= fecha_fin)
            eventos_en_rango = eventos_df[filtro_rango_fechas].drop(columns=["fecha_dt"])

            if eventos_en_rango.empty:
                print(f"\nNo hay eventos registrados entre {fecha_inicio} y {fecha_fin}\n")
                continue
            else:
                print(f"\n\t*****Eventos registrados entre {fecha_inicio} y {fecha_fin}*****")
                filas_tabla_eventos = []
                for folio, ren in eventos_en_rango.iterrows():
                    nombre_sala = salas[ren["sala"]][0]
                    nombre_cliente = clientes["Nombres"][ren["cliente"]-1] + " " + clientes["Apellidos"][ren["cliente"]-1]
                    nombre_evento = ren["evento"]
                    turno_evento = ren["turno"]
                    fecha_evento = ren["fecha"]
                    filas_tabla_eventos.append([folio, nombre_sala, nombre_cliente, nombre_evento, turno_evento, fecha_evento])
                    
                    headers = ["Folio del evento", "Sala", "Cliente", "Evento", "Turno", "Fecha"]
                    tabla = tabulate(filas_tabla_eventos, headers, tablefmt="fancy_grid", stralign="center", numalign="center")
                print(tabla)

            while True:
                try:
                    folio_evento_elegido = int(input("Ingrese el folio del evento a editar: "))
                    if folio_evento_elegido not in eventos_en_rango.index:
                        print("Elegir folio de evento dentro de las opciones mostradas\n")
                        print(tabla)
                        continue
                    break
                except ValueError:
                    print("Favor de digitar un numero valido\n")
                    continue
            while True:
                    nuevo_nombre_evento = input("Ingrese el nuevo nombre del evento: ")
                    if not nuevo_nombre_evento:
                        print("El nombre del evento no puede estar vacio\n")
                        continue
                    if nuevo_nombre_evento.isspace():
                        print("El nombre del evento no puede consistir solo en espacios en blanco\n")
                        continue
                    if nuevo_nombre_evento.isdigit():
                        print("El nombre del evento no puede ser un numero\n")
                        continue
                    
                    indice_evento = folios_eventos.index(folio_evento_elegido)
                    eventos["evento"][indice_evento] = nuevo_nombre_evento.upper()
                    print("***Nombre del evento editado con exito***")
                    break
                
        case 3:
            print("\n===============Consultar reservaciones===============\n")
            while True:
                fecha_consulta = input("Ingrese la fecha a consultar (dd/mm/aaaa): ")
                try:
                    fecha_consulta_dt = dt.datetime.strptime(fecha_consulta, "%d/%m/%Y").date()
                    break
                except ValueError:
                    print("Favor de digitar una fecha valida\n")
                continue
    
            eventos_df = pd.DataFrame(eventos)
            eventos_df.index = folios_eventos
            eventos_df.index.name = "Folio"

            filtro_fecha_consulta = eventos_df["fecha"] == fecha_consulta

            if eventos_df[filtro_fecha_consulta].empty:
                    print(f"\nNo hay eventos registrados para la fecha {fecha_consulta}\n")
            else:
                    df_clientes = pd.DataFrame(clientes)
                    df_clientes.index = claves_clientes
                    df_clientes.index.name = "CLIENTES"
                
                    filas_tabla = []

                    for folio, evento_data in eventos_df[filtro_fecha_consulta].iterrows():
                        sala_id = evento_data["sala"]
                        cliente_id = evento_data["cliente"]
                        nombre_evento = evento_data["evento"]
                        turno = evento_data["turno"]

                        nombre_sala = salas[sala_id][0]
                        nombre_cliente = df_clientes.loc[cliente_id, "Nombres"]
                        apellido_cliente = df_clientes.loc[cliente_id, "Apellidos"]

                        filas_tabla.append([nombre_sala, f"{nombre_cliente} {apellido_cliente}", nombre_evento, turno])
                        
                    headers = ["SALA","CLIENTE","EVENTO","TURNO"]

                    tabla = tabulate(filas_tabla, headers, tablefmt="fancy_grid", stralign="center", numalign="center")

                    print("*" * 70)
                    print(f"\t** REPORTE DE RESERVACIONES PARA EL DÍA {fecha_consulta} **")
                    print("*" * 70)
                    print(tabla)
                    print("*" * 70)
                    print("\t**\t\tFIN DEL REPORTE\t\t**")    
                    print("*" * 70)
                    
                    while True:
                        print("\n==========Menu de exportacion de datos==========")
                        print("A. Guardar en JSON")
                        print("B. Guardar en CSV")
                        print("C. Guardar en Excel")
                        opcion_exportacion = input("Ingrese una opcion o bien digite alguna otra tecla para regresar al menu principal: ")
                        match opcion_exportacion.upper():
                            case "A":
                                datos = {
                                    "salas": salas,
                                    "folios_eventos": folios_eventos,
                                    "eventos": eventos,
                                    "claves_clientes": claves_clientes,
                                    "clientes": clientes}
                                with open("datos.json", "w") as archivo:
                                    json.dump(datos, archivo, indent=4)

                                print("Datos guardados correctamente en formato JSON")

                            case "B":
                                with open("salas.csv","w", encoding="latin1", newline="") as archivo:
                                    grabador=csv.writer(archivo)
                                    grabador.writerow(["id_sala", "nombre", "capacidad"])
                                    for sala_id, sala_datos in salas.items():
                                        grabador.writerow([sala_id]+sala_datos)
                                        
                                with open("folios_eventos.csv", "w", encoding="latin1", newline="") as archivo:
                                    grabador = csv.writer(archivo)
                                    grabador.writerow(["folios_eventos"])
                                    for folio in folios_eventos:
                                        grabador.writerow([folio])
                                        
                                with open("claves_clientes.csv", "w", encoding="latin", newline="") as archivo:
                                    grabador = csv.writer(archivo)
                                    grabador.writerow(["claves_clientes"])
                                    for clave in claves_clientes:
                                        grabador.writerow([clave])
                                        
                                with open("eventos.csv", "w", encoding="latin", newline="") as archivo:
                                    grabador = csv.writer(archivo)
                                    grabador.writerow(["sala", "cliente", "evento", "turno", "fecha"])
                                    for i in range(len(eventos["sala"])):
                                        grabador.writerow([eventos["sala"][i], eventos["cliente"][i], eventos["evento"][i], eventos["turno"][i], eventos["fecha"][i]])
                                        
                                with open("clientes.csv", "w", encoding="latin", newline="") as archivo:
                                    grabador = csv.writer(archivo)
                                    grabador.writerow(["Apellidos", "Nombres"])
                                    for i in range(len(clientes["Apellidos"])):
                                        grabador.writerow([clientes["Apellidos"][i], clientes["Nombres"][i]])
                                        
                                print("Datos guardados correctamente en formato CSV")
                            
                            case "C":
                                libro = openpyxl.Workbook()
                                hoja = libro.active
                                hoja.title = "Reservaciones"

                                negritas = Font(bold=True)
                                borde_inferior = Border(bottom=Side(border_style="thick"))
                                centrado = Alignment(horizontal="center", vertical="center", wrap_text=True)

                                encabezados = ["SALA","CLIENTE","EVENTO","TURNO"]
                                hoja.append(encabezados)

                                for celda in hoja[1]:
                                        celda.font = negritas
                                        celda.border = borde_inferior
                                        celda.alignment = centrado
                                    
                                for fila_num, fila in enumerate(filas_tabla, start=2):
                                        for col_num, valor in enumerate(fila, start=1):
                                            celda = hoja.cell(row=fila_num, column=col_num, value=valor)
                                            celda.alignment = centrado

                                for col in ["A","B","C","D"]:
                                    hoja.column_dimensions[col].width = 50

                                libro.save("reporte_tabular.xlsx")

                                print("ARCHIVO EXCEL GENERADO")
                                print("Datos guardados correctamente en formato Excel")

                            case _:
                                break
                        break

        case 4:
            print("\n===============Registrar un cliente===============\n")
            while True:
                nombre = input("Ingrese nombre(s) del cliente: ")
                if not nombre:
                    print("El nombre no puede estar vacio\n") 
                    continue
                elif nombre.isdigit():
                    print("El nombre no puede ser un numero\n")    
                    continue
                elif nombre.isspace():
                    print("El nombre no puede consistir solo en espacios en blanco\n")
                    continue
                else:
                    break
                
            while True:
                apellido = input("Ingrese los apellidos del cliente: ")
                if not apellido:
                    print("El apellido no puede estar vacio\n") 
                    continue
                elif apellido.isdigit():
                    print("El apellido no puede ser un numero\n")
                    continue
                if apellido.isspace():
                    print("El apellido no puede consistir solo en espacios en blanco\n")
                    continue

                validacion = False
                try:
                    for i in range(len(clientes["Nombres"])):
                        if clientes["Nombres"][i].lower() == nombre.lower() and clientes["Apellidos"][i].lower() == apellido.lower():
                            validacion = True
                            break
                    
                    if validacion:
                        print("Ese cliente ya esta registrado\n")
                        continue
                    break
                except:
                    break

            claves_clientes.append(contador_clientes)
            clientes["Nombres"].append(nombre.upper())
            clientes["Apellidos"].append(apellido.upper())
            contador_clientes += 1
            print("\n***Cliente registrado con exito***")
          
        case 5:
            print("\n===============Registrar una sala===============\n")
            while True:
                nombre_sala = input("Ingrese el nombre de la sala: ")
                if not nombre_sala:
                    print("El nombre de la sala no puede estar vacio\n") 
                    continue
                if nombre_sala.isdigit():
                    print("El nombre de la sala no puede ser un numero\n")
                    continue
                if nombre_sala.isspace():
                    print("El nombre de la sala no puede consistir solo en espacios en blanco\n")
                    continue
                
                validacion = False
                for sala in salas.values():
                    if sala[0] == nombre_sala.upper():
                        validacion = True
                        break
                
                if validacion:
                    print("El nombre de la sala ya existe\n")
                    continue
                break
                
            while True:    
                capacidad = input("Ingrese la capacidad de la sala: ")
                try:
                    if int(capacidad) <= 0:
                        print("La capacidad debe ser mayor a 0")
                        continue
                    salas[contador_salas] = [nombre_sala.upper(), int(capacidad)]
                    contador_salas += 1
                    print("\n***Sala registrada con exito***")
                    break
                    
                except ValueError:
                    print("Favor de digitar un numero valido\n")
                    continue
        
        case 6:
            decision = input("Escriba C para confirmar la salida del programa, para regresar al menu principal digite cualquier otra tecla: ")
            if decision.upper() == "C":
                datos = {"salas": salas,
                    "folios_eventos": folios_eventos,
                    "eventos": eventos,
                    "claves_clientes": claves_clientes,
                    "clientes": clientes
                    }
                with open("reservaciones.json", "w") as archivo:
                    json.dump(datos, archivo, indent=4)
                print("="*70)
                print("\nGracias por usar el sistema de reservacion, vuelva pronto")
                print("="*70)
                break
            continue
        
        case _:
            print("\nOpcion no valida, favor de intentarlo de nuevo")