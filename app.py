# -*- coding: utf-8 -*-

from flask import Flask, request, redirect, send_file, url_for
from datetime import datetime
from pathlib import Path
from openpyxl import Workbook, load_workbook
from threading import Timer
from zipfile import BadZipFile
import webbrowser
import os
import html

app = Flask(__name__)

CARPETA_PROGRAMA = Path(__file__).parent
ARCHIVO_EXCEL = CARPETA_PROGRAMA / "reporte_financiero.xlsx"

LINK_MERCADO_PAGO = "https://link.mercadopago.cl/gestionestudiantil"

ENCABEZADOS = [
    "Fecha",
    "Tipo",
    "RUT",
    "Nombre completo",
    "Detalle",
    "Monto",
    "Comprobante"
]


def crear_excel_nuevo():
    wb = Workbook()
    ws = wb.active
    ws.title = "Movimientos"
    ws.append(ENCABEZADOS)
    wb.save(ARCHIVO_EXCEL)


def crear_excel():
    if not ARCHIVO_EXCEL.exists():
        crear_excel_nuevo()
        return

    try:
        wb = load_workbook(ARCHIVO_EXCEL)
    except BadZipFile:
        crear_excel_nuevo()
        return
    except Exception:
        crear_excel_nuevo()
        return

    if "Movimientos" not in wb.sheetnames:
        ws = wb.create_sheet("Movimientos")
        ws.append(ENCABEZADOS)
        wb.save(ARCHIVO_EXCEL)
        return

    ws = wb["Movimientos"]

    encabezados_actuales = []
    for columna in range(1, len(ENCABEZADOS) + 1):
        encabezados_actuales.append(ws.cell(row=1, column=columna).value)

    if encabezados_actuales != ENCABEZADOS:
        crear_excel_nuevo()
        return

    wb.save(ARCHIVO_EXCEL)


def guardar_movimiento(tipo, rut, nombre, detalle, monto, comprobante):
    crear_excel()

    wb = load_workbook(ARCHIVO_EXCEL)
    ws = wb["Movimientos"]

    fecha = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    ws.append([
        fecha,
        tipo,
        rut,
        nombre,
        detalle,
        int(monto),
        comprobante
    ])

    wb.save(ARCHIVO_EXCEL)


def formato_pesos(valor):
    return "$" + format(int(valor), ",").replace(",", ".")


def leer_movimientos():
    crear_excel()

    wb = load_workbook(ARCHIVO_EXCEL)
    ws = wb["Movimientos"]

    lista_gastos = []
    lista_ingresos = []
    total_gastos = 0
    total_ingresos = 0

    for fila in ws.iter_rows(min_row=2, max_col=7, values_only=True):
        fecha = fila[0]
        tipo = fila[1]
        rut = fila[2]
        nombre = fila[3]
        detalle = fila[4]
        monto = fila[5]
        comprobante = fila[6]

        if tipo is None or monto is None:
            continue

        monto = int(monto)

        movimiento = {
            "fecha": "" if fecha is None else str(fecha),
            "tipo": "" if tipo is None else str(tipo),
            "rut": "" if rut is None else str(rut),
            "nombre": "" if nombre is None else str(nombre),
            "detalle": "" if detalle is None else str(detalle),
            "monto": monto,
            "comprobante": "" if comprobante is None else str(comprobante)
        }

        if tipo == "Gasto":
            lista_gastos.append(movimiento)
            total_gastos += monto

        if tipo == "Ingreso":
            lista_ingresos.append(movimiento)
            total_ingresos += monto

    saldo = total_ingresos - total_gastos

    return lista_gastos, lista_ingresos, total_gastos, total_ingresos, saldo


def crear_filas_ingresos(lista_ingresos):
    if len(lista_ingresos) == 0:
        return '<tr><td colspan="6" class="sin-datos-tabla">No hay ingresos registrados.</td></tr>'

    filas = ""

    for ingreso in reversed(lista_ingresos):
        filas += """
        <tr>
            <td>{fecha}</td>
            <td>{rut}</td>
            <td>{nombre}</td>
            <td>{detalle}</td>
            <td class="monto-ingreso">{monto}</td>
            <td>{comprobante}</td>
        </tr>
        """.format(
            fecha=html.escape(ingreso["fecha"]),
            rut=html.escape(ingreso["rut"]),
            nombre=html.escape(ingreso["nombre"]),
            detalle=html.escape(ingreso["detalle"]),
            monto=formato_pesos(ingreso["monto"]),
            comprobante=html.escape(ingreso["comprobante"])
        )

    return filas


def crear_filas_gastos(lista_gastos):
    if len(lista_gastos) == 0:
        return '<tr><td colspan="5" class="sin-datos-tabla">No hay gastos registrados.</td></tr>'

    filas = ""

    for gasto in reversed(lista_gastos):
        filas += """
        <tr>
            <td>{fecha}</td>
            <td>{rut}</td>
            <td>{nombre}</td>
            <td>{detalle}</td>
            <td class="monto-gasto">{monto}</td>
        </tr>
        """.format(
            fecha=html.escape(gasto["fecha"]),
            rut=html.escape(gasto["rut"]),
            nombre=html.escape(gasto["nombre"]),
            detalle=html.escape(gasto["detalle"]),
            monto=formato_pesos(gasto["monto"])
        )

    return filas


def pagina(mensaje=""):
    try:
        lista_gastos, lista_ingresos, total_gastos, total_ingresos, saldo = leer_movimientos()
        filas_ingresos = crear_filas_ingresos(lista_ingresos)
        filas_gastos = crear_filas_gastos(lista_gastos)
        texto_mensaje = ""
    except Exception as error:
        total_gastos = 0
        total_ingresos = 0
        saldo = 0
        filas_ingresos = '<tr><td colspan="6" class="sin-datos-tabla">No se pudieron cargar los ingresos.</td></tr>'
        filas_gastos = '<tr><td colspan="5" class="sin-datos-tabla">No se pudieron cargar los gastos.</td></tr>'
        texto_mensaje = "Error al cargar el Excel: " + html.escape(str(error))

    if mensaje != "":
        texto_mensaje = html.escape(mensaje)

    bloque_mensaje = ""
    if texto_mensaje != "":
        bloque_mensaje = '<div class="alerta">' + texto_mensaje + '</div>'

    html_pagina = """
<!DOCTYPE html>
<html lang="es">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Billetera UNAB</title>

    <style>
        * {
            box-sizing: border-box;
            font-family: Arial, sans-serif;
        }

        body {
            margin: 0;
            min-height: 100vh;
            background:
                radial-gradient(circle at top left, rgba(34, 197, 94, 0.24), transparent 35%),
                radial-gradient(circle at top right, rgba(59, 130, 246, 0.24), transparent 35%),
                linear-gradient(180deg, #f8fafc, #e2e8f0);
            color: #0f172a;
        }

        .barra {
            background: linear-gradient(135deg, #064e3b, #16a34a);
            color: white;
            padding: 24px 8%;
            display: flex;
            justify-content: space-between;
            align-items: center;
            box-shadow: 0 8px 25px rgba(15, 23, 42, 0.25);
        }

        .titulo {
            font-size: 30px;
            font-weight: bold;
            margin-bottom: 6px;
        }

        .subtitulo {
            font-size: 15px;
            opacity: 0.9;
        }

        .boton-excel {
            color: white;
            border: 1px solid rgba(255,255,255,0.8);
            padding: 13px 22px;
            border-radius: 30px;
            text-decoration: none;
            font-weight: bold;
        }

        .boton-excel:hover {
            background: white;
            color: #064e3b;
        }

        .contenedor {
            width: 88%;
            margin: 34px auto;
        }

        .bienvenida {
            background: rgba(255,255,255,0.94);
            padding: 30px;
            border-radius: 26px;
            margin-bottom: 26px;
            box-shadow: 0 10px 28px rgba(15, 23, 42, 0.12);
            border-left: 8px solid #16a34a;
        }

        .bienvenida h1 {
            margin: 0 0 10px 0;
            font-size: 34px;
        }

        .bienvenida p {
            margin: 0;
            color: #64748b;
            font-size: 17px;
        }

        .alerta {
            background: #fee2e2;
            color: #991b1b;
            border: 1px solid #fecaca;
            padding: 15px;
            border-radius: 14px;
            margin-bottom: 24px;
            font-weight: bold;
        }

        .tarjetas {
            display: grid;
            grid-template-columns: repeat(3, 1fr);
            gap: 22px;
            margin-bottom: 28px;
        }

        .tarjeta {
            color: white;
            padding: 30px;
            border-radius: 26px;
            min-height: 155px;
            box-shadow: 0 10px 25px rgba(15, 23, 42, 0.16);
            position: relative;
            overflow: hidden;
        }

        .verde {
            background: linear-gradient(135deg, #15803d, #22c55e);
        }

        .roja {
            background: linear-gradient(135deg, #be123c, #fb7185);
        }

        .azul {
            background: linear-gradient(135deg, #1d4ed8, #38bdf8);
        }

        .tarjeta h3 {
            margin: 0 0 15px 0;
            font-size: 15px;
            letter-spacing: 1px;
        }

        .tarjeta p {
            margin: 0;
            font-size: 38px;
            font-weight: bold;
        }

        .zona-principal {
            display: grid;
            grid-template-columns: 1fr 1.15fr;
            gap: 28px;
        }

        .panel, .historial {
            background: rgba(255,255,255,0.97);
            border-radius: 26px;
            box-shadow: 0 10px 28px rgba(15, 23, 42, 0.12);
        }

        .panel {
            padding: 28px;
            margin-bottom: 28px;
        }

        .panel h2 {
            margin: 0 0 20px 0;
            font-size: 24px;
        }

        .ingreso {
            color: #15803d;
        }

        .gasto {
            color: #be123c;
        }

        label {
            display: block;
            margin-bottom: 8px;
            font-weight: bold;
            color: #334155;
        }

        input, select {
            width: 100%;
            padding: 14px;
            border: 1px solid #cbd5e1;
            border-radius: 14px;
            font-size: 16px;
            margin-bottom: 18px;
            background: #f8fafc;
        }

        input:focus, select:focus {
            outline: none;
            border-color: #16a34a;
            box-shadow: 0 0 0 3px rgba(22, 163, 74, 0.18);
        }

        .caja-ficticio {
            display: flex;
            align-items: center;
            background: #f0fdf4;
            border: 1px solid #bbf7d0;
            padding: 12px;
            border-radius: 12px;
            margin-bottom: 18px;
            gap: 10px;
        }

        .caja-ficticio input[type="checkbox"] {
            width: 20px;
            height: 20px;
            margin: 0;
            cursor: pointer;
        }

        .caja-ficticio label {
            margin: 0;
            color: #166534;
            cursor: pointer;
            user-select: none;
        }

        .fila {
            display: grid;
            grid-template-columns: 1fr 1fr;
            gap: 18px;
        }

        .boton {
            width: 100%;
            border: none;
            padding: 15px;
            border-radius: 15px;
            color: white;
            font-weight: bold;
            font-size: 17px;
            cursor: pointer;
            text-align: center;
            text-decoration: none;
            display: block;
        }

        .boton:hover {
            transform: translateY(-2px);
            box-shadow: 0 8px 18px rgba(15, 23, 42, 0.20);
        }

        .btn-pago {
            background: linear-gradient(135deg, #1d4ed8, #38bdf8);
            margin-bottom: 14px;
        }

        .btn-ingreso {
            background: linear-gradient(135deg, #15803d, #22c55e);
        }

        .btn-gasto {
            background: linear-gradient(135deg, #be123c, #f43f5e);
        }

        .caja-pago {
            background: #eff6ff;
            border: 1px solid #bfdbfe;
            border-radius: 20px;
            padding: 18px;
            margin-bottom: 20px;
        }

        .caja-pago p {
            margin: 0;
            color: #475569;
            font-size: 15px;
        }

        .pasos {
            display: grid;
            grid-template-columns: repeat(3, 1fr);
            gap: 10px;
            margin-bottom: 20px;
        }

        .paso {
            background: #f8fafc;
            border: 1px solid #e2e8f0;
            color: #475569;
            border-radius: 14px;
            padding: 12px;
            text-align: center;
            font-size: 14px;
        }

        .historial {
            overflow-x: auto;
        }

        .historial-titulo {
            background: linear-gradient(135deg, #0f172a, #334155);
            color: white;
            padding: 24px 28px;
            font-size: 23px;
            font-weight: bold;
        }

        .historial-contenido {
            padding: 26px;
        }

        table {
            width: 100%;
            border-collapse: collapse;
            margin-bottom: 28px;
            font-size: 15px;
        }

        th {
            background: #f1f5f9;
            color: #334155;
            text-align: left;
            padding: 13px;
        }

        td {
            border-bottom: 1px solid #e2e8f0;
            padding: 13px;
            color: #475569;
        }

        .monto-ingreso {
            color: #15803d;
            font-weight: bold;
        }

        .monto-gasto {
            color: #be123c;
            font-weight: bold;
        }

        .sin-datos-tabla {
            text-align: center;
            color: #64748b;
            background: #f8fafc;
        }

        @media (max-width: 950px) {
            .barra {
                flex-direction: column;
                gap: 18px;
                text-align: center;
            }

            .tarjetas, .zona-principal, .fila, .pasos {
                grid-template-columns: 1fr;
            }

            .contenedor {
                width: 92%;
            }
        }
    </style>
</head>

<body>
    <div class="barra">
        <div>
            <div class="titulo">Billetera UNAB</div>
            <div class="subtitulo">Gestor financiero estudiantil - Sede República</div>
        </div>

        <a class="boton-excel" href="/descargar_excel">Descargar Excel</a>
    </div>

    <div class="contenedor">
        __MENSAJE__

        <div class="bienvenida">
            <h1>Panel financiero estudiantil</h1>
            <p>Registra ingresos, gastos y comprobantes de pago en un solo lugar.</p>
        </div>

        <div class="tarjetas">
            <div class="tarjeta verde">
                <h3>TOTAL INGRESOS</h3>
                <p>__TOTAL_INGRESOS__</p>
            </div>

            <div class="tarjeta roja">
                <h3>TOTAL GASTOS</h3>
                <p>__TOTAL_GASTOS__</p>
            </div>

            <div class="tarjeta azul">
                <h3>SALDO DISPONIBLE</h3>
                <p>__SALDO__</p>
            </div>
        </div>

        <div class="zona-principal">
            <div>
                <div class="panel">
                    <h2 class="ingreso">Ingresar Dinero</h2>

                    <div class="caja-pago" id="seccion-link-pago">
                        <a class="boton btn-pago" href="__LINK_MERCADO_PAGO__" target="_blank">
                            Pagar con Mercado Pago
                        </a>
                        <p>Después de pagar, copia el número de comprobante u operación y guárdalo abajo.</p>
                    </div>

                    <div class="pasos" id="seccion-pasos-pago">
                        <div class="paso">1. Presiona el botón</div>
                        <div class="paso">2. Realiza el pago</div>
                        <div class="paso">3. Guarda el comprobante</div>
                    </div>

                    <form action="/registrar_ingreso" method="POST">
                        <div class="caja-ficticio">
                            <input type="checkbox" id="ficticio" name="ficticio" onchange="alternarFicticio(this)">
                            <label for="ficticio">Es dinero ficticio / Simulación de prueba</label>
                        </div>

                        <div class="fila">
                            <div>
                                <label>RUT</label>
                                <input type="text" name="rut" placeholder="Ej: 12.345.678-9" required>
                            </div>

                            <div>
                                <label>Nombre completo</label>
                                <input type="text" name="nombre" placeholder="Ej: Juan Pérez González" required>
                            </div>
                        </div>

                        <div class="fila">
                            <div>
                                <label>Origen / Detalle</label>
                                <input type="text" id="origen" name="origen" placeholder="Ej: Mercado Pago" required>
                            </div>

                            <div>
                                <label>Monto ($)</label>
                                <input type="number" name="monto" min="1" required>
                            </div>
                        </div>

                        <div id="seccion-comprobante">
                            <label>Comprobante de compra</label>
                            <input type="text" id="comprobante" name="comprobante" placeholder="Ej: número de operación Mercado Pago" required>
                        </div>

                        <button class="boton btn-ingreso" type="submit">Guardar Ingreso en Excel</button>
                    </form>
                </div>

                <div class="panel">
                    <h2 class="gasto">Registrar Gasto</h2>

                    <form action="/registrar_gasto" method="POST">
                        <div class="fila">
                            <div>
                                <label>RUT</label>
                                <input type="text" name="rut" placeholder="Ej: 12.345.678-9" required>
                            </div>

                            <div>
                                <label>Nombre completo</label>
                                <input type="text" name="nombre" placeholder="Ej: Juan Pérez González" required>
                            </div>
                        </div>

                        <div class="fila">
                            <div>
                                <label>Categoría</label>
                                <select name="categoria" required>
                                    <option value="Transporte">Transporte</option>
                                    <option value="Almuerzo/Comida">Almuerzo/Comida</option>
                                    <option value="Materiales/Estudio">Materiales/Estudio</option>
                                    <option value="Ocio">Ocio</option>
                                </select>
                            </div>

                            <div>
                                <label>Monto ($)</label>
                                <input type="number" name="monto" min="1" required>
                            </div>
                        </div>

                        <button class="boton btn-gasto" type="submit">Guardar Gasto en Excel</button>
                    </form>
                </div>
            </div>

            <div class="historial">
                <div class="historial-titulo">Historial de Movimientos</div>

                <div class="historial-contenido">
                    <h2 class="ingreso">Ingresos</h2>

                    <table>
                        <tr>
                            <th>Fecha</th>
                            <th>RUT</th>
                            <th>Nombre</th>
                            <th>Detalle</th>
                            <th>Monto</th>
                            <th>Comprobante</th>
                        </tr>
                        __FILAS_INGRESOS__
                    </table>

                    <h2 class="gasto">Gastos</h2>

                    <table>
                        <tr>
                            <th>Fecha</th>
                            <th>RUT</th>
                            <th>Nombre</th>
                            <th>Categoría</th>
                            <th>Monto</th>
                        </tr>
                        __FILAS_GASTOS__
                    </table>
                </div>
            </div>
        </div>
    </div>

    <script>
        function alternarFicticio(checkbox) {
            const seccionLink = document.getElementById('seccion-link-pago');
            const seccionPasos = document.getElementById('seccion-pasos-pago');
            const seccionComprobante = document.getElementById('seccion-comprobante');
            const inputComprobante = document.getElementById('comprobante');
            const inputOrigen = document.getElementById('origen');

            if (checkbox.checked) {
                seccionLink.style.display = 'none';
                seccionPasos.style.display = 'none';
                seccionComprobante.style.display = 'none';

                inputComprobante.removeAttribute('required');
                inputComprobante.value = 'FICTICIO';

                inputOrigen.value = 'Dinero Ficticio';
            } else {
                seccionLink.style.display = 'block';
                seccionPasos.style.display = 'grid';
                seccionComprobante.style.display = 'block';

                inputComprobante.setAttribute('required', 'true');
                inputComprobante.value = '';
                inputOrigen.value = '';
            }
        }
    </script>
</body>
</html>
"""

    html_pagina = html_pagina.replace("__MENSAJE__", bloque_mensaje)
    html_pagina = html_pagina.replace("__TOTAL_INGRESOS__", formato_pesos(total_ingresos))
    html_pagina = html_pagina.replace("__TOTAL_GASTOS__", formato_pesos(total_gastos))
    html_pagina = html_pagina.replace("__SALDO__", formato_pesos(saldo))
    html_pagina = html_pagina.replace("__LINK_MERCADO_PAGO__", LINK_MERCADO_PAGO)
    html_pagina = html_pagina.replace("__FILAS_INGRESOS__", filas_ingresos)
    html_pagina = html_pagina.replace("__FILAS_GASTOS__", filas_gastos)

    return html_pagina


@app.route("/")
def inicio():
    return pagina()


@app.route("/registrar_ingreso", methods=["POST"])
def registrar_ingreso():
    try:
        rut = request.form["rut"]
        nombre = request.form["nombre"]
        origen = request.form["origen"]
        monto = request.form["monto"]

        es_ficticio = "ficticio" in request.form

        if es_ficticio:
            comprobante = "FICTICIO"
        else:
            comprobante = request.form["comprobante"]

        guardar_movimiento("Ingreso", rut, nombre, origen, monto, comprobante)

        return redirect(url_for("inicio"))

    except PermissionError:
        return pagina("Cierra el archivo Excel antes de guardar un nuevo ingreso.")

    except Exception as error:
        return pagina("Error al guardar el ingreso: " + str(error))


@app.route("/registrar_gasto", methods=["POST"])
def registrar_gasto():
    try:
        rut = request.form["rut"]
        nombre = request.form["nombre"]
        categoria = request.form["categoria"]
        monto = request.form["monto"]

        guardar_movimiento("Gasto", rut, nombre, categoria, monto, "")

        return redirect(url_for("inicio"))

    except PermissionError:
        return pagina("Cierra el archivo Excel antes de guardar un nuevo gasto.")

    except Exception as error:
        return pagina("Error al guardar el gasto: " + str(error))


@app.route("/descargar_excel")
def descargar_excel():
    try:
        crear_excel()

        if not ARCHIVO_EXCEL.exists():
            return pagina("No se pudo crear el archivo Excel.")

        return send_file(
            ARCHIVO_EXCEL,
            as_attachment=True,
            download_name="reporte_financiero.xlsx"
        )

    except PermissionError:
        return pagina("Cierra el archivo Excel antes de descargarlo.")

    except Exception as error:
        return pagina("Error al descargar el Excel: " + str(error))


def abrir_chrome():
    url = "http://127.0.0.1:5000"

    rutas_chrome = [
        r"C:\Program Files\Google\Chrome\Application\chrome.exe",
        r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe"
    ]

    for ruta in rutas_chrome:
        if os.path.exists(ruta):
            webbrowser.register("chrome", None, webbrowser.BackgroundBrowser(ruta))
            webbrowser.get("chrome").open(url)
            return

    webbrowser.open(url)


if __name__ == "__main__":
    Timer(2, abrir_chrome).start()
    app.run(host="127.0.0.1", port=5000, debug=True, use_reloader=False)