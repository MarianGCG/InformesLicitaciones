from io import BytesIO
from PIL import Image, ImageDraw, ImageFont
from datetime import datetime, date
from docx import Document
from docx.shared import Inches, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.section import WD_SECTION
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from decimal import Decimal, ROUND_HALF_UP
from html.parser import HTMLParser
import re
from datetime import datetime
def obtener_fuente(tamano, negrita=False):
    """
    Busca una fuente disponible en Windows o Linux.
    """

    rutas = []

    if negrita:
        rutas.extend([
            r"C:\Windows\Fonts\arialbd.ttf",
            "/usr/share/fonts/truetype/msttcorefonts/Arial_Bold.ttf",
            "/usr/share/fonts/truetype/liberation2/LiberationSans-Bold.ttf",
        ])
    else:
        rutas.extend([
            r"C:\Windows\Fonts\arial.ttf",
            "/usr/share/fonts/truetype/msttcorefonts/Arial.ttf",
            "/usr/share/fonts/truetype/liberation2/LiberationSans-Regular.ttf",
        ])

    for ruta in rutas:
        try:
            return ImageFont.truetype(ruta, tamano)
        except Exception:
            pass

    return ImageFont.load_default()


def texto(valor):
    """
    Convierte cualquier valor a texto limpio.
    """
    if valor is None:
        return "-"

    valor = str(valor).strip()

    return valor if valor else "-"


def formatear_fecha(fecha):
    if not fecha:
        return "-"

    return fecha.strftime("%d/%m/%Y")


def obtener_empresa_registro(registro):
    """
    Devuelve la Empresa asociada al registro.
    """

    if registro.empresa_oferente:
        return registro.empresa_oferente

    if registro.empresa_proveedor:
        return registro.empresa_proveedor

    return None

def agregar_tabla_resultados(documento, registros, empresa, hay_mas_registros=False):
    """
    Genera la tabla de resultados como imagen
    y la inserta en el documento Word.

    Los anchos son fijos.
    Los competidores se muestran TODOS,
    separados por comas y sin recortar.
    """

    columnas = [
        ("Proceso", 200),
        ("R", 35),
        ("OC", 45),
        ("Comprador", 380),
        ("Empresas que también licitaron", 700),
        ("Apertura", 110),
        ("Estado", 120),
        ("Oferta", 120),
        ("Mon", 50),
        ("Descripción", 320),
    ]
    

    columnas = [
        (nombre, ancho )
        for nombre, ancho in columnas
    ]
    # ========================================================
    # FUENTES
    # ========================================================

    fuente_encabezado = obtener_fuente(
        20 ,
        negrita=True
    )

    fuente_normal = obtener_fuente(
        16 
    )

    # SOLO esta columna lleva letra más chica
    fuente_competidores = obtener_fuente(
        15 
    )

    # ========================================================
    # PREPARAR FILAS
    # ========================================================

    filas = []

    for registro in registros:

        oc = (
            registro.numero_oc
            if registro.numero_oc
            else "-"
        )

        oferta = (
            f"{registro.precio_total_oferta:,.2f}"
            if registro.precio_total_oferta is not None
            else "-"
        )

        # ----------------------------------------------------
        # COMPETIDORES
        # ----------------------------------------------------

        competidores = getattr(
            registro,
            "competidores",
            None
        )

        if competidores:

            if isinstance(
                competidores,
                (list, tuple, set)
            ):
                competidores = ", ".join(
                    str(nombre).strip()
                    for nombre in competidores
                    if str(nombre).strip()
                )

            else:
                competidores = str(
                    competidores
                ).strip()

                competidores = (
                    competidores
                    .replace(" ; ", ", ")
                    .replace(";", ", ")
                )

        else:
            competidores = "-"

        # ----------------------------------------------------
        # FILA
        # ----------------------------------------------------

        filas.append([
            texto(registro.numero_proceso),
            texto(registro.numero_renglon),
            texto(oc),
            texto(registro.comprador),
            competidores,
            formatear_fecha(
                registro.fecha_apertura
            ),
            texto(registro.estado),
            oferta,
            texto(registro.moneda_oferta),
            texto(registro.descripcion_renglon),
        ])

    # ========================================================
    # CONFIGURACIÓN
    # ========================================================

    margen = 14  
    alto_linea = 30
    alto_encabezado = 30 

    ancho_total = (
        sum(
            ancho
            for _, ancho in columnas
        )
        + margen * 1
    )

    # ========================================================
    # IMAGEN PROVISORIA PARA MEDIR TEXTO
    # ========================================================

    imagen_provisoria = Image.new(
        "RGB",
        (
            ancho_total,
            100
        ),
        "white"
    )

    dibujo = ImageDraw.Draw(
        imagen_provisoria
    )

    # ========================================================
    # ENVOLVER TEXTO
    # ========================================================

    def envolver_texto(
        valor,
        fuente,
        ancho_disponible
    ):
        valor = str(valor)

        if not valor:
            return ["-"]

        palabras = valor.split()
        lineas = []
        linea_actual = ""

        for palabra in palabras:

            if not linea_actual:
                candidata = palabra
            else:
                candidata = (
                    linea_actual
                    + " "
                    + palabra
                )

            bbox = dibujo.textbbox(
                (0, 0),
                candidata,
                font=fuente
            )

            ancho_texto = (
                bbox[2] - bbox[0]
            )

            if ancho_texto <= ancho_disponible:
                linea_actual = candidata
            else:

                if linea_actual:
                    lineas.append(
                        linea_actual
                    )

                linea_actual = palabra

        if linea_actual:
            lineas.append(
                linea_actual
            )

        return lineas or ["-"]


    
    def envolver_competidores(
        valor,
        ancho_disponible
    ):
        """
        Muestra TODOS los competidores,
        separados por comas y acomodados
        en un máximo de 2 líneas.

        Reduce solamente el tamaño de letra
        si es necesario para que entren.
        """

        valor = str(valor).strip()

        if not valor:
            return [("-", fuente_competidores)]

        # --------------------------------------------------------
        # SEPARAR EMPRESAS
        # --------------------------------------------------------

        empresas = [
            empresa.strip()
            for empresa in valor.split(",")
            if empresa.strip()
        ]

        if not empresas:
            return [("-", fuente_competidores)]

        # --------------------------------------------------------
        # USAR SIEMPRE LA MISMA FUENTE
        # --------------------------------------------------------

        

        fuente = fuente_competidores


        linea_1 = ""
        linea_2 = ""

        for empresa in empresas:

            candidata_1 = (
                empresa
                if not linea_1
                else linea_1 + ", " + empresa
            )

            ancho_1 = dibujo.textbbox(
                (0, 0),
                candidata_1,
                font=fuente
            )[2]

            if ancho_1 <= ancho_disponible:
                linea_1 = candidata_1
                continue

            candidata_2 = (
                empresa
                if not linea_2
                else linea_2 + ", " + empresa
            )

            linea_2 = candidata_2

        lineas = []

        if linea_1:
            lineas.append(
                (linea_1, fuente)
            )

        if linea_2:
            lineas.append(
                (linea_2, fuente)
            )

        return lineas
        
    def texto_una_linea(valor, fuente, ancho_disponible):
        """
        Muestra el texto en una sola línea.
        Si no entra, lo corta y agrega ...
        """

        valor = str(valor).strip()

        if not valor:
            return "-"

        # Sacamos saltos de línea y espacios repetidos
        valor = " ".join(valor.split())

        bbox = dibujo.textbbox(
            (0, 0),
            valor,
            font=fuente
        )

        ancho_texto = bbox[2] - bbox[0]

        if ancho_texto <= ancho_disponible:
            return valor

        sufijo = "..."

        texto_cortado = ""

        for caracter in valor:

            candidata = (
                texto_cortado
                + caracter
                + sufijo
            )

            bbox = dibujo.textbbox(
                (0, 0),
                candidata,
                font=fuente
            )

            ancho_candidata = (
                bbox[2] - bbox[0]
            )

            if ancho_candidata > ancho_disponible:
                break

            texto_cortado += caracter

        return texto_cortado.rstrip() + sufijo

    # ========================================================
    # CALCULAR ALTURA DE CADA FILA
    # ========================================================


    alturas_filas = []

    for fila in filas:

        # --------------------------------------------
        # Competidores: SIEMPRE máximo 2 líneas
        # --------------------------------------------

        competidores = fila[4]

        lineas_competidores = envolver_competidores(
            competidores,
            columnas[4][1] - 12
        )

        cantidad_lineas = 1

        # Los competidores pueden ocupar hasta 2 líneas
        cantidad_lineas = max(
            cantidad_lineas,
            len(lineas_competidores)
        )

        # --------------------------------------------
        # Resto de las columnas
        # --------------------------------------------

        for indice, valor in enumerate(fila):

            # Competidores ya los calculamos arriba
            if indice == 4:
                continue

            _, ancho = columnas[indice]

            # Descripción: una sola línea
            if indice == 9:
                cantidad_lineas = max(
                    cantidad_lineas,
                    1
                )
                continue

            lineas = envolver_texto(
                valor,
                fuente_normal,
                ancho - 12
            )

            cantidad_lineas = max(
                cantidad_lineas,
                len(lineas)
            )

        # --------------------------------------------
        # Altura de la fila
        # --------------------------------------------

        alturas_filas.append(
            cantidad_lineas * alto_linea
        )



    # ========================================================
    # ALTURA TOTAL
    # ========================================================

    alto_total = (
        margen
        + alto_encabezado
        + sum(alturas_filas)
        + margen
    )

    if hay_mas_registros:
        alto_total += 28

    # ========================================================
    # CREAR IMAGEN DEFINITIVA
    # ========================================================

    imagen = Image.new(
        "RGB",
        (
            ancho_total,
            alto_total
        ),
        "white"
    )

    dibujo = ImageDraw.Draw(
        imagen
    )

    # ========================================================
    # ENCABEZADOS
    # ========================================================

    x = margen
    y = margen

    for nombre_columna, ancho in columnas:

        dibujo.rectangle(
            [
                (x, y),
                (
                    x + ancho,
                    y + alto_encabezado
                )
            ],
            outline="black",
            fill="#EAEAEA"
        )

        lineas = envolver_texto(
            nombre_columna,
            fuente_encabezado,
            ancho - 10
        )

        y_texto = (
            y
            + (
                alto_encabezado
                - len(lineas) * alto_linea
            ) / 2
        )

        for linea in lineas:

            dibujo.text(
                (
                    x + 5,
                    y_texto
                ),
                linea,
                font=fuente_encabezado,
                fill="black"
            )

            y_texto += alto_linea

        x += ancho

    y += alto_encabezado

    # ========================================================
    # FILAS
    # ========================================================

    for numero_fila, fila in enumerate(filas):

        alto_fila = alturas_filas[
            numero_fila
        ]

        x = margen

        for indice, valor in enumerate(fila):

            _, ancho = columnas[indice]

            # Competidores con letra más chica
            if indice == 4:

                lineas_competidores = envolver_competidores(
                    valor,
                    ancho - 12
                )

                lineas = [
                    linea
                    for linea, fuente
                    in lineas_competidores
                ]

                fuente = (
                    lineas_competidores[0][1]
                    if lineas_competidores
                    else fuente_competidores
                )

            elif indice == 9:

                # ============================================
                # DESCRIPCIÓN: UNA SOLA LÍNEA + ...
                # ============================================

                fuente = fuente_normal

                descripcion = texto_una_linea(
                    valor,
                    fuente,
                    ancho - 12
                )

                lineas = [
                    descripcion
                ]

            else:

                fuente = fuente_normal

                lineas = envolver_texto(
                    valor,
                    fuente,
                    ancho - 12
                )

            dibujo.rectangle(
                [
                    (x, y),
                    (
                        x + ancho,
                        y + alto_fila
                    )
                ],
                outline="black"
            )

    # ========================================================


            if indice == 4:

                if len(lineas) == 1:

                    y_texto = y + 5
                    salto_linea = alto_linea

                elif len(lineas) == 2:

                    y_texto = y + 15
                    salto_linea = 24

                else:

                    y_texto = (
                        y
                        + (
                            alto_fila
                            - len(lineas) * alto_linea
                        ) / 2
                    )

                    salto_linea = alto_linea

            else:

                y_texto = (
                    y
                    + (
                        alto_fila
                        - len(lineas) * alto_linea
                    ) / 2
                )

                salto_linea = alto_linea


            for linea in lineas:

                dibujo.text(
                    (
                        x + 6,
                        y_texto
                    ),
                    linea,
                    font=fuente,
                    fill="black"
                )

                y_texto += salto_linea

    # ========================================================
            x += ancho

        y += alto_fila

    # ========================================================
    # RECORTAR LA IMAGEN AL ALTO REAL DE LA TABLA
    # ========================================================
    # ========================================================
    # PEQUEÑA CONTINUACIÓN VISUAL
    # ========================================================
    # Si había más de 6 registros, dejamos visible
    # solamente el comienzo de la siguiente fila.
    # No se muestra ningún dato adicional.

    if hay_mas_registros:

        # --------------------------------------------------------
        # FILA 7 - CONTINUACIÓN
        # --------------------------------------------------------

        alto_continuacion = 28

        x_continuacion = margen

        for _, ancho in columnas:

            dibujo.rectangle(
                [
                    (x_continuacion, y),
                    (
                        x_continuacion + ancho,
                        y + alto_continuacion
                    )
                ],
                outline="black"
            )

            x_continuacion += ancho

        # --------------------------------------------------------
        # PUNTOS SUSPENSIVOS DENTRO DE LA FILA
        # --------------------------------------------------------

        texto_puntos = "  ....."

        bbox = dibujo.textbbox(
            (0, 0),
            texto_puntos,
            font=fuente_competidores
        )

        alto_puntos = bbox[3] - bbox[1]

        # Puntos suspensivos en negrita y 2 puntos más grandes
        fuente_puntos = obtener_fuente(
            20,
            negrita=True
        )

        dibujo.text(
            (
                margen + 6,
                y + 2
            ),
            " ......",
            font=fuente_puntos,
            fill="black"
        )

        y += alto_continuacion


    # ========================================================



    alto_real = y + margen

    imagen = imagen.crop(
        (
            0,
            0,
            ancho_total,
            alto_real
        )
    )
    # ========================================================
    # GUARDAR IMAGEN EN MEMORIA
    # ========================================================

    buffer = BytesIO()

    imagen.save(
        buffer,
        format="PNG",
        dpi=(300, 300),
        optimize=True
    )

    buffer.seek(0)

    # ========================================================
    # INSERTAR IMAGEN EN WORD
    # ========================================================

    parrafo = documento.add_paragraph()

    parrafo.alignment = (
        WD_ALIGN_PARAGRAPH.CENTER
    )

    run = parrafo.add_run()

    run.add_picture(
        buffer,
        width=Inches(8.0)
    )



def agregar_tabla_movimientos_renovacion(
    documento,
    registros,
    fechas_fin_por_clave=None
):


    """
    Genera la tabla de movimientos de renovación como imagen
    y la inserta en el documento Word.
    Agrupa por Empresa + Proceso + Renglón.
    Conserva la fecha de fin más lejana.
    """

    columnas = [
        ("Empresa", 260),
        ("Comprador", 300),
        ("Proceso", 200),
        ("Renglón", 65),
        ("Fecha fin", 110),
        ("Descripción", 550),
    ]

    fuente_encabezado = obtener_fuente(20, negrita=True)
    fuente_normal = obtener_fuente(19)

    # ========================================================
    # AGRUPAR POR EMPRESA + PROCESO + RENGLÓN
    # ========================================================

    registros_agrupados = {}
    claves_con_orden_compra = set()

    for registro in registros:

        empresa = (
            getattr(registro, "empresa_proveedor", None)
            or getattr(registro, "empresa_oferente", None)
        )

        clave = (
            empresa.id if empresa else registro.pk,
            registro.numero_proceso,
            registro.numero_renglon,
        )

        # La OC puede estar cargada en otro registro del mismo
        # proceso y renglón, aunque no sea el que conserva la fecha más lejana.
        if getattr(registro, "numero_oc", None):
            claves_con_orden_compra.add(clave)

        anterior = registros_agrupados.get(clave)

        if (
            anterior is None
            or (
                registro.fecha_fin_contrato or date.min,
                registro.id or 0
            ) > (
                anterior.fecha_fin_contrato or date.min,
                anterior.id or 0
            )
        ):
            registros_agrupados[clave] = registro

    # ========================================================
    # PREPARAR FILAS
    # ========================================================

    filas = []

    for registro in registros_agrupados.values():

        empresa = (
            getattr(registro, "empresa_proveedor", None)
            or getattr(registro, "empresa_oferente", None)
        )

        nombre_empresa = (
            empresa.nombre if empresa else "-"
        )

        clave_grupo = (
            empresa.id if empresa else registro.pk,
            registro.numero_proceso,
            registro.numero_renglon,
        )

        clave_fecha = (
            registro.numero_proceso,
            registro.numero_renglon,
            registro.fecha_apertura,
        )

        fecha_fin_registro = (
            (fechas_fin_por_clave or {}).get(clave_fecha)
            or getattr(registro, "fecha_fin_contrato", None)
        )

        numero_proceso = texto(registro.numero_proceso)
        if clave_grupo in claves_con_orden_compra:
            numero_proceso += " *"

        fecha_fin = formatear_fecha(fecha_fin_registro)

        filas.append([
            texto(nombre_empresa),
            texto(registro.comprador),
            numero_proceso,
            texto(registro.numero_renglon),
            texto(fecha_fin),
            texto(registro.descripcion_renglon),
        ])

    margen = 14
    alto_linea = 30
    alto_encabezado = 38

    ancho_total = sum(ancho for _, ancho in columnas) + margen * 2

    imagen_provisoria = Image.new(
        "RGB", (ancho_total, 100), "white"
    )
    dibujo = ImageDraw.Draw(imagen_provisoria)

    def envolver_texto(valor, fuente, ancho_disponible):

        valor = str(valor or "-")
        palabras = valor.split()

        lineas = []
        linea_actual = ""

        for palabra in palabras:

            candidata = (
                palabra if not linea_actual
                else linea_actual + " " + palabra
            )

            bbox = dibujo.textbbox(
                (0, 0), candidata, font=fuente
            )

            if bbox[2] - bbox[0] <= ancho_disponible:
                linea_actual = candidata
            else:
                if linea_actual:
                    lineas.append(linea_actual)

                linea_actual = palabra

        if linea_actual:
            lineas.append(linea_actual)

        return lineas or ["-"]

    alturas_filas = []

    for fila in filas:

        cantidad_lineas = 1

        for indice, valor in enumerate(fila):

            _, ancho = columnas[indice]

            lineas = envolver_texto(
                valor,
                fuente_normal,
                ancho - 12
            )

            cantidad_lineas = max(
                cantidad_lineas,
                len(lineas)
            )

        alturas_filas.append(
            cantidad_lineas * alto_linea
        )

    alto_total = (
        margen
        + alto_encabezado
        + sum(alturas_filas)
        + margen
    )

    imagen = Image.new(
        "RGB",
        (ancho_total, alto_total),
        "white"
    )

    dibujo = ImageDraw.Draw(imagen)

    # ENCABEZADOS

    x = margen
    y = margen

    for nombre_columna, ancho in columnas:

        dibujo.rectangle(
            [
                (x, y),
                (x + ancho, y + alto_encabezado)
            ],
            outline="black",
            fill="#EAEAEA"
        )

        lineas = envolver_texto(
            nombre_columna,
            fuente_encabezado,
            ancho - 10
        )

        y_texto = (
            y
            + (
                alto_encabezado
                - len(lineas) * alto_linea
            ) / 2
        )

        for linea in lineas:

            dibujo.text(
                (x + 5, y_texto),
                linea,
                font=fuente_encabezado,
                fill="black"
            )

            y_texto += alto_linea

        x += ancho

    y += alto_encabezado

    # FILAS

    for numero_fila, fila in enumerate(filas):

        alto_fila = alturas_filas[numero_fila]
        x = margen

        for indice, valor in enumerate(fila):

            _, ancho = columnas[indice]

            lineas = envolver_texto(
                valor,
                fuente_normal,
                ancho - 12
            )

            dibujo.rectangle(
                [
                    (x, y),
                    (x + ancho, y + alto_fila)
                ],
                outline="black"
            )

            y_texto = (
                y
                + (
                    alto_fila
                    - len(lineas) * alto_linea
                ) / 2
            )

            for linea in lineas:

                dibujo.text(
                    (x + 6, y_texto),
                    linea,
                    font=fuente_normal,
                    fill="black"
                )

                y_texto += alto_linea

            x += ancho

        y += alto_fila

    # GUARDAR IMAGEN EN MEMORIA

    buffer = BytesIO()

    imagen.save(
        buffer,
        format="PNG",
        dpi=(300, 300),
        optimize=True
    )

    buffer.seek(0)

    # INSERTAR IMAGEN EN WORD

    parrafo = documento.add_paragraph()

    parrafo.alignment = WD_ALIGN_PARAGRAPH.CENTER

    run = parrafo.add_run()

    run.add_picture(
        buffer,
        width=Inches(8.0)
    )



def agregar_linea(documento, etiqueta, valor, tamano=None):
    """
    Agrega una línea:
    Etiqueta: valor
    """

    parrafo = documento.add_paragraph()

    parrafo.paragraph_format.space_after = Pt(0)

    run = parrafo.add_run(
        f"{etiqueta}: "
    )

    run.bold = True

    run_valor = parrafo.add_run(
        texto(valor)
    )

    if tamano is not None:
        run.font.size = Pt(tamano)
        run_valor.font.size = Pt(tamano)

    return parrafo

    
def calcular_cotizacion(registro, porcentaje_sa, tipo_destinatario="persona", prima_minima_pesos=None, tc=None,):

    """
    Calcula la cotización de Mantenimiento de Oferta
    tomando solamente un registro.

    Reglas actuales:
        - SA = 5% de la oferta
        - Tasa = 1%
        - Período = trimestral (4)
        - Prima = fórmula PRIMA del cotizador
        - Premio simple = fórmula PREMIO FINAL del cotizador
    """

    if registro is None:
        return None

    if registro.precio_total_oferta is None:
        return None

    oferta = Decimal(
        str(registro.precio_total_oferta)
    )


    suma_asegurada = (
        oferta * Decimal(str(porcentaje_sa))
        / Decimal("100")
    )

    if tipo_destinatario == "empresa":
        tasa = Decimal("0.5")
    else:
        tasa = Decimal("1")

    periodos = Decimal("4")

    moneda = (
        registro.moneda_oferta
        or ""
    ).strip().upper()

    # ========================================================
    # COTIZADOR USD
    # ========================================================

    # ========================================================
    # COTIZADOR USD
    # ========================================================

    if "USD" in moneda or "U$S" in moneda or "$US" in moneda:

        # PRIMA MÍNIMA USD
        # Corresponde al valor de P25 del COTIZADORUSD
        prima_minima = ( prima_minima_pesos / tc)
        # DERECHO DE EMISIÓN USD
        # Corresponde al valor en USD del COTIZADORUSD
        derecho_emision = ( Decimal("15500") / tc)
        prima_calculada = (
            suma_asegurada
            * tasa
            / Decimal("100")
            / periodos
        )

        # Fórmula PRIMA del Excel
        prima = max(
            prima_calculada,
            prima_minima
        )

        # Fórmula PREMIO FINAL del Excel
        recargo_administrativo = (
            prima * Decimal("0.10")
        )

        subtotal = (
            prima
            + derecho_emision
            + recargo_administrativo
        )

        intereses_internos = (
            subtotal * Decimal("0.001")
        )

        tasa_ssn = (
            subtotal * Decimal("0.006")
        )

        osseg = (
            subtotal * Decimal("0.005")
        )

        sellos = (
            subtotal * Decimal("0.0171")
        )

        iva = (
            subtotal * Decimal("0.21")
        )

        total_impuestos = (
            intereses_internos
            + tasa_ssn
            + osseg
            + sellos
            + iva
        )

        premio_final = (
            subtotal
            + total_impuestos
        )

        moneda_texto = "USD"

    # ========================================================
    # COTIZADOR PESOS
    # ========================================================

    else:

        # PRIMA MINIMA $
        prima_minima = Decimal("18000")

        # DERECHO DE EMISION $
        derecho_emision = Decimal("15500")

        prima_calculada = (
            suma_asegurada
            * tasa
            / Decimal("100")
            / periodos
        )

        # Fórmula PRIMA del Excel
        prima = max(
            prima_calculada,
            prima_minima
        )

        # Fórmula PREMIO FINAL del Excel
        escribania = Decimal("18500")
        colegio = Decimal("16500")

        recargo_administrativo = (
            prima * Decimal("0.10")
        )

        subtotal = (
            prima
            + derecho_emision
            + escribania
            + colegio
            + recargo_administrativo
        )

        intereses_internos = (
            subtotal * Decimal("0.001")
        )

        tasa_ssn = (
            subtotal * Decimal("0.006")
        )

        osseg = (
            subtotal * Decimal("0.005")
        )

        sellos = (
            subtotal * Decimal("0.0171")
        )

        iva = (
            subtotal * Decimal("0.21")
        )

        total_impuestos = (
            intereses_internos
            + tasa_ssn
            + osseg
            + sellos
            + iva
        )

        premio_final = (
            subtotal
            + total_impuestos
        )

        moneda_texto = "$"

    # ========================================================
    # REDONDEO
    # ========================================================

    def redondear(valor):
        return valor.quantize(
            Decimal("0.01"),
            rounding=ROUND_HALF_UP
        )

    return {
        "oferta": redondear(oferta),
        "suma_asegurada": redondear(
            suma_asegurada
        ),
        "prima": redondear(prima),
        "premio_final": redondear(
            premio_final
        ),
        "moneda": moneda_texto,
        "proceso": texto(
            registro.numero_proceso
        ),
        "renglon": texto(
            registro.numero_renglon
        ),
    }


class _HTMLToDocxParser(HTMLParser):
    """Convierte el HTML sencillo del editor de cartas a Word."""

    BLOQUE = {"p", "div", "br", "li", "h1", "h2", "h3", "h4"}

    def __init__(self, documento, texto_variables=None):
        super().__init__(convert_charrefs=True)
        self.documento = documento
        self.parrafo = None
        self.negrita = False
        self.cursiva = False
        self.subrayado = False
        self.alineacion = WD_ALIGN_PARAGRAPH.LEFT
        self.lista = []
        self.texto_variables = texto_variables or {}
        self.parrafo_tiene_contenido = False

    def _nuevo_parrafo(self):
        self.parrafo = self.documento.add_paragraph()
        self.parrafo.alignment = self.alineacion
        self.parrafo.paragraph_format.space_after = Pt(6)
        self.parrafo_tiene_contenido = False

    def _eliminar_parrafo_vacio(self):
        if self.parrafo is None or self.parrafo_tiene_contenido:
            return

        elemento = self.parrafo._element
        elemento.getparent().remove(elemento)
        self.parrafo = None
        self.parrafo_tiene_contenido = False

    def _asegurar_parrafo(self):
        if self.parrafo is None:
            self._nuevo_parrafo()

    def _aplicar_variables(self, texto):
        for clave, valor in self.texto_variables.items():
            texto = texto.replace("{{ " + clave + " }}", valor)
            texto = texto.replace("{{" + clave + "}}", valor)
        return texto

    def handle_starttag(self, tag, attrs):
        tag = tag.lower()

        if tag in {"strong", "b"}:
            self.negrita = True
            return
        if tag in {"em", "i"}:
            self.cursiva = True
            return
        if tag == "u":
            self.subrayado = True
            return
        if tag in {"ul", "ol"}:
            self.lista.append(tag)
            return
        if tag == "a":
            return
        if tag in {"h1", "h2", "h3", "h4"}:
            self._nuevo_parrafo()
            return
        if tag in {"p", "div", "li"}:
            self._nuevo_parrafo()
            if tag == "li":
                prefijo = "• " if self.lista and self.lista[-1] == "ul" else "1. "
                self.parrafo.add_run(prefijo)
            return
        if tag == "br":
            self._asegurar_parrafo()
            self.parrafo.add_run().add_break()
            self.parrafo_tiene_contenido = True

    def handle_endtag(self, tag):
        tag = tag.lower()
        if tag in {"strong", "b"}:
            self.negrita = False
        elif tag in {"em", "i"}:
            self.cursiva = False
        elif tag == "u":
            self.subrayado = False
        elif tag in {"ul", "ol"}:
            if self.lista:
                self.lista.pop()
        elif tag in {"p", "div", "li", "h1", "h2", "h3", "h4"}:
            self._eliminar_parrafo_vacio()

    def handle_data(self, data):
        if not data:
            return

        data = self._aplicar_variables(data)

        # El editor puede guardar saltos de línea/espacios como nodos
        # de texto. No deben generar párrafos vacíos en Word.
        if not data.strip():
            return

        self._asegurar_parrafo()
        run = self.parrafo.add_run(data)
        run.bold = self.negrita
        run.italic = self.cursiva
        run.underline = self.subrayado
        run.font.name = "Verdana"
        run.font.size = Pt(11)
        self.parrafo_tiene_contenido = True


def agregar_html_como_word(documento, contenido_html, variables):
    """Inserta el contenido HTML guardado en CartaPlantilla en Word."""
    if not contenido_html:
        return

    parser = _HTMLToDocxParser(
        documento,
        texto_variables=variables,
    )
    parser.feed(contenido_html)
    parser.close()


def generar_word_mails(
    empresas_con_registros,
    empresas_para_registro=None,
    fecha_envio=None,
    prima_minima_pesos=None,
    tc=None,
    carta="1",
    imprimir_movimientos=True,
    fecha_desde=None,
    fecha_hasta=None,
    incluir_cotizacion=False,
    fechas_fin_por_clave=None,
):


    """
    Genera un único Word usando la plantilla CartaPlantilla
    correspondiente a cada empresa y al número de carta elegido.
    """

    # Import local para evitar problemas de importación circular.
    from .models import CartaPlantilla, CartaDefinicion


    # --------------------------------------------------------
    # CONFIGURACIÓN DINÁMICA DE LA CARTA
    # --------------------------------------------------------

    definicion_carta = CartaDefinicion.objects.filter(
        codigo=str(carta)
    ).first()

    if definicion_carta:
        imprimir_movimientos = (
            definicion_carta.incluir_movimientos
        )



    documento = Document()

    # Fuente predeterminada de la carta y sus párrafos auxiliares.
    estilo_normal = documento.styles["Normal"]
    estilo_normal.font.name = "Verdana"
    estilo_normal.font.size = Pt(11)

    rpr = estilo_normal.element.get_or_add_rPr()
    rfonts = rpr.rFonts
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.insert(0, rfonts)
    rfonts.set(qn("w:ascii"), "Verdana")
    rfonts.set(qn("w:hAnsi"), "Verdana")
    rfonts.set(qn("w:eastAsia"), "Verdana")
    rfonts.set(qn("w:cs"), "Verdana")

    # --------------------------------------------------------
    # CONFIGURACIÓN DE PÁGINA
    # --------------------------------------------------------

    seccion = documento.sections[0]

    seccion.top_margin      = Inches(0.55)
    seccion.bottom_margin   = Inches(0.55)
    seccion.left_margin        = Inches(0.55)
    seccion.right_margin = Inches(0.55)

    for indice, (
        empresa,
        registros
    ) in enumerate(empresas_con_registros):

        # Actualizar los datos desde el maestro Empresa en cada generación.
        # Así se utilizan siempre el tipo de destinatario y el género vigentes.
        empresa.refresh_from_db()

        registros_ordenados = sorted(
            registros,
            key=lambda r: (
                r.precio_total_oferta is not None,
                r.precio_total_oferta or 0
            ),
            reverse=True
        )


        # Las renovaciones deben mostrar todos los movimientos
        # asociados a las claves de vencimiento encontradas.
        es_renovacion = bool(
            definicion_carta and definicion_carta.es_renovacion
        )

        if es_renovacion:

            registros_movimientos = registros_ordenados
            registros = registros_ordenados
            hay_mas_registros = False

        else:

            registros_movimientos = [
                registro
                for registro in registros_ordenados
                if not registro.numero_oc
            ]

            if str(carta) == "4":
                registros = registros_ordenados
                hay_mas_registros = False

            else:
                hay_mas_registros = len(registros_ordenados) > 6

                registros = registros_ordenados[:6]
                registros_movimientos = registros_movimientos[:6]

        # ----------------------------------------------------
        # ORGANISMOS DE LOS 6 REGISTROS DE MAYOR IMPORTE
        # ----------------------------------------------------

        compradores = []

        for registro in registros:

            comprador = (
                getattr(registro, "comprador", None)
                or ""
            ).strip()

            if comprador and comprador not in compradores:
                compradores.append(comprador)

        if len(compradores) == 0:
            organismos = ""

        elif len(compradores) == 1:
            organismos = compradores[0]

        elif len(compradores) == 2:
            organismos = f"{compradores[0]} y {compradores[1]}."

        else:
            organismos = f"{compradores[0]} y {compradores[1]}, entre otros."


            
        # ----------------------------------------------------
        # NUEVA PÁGINA
        # ----------------------------------------------------

        if indice > 0:
            documento.add_page_break()

        # ----------------------------------------------------
        # PLANTILLA DE CARTA
        # ----------------------------------------------------



        # ----------------------------------------------------
        # DETERMINAR EL TIPO DE PLANTILLA CON LOS DATOS VIGENTES
        # DEL MAESTRO EMPRESA
        # ----------------------------------------------------

        tipo_maestro = (
            (empresa.tipo_destinatario or "")
            .strip()
            .lower()
        )

        if tipo_maestro == "empresa":
            tipo = "empresa"

        elif tipo_maestro == "persona":
            genero = (
                (empresa.genero or "")
                .strip()
                .lower()
            )

            if genero not in ("mujer", "hombre"):
                raise ValueError(
                    f"No se puede generar la carta {carta} para "
                    f"'{empresa.nombre}' (CUIT {empresa.cuit}): "
                    "está identificada como Persona, pero no tiene "
                    "un género válido cargado en el maestro de Empresas."
                )

            tipo = genero

        else:
            raise ValueError(
                f"No se puede generar la carta {carta} para "
                f"'{empresa.nombre}' (CUIT {empresa.cuit}): "
                "el campo Tipo destinatario del maestro de Empresas "
                "no está cargado correctamente."
            )

        plantilla = CartaPlantilla.objects.filter(
            carta=str(carta),
            tipo_destinatario=tipo,
        ).first()

        if not plantilla:
            raise ValueError(
                f"No existe una plantilla para la carta {carta} "
                f"y el tipo de destinatario '{tipo}'."
            )

        asunto = plantilla.asunto or ""
        contenido_html = plantilla.contenido_html or ""

        nombre_pila = (
            empresa.nombre_pila
            or empresa.nombre
            or ""
        ).strip()




        variables = {
            "nombre": str(empresa.nombre or ""),
            "nombre_pila": nombre_pila,
            "cuit": str(empresa.cuit or ""),
            "organismos": organismos,
            "fecha_desde": (
                datetime.strptime(fecha_desde, "%Y-%m-%d").strftime("%d/%m/%Y")
                if fecha_desde else ""
            ),
            "fecha_hasta": (
                datetime.strptime(fecha_hasta, "%Y-%m-%d").strftime("%d/%m/%Y")
                if fecha_hasta else ""
            ),
        }

        mails_destinatario = [
            mail
            for mail in [
                empresa.email,
                empresa.email_2,
                empresa.email_3,
            ]
            if mail
        ]

        mails_destinatario = ", ".join(mails_destinatario)

        # ----------------------------------------------------
        # DESTINATARIO
        # ----------------------------------------------------

        p = documento.add_paragraph()
        run = p.add_run("Destinatario:")
        run.bold = True

        documento.add_paragraph(mails_destinatario)

        # ----------------------------------------------------
        # ASUNTO
        # ----------------------------------------------------

        # El asunto también puede contener variables de la plantilla,
        # por ejemplo: {{ nombre }} o {{ nombre_pila }}.
        # Usamos las mismas variables que en el cuerpo de la carta.

        asunto = re.sub(
            r"{{\s*(\w+)\s*}}",
            lambda match: variables.get(match.group(1), match.group(0)),
            asunto,
        )

        p = documento.add_paragraph()
        run = p.add_run("Asunto:")
        run.bold = True

        documento.add_paragraph(asunto)

        # ----------------------------------------------------
        # TEXTO DE LA CARTA
        # ----------------------------------------------------

        agregar_html_como_word(
            documento,
            contenido_html,
            variables,
        )

        # ----------------------------------------------------
        # RESULTADOS
        # ----------------------------------------------------
 

        if imprimir_movimientos:

            if definicion_carta and definicion_carta.es_renovacion:


                agregar_tabla_movimientos_renovacion(
                    documento,
                    registros_movimientos,
                    fechas_fin_por_clave
                )


            else:
                agregar_tabla_resultados(
                    documento,
                    registros_movimientos,
                    empresa,
                    hay_mas_registros
                )


        # ----------------------------------------------------
        # COTIZAR SOLAMENTE LA OFERTA MÁS ALTA
        # ----------------------------------------------------
        if incluir_cotizacion:


            registro_cotizacion = (
                registros[0]
                if registros
                else None
            )

            if registro_cotizacion:

                # ------------------------------------------------
                # Mantenimiento de Oferta 5%
                # ------------------------------------------------

                cotizacion = calcular_cotizacion(
                    registro_cotizacion,
                    5,
                    tipo,
                    prima_minima_pesos=prima_minima_pesos,
                    tc=tc,
                )

                if cotizacion:

                    # Título
                    parrafo = documento.add_paragraph()

                    run = parrafo.add_run("Cotización")
                    run.bold = True
                    run.font.size = Pt(12)

                    # Proceso + Renglón + Oferta
                    parrafo = documento.add_paragraph()

                    run = parrafo.add_run("Proceso: ")
                    run.bold = True
                    run.font.size = Pt(11)

                    run = parrafo.add_run(
                        f'{cotizacion["proceso"]}  /  '
                    )
                    run.font.size = Pt(11)

                    run = parrafo.add_run("Renglón: ")
                    run.bold = True
                    run.font.size = Pt(11)

                    run = parrafo.add_run(
                        f'{cotizacion["renglon"]}  /  '
                    )
                    run.font.size = Pt(11)

                    run = parrafo.add_run("Oferta: ")
                    run.bold = True
                    run.font.size = Pt(11)

                    run = parrafo.add_run(
                        f'{cotizacion["moneda"]} '
                        f"{cotizacion['oferta']:,.2f}"
                        .replace(",", "X")
                        .replace(".", ",")
                        .replace("X", ".")
                    )
                    run.font.size = Pt(11)

                    for run in parrafo.runs:
                        run.bold = True
                        run.underline = True

                    # ------------------------------------------------
                    # Mantenimiento de Oferta
                    # ------------------------------------------------

                    agregar_linea(
                        documento,
                        "— Mantenimiento de Oferta 5%",
                        "-"
                    ).runs[0].font.size = Pt(11)

                    agregar_linea(
                        documento,
                        "Suma Asegurada (5%)",
                        f'{cotizacion["moneda"]} '
                        f'{cotizacion["suma_asegurada"]:,.2f}'
                    ).runs[0].font.size = Pt(11)

                    agregar_linea(
                        documento,
                        "Premio simple",
                        f'{cotizacion["moneda"]} '
                        f'{cotizacion["premio_final"]:,.2f}'
                    ).runs[0].font.size = Pt(11)

                    documento.add_paragraph()

                    # ------------------------------------------------
                    # Adjudicación 10%
                    # ------------------------------------------------

                    cotizacion_adjudicacion = calcular_cotizacion(
                        registro_cotizacion,
                        10,
                        tipo,
                        prima_minima_pesos=prima_minima_pesos,
                        tc=tc,
                    )

                    if cotizacion_adjudicacion:

                        agregar_linea(
                            documento,
                            "— Adjudicación 10%",
                            "-"
                        ).runs[0].font.size = Pt(11)

                        agregar_linea(
                            documento,
                            "Suma Asegurada (10%)",
                            f'{cotizacion_adjudicacion["moneda"]} '
                            f'{cotizacion_adjudicacion["suma_asegurada"]:,.2f}'
                        ).runs[0].font.size = Pt(11)

                        agregar_linea(
                            documento,
                            "Premio simple",
                            f'{cotizacion_adjudicacion["moneda"]} '
                            f'{cotizacion_adjudicacion["premio_final"]:,.2f}'
                        ).runs[0].font.size = Pt(11)

                    documento.add_paragraph()

    # ========================================================
    # PLANILLA DE ENVÍO DE MAIL A EMPRESAS PROVEEDORAS
    # ========================================================

    documento.add_page_break()

    titulo = documento.add_paragraph()

    titulo.alignment = WD_ALIGN_PARAGRAPH.CENTER

    run = titulo.add_run(
        "Envío de Mail a Empresas Proveedoras"
    )

    run.bold = True
    run.font.size = Pt(18)

    subtitulo = documento.add_paragraph()

    subtitulo.alignment = WD_ALIGN_PARAGRAPH.CENTER

    fecha_hora_actual = datetime.now().strftime("%d/%m/%Y %H:%M")

    nombre_carta = (
        definicion_carta.nombre
        if definicion_carta
        else str(carta)
    )

    run = subtitulo.add_run(
        f"{nombre_carta} - {fecha_hora_actual}"
    )
    run.font.size = Pt(12)

    # Condiciones utilizadas
    condiciones = subtitulo.insert_paragraph_before("") if False else None

    parrafo_condiciones = documento.add_paragraph()
    parrafo_condiciones.alignment = WD_ALIGN_PARAGRAPH.CENTER

    texto_condiciones = (
        f"Incluir movimientos: "
        f"{'SI' if imprimir_movimientos else 'NO'}"
        f" | Incluir cotización: "
        f"{'SI' if incluir_cotizacion else 'NO'}"
    )

    if definicion_carta and definicion_carta.es_renovacion:

        desde = (
            definicion_carta.fecha_desde.strftime("%d/%m/%Y")
            if definicion_carta.fecha_desde else "-"
        )

        hasta = (
            definicion_carta.fecha_hasta.strftime("%d/%m/%Y")
            if definicion_carta.fecha_hasta else "-"
        )

        texto_condiciones += (
            f" | Fecha Desde: {desde}"
            f" | Fecha Hasta: {hasta}"
        )

    run_condiciones = parrafo_condiciones.add_run(texto_condiciones)
    run_condiciones.font.size = Pt(10)


    # ========================================================
    # DATOS DE COTIZACIÓN
    # ========================================================

    datos_cotizacion = documento.add_paragraph()
    datos_cotizacion.alignment = WD_ALIGN_PARAGRAPH.CENTER

    run = datos_cotizacion.add_run(
        "Prima Mínima: "
    )
    run.bold = True
    run.font.size = Pt(11)

    run = datos_cotizacion.add_run(
        f"$ {prima_minima_pesos:,.2f}"
        .replace(",", "X")
        .replace(".", ",")
        .replace("X", ".")
    )
    run.font.size = Pt(11)

    run = datos_cotizacion.add_run(
        "     TC: "
    )
    run.bold = True
    run.font.size = Pt(11)

    run = datos_cotizacion.add_run(
        f"$ {tc:,.2f}"
        .replace(",", "X")
        .replace(".", ",")
        .replace("X", ".")
    )
    run.font.size = Pt(11)

    run = datos_cotizacion.add_run(
        "     Trimestral"
    )
    run.bold = True
    run.font.size = Pt(11)


    # ========================================================
    # TABLA RESUMEN
    # ========================================================

    es_renovacion = (
        definicion_carta
        and definicion_carta.es_renovacion
    )

    cantidad_columnas = 5 if es_renovacion else 8

    tabla_envios = documento.add_table(
        rows=1,
        cols=cantidad_columnas
    )

    tabla_envios.style = "Table Grid"
    tabla_envios.autofit = False

    if es_renovacion:

        anchos = [
            Inches(1.00),   # Fecha envío
            Inches(0.90),   # CUIT
            Inches(2.30),   # Proveedor/Oferente
            Inches(1.00),   # Adjudicado
            Inches(1.00),   # Ofertó solo
        ]

        titulos = [
            "Fecha envío",
            "CUIT",
            "Proveedor/Oferente",
            "Adjudicado?",
            "Ofertó solo?",
        ]

    else:

        # ====================================================
        # RESUMEN ORIGINAL: NO MODIFICAR
        # ====================================================

        anchos = [
            Inches(1.00),
            Inches(0.80),
            Inches(1.70),
            Inches(1.05),
            Inches(0.95),
            Inches(0.75),
            Inches(0.95),
            Inches(0.75),
        ]

        titulos = [
            "Fecha envío",
            "CUIT",
            "Proveedor/Oferente",
            "Oferta",
            "Suma Asegurada 5%",
            "Premio simple 5%",
            "Suma Asegurada 10%",
            "Premio simple 10%",
        ]

    for fila in tabla_envios.rows:
        for i, ancho in enumerate(anchos):
            fila.cells[i].width = ancho

    for i, ancho in enumerate(anchos):
        tabla_envios.columns[i].width = ancho

    encabezados = tabla_envios.rows[0].cells

    for celda, titulo in zip(encabezados, titulos):
        celda.text = titulo

        for parrafo in celda.paragraphs:
            for run in parrafo.runs:
                run.bold = True
                run.font.size = Pt(10)

    empresas_registro = (
        empresas_para_registro
        if empresas_para_registro is not None
        else [
            empresa
            for empresa, registros
            in empresas_con_registros
        ]
    )


    # ----------------------------------------------------
    # ORDENAR PROVEEDORES POR OFERTA
    # DE MAYOR A MENOR
    # ----------------------------------------------------

    def oferta_empresa(empresa):

        registros_empresa = []

        for empresa_lista, registros_lista in empresas_con_registros:

            if empresa_lista.id == empresa.id:
                registros_empresa = registros_lista
                break

        # ----------------------------------------------------
        # TOMAR LA OFERTA MÁS ALTA DEL PROVEEDOR
        # ----------------------------------------------------

        registros_con_oferta = [
            registro
            for registro in registros_empresa
            if registro.precio_total_oferta is not None
        ]

        registro_cotizacion = max(
            registros_con_oferta,
            key=lambda registro: registro.precio_total_oferta
        ) if registros_con_oferta else None

        if registro_cotizacion:
            return registro_cotizacion.precio_total_oferta

        return Decimal("-1")


    empresas_registro = sorted(
        empresas_registro,
        key=oferta_empresa,
        reverse=True
    )
    
    numero_proveedor = 1

    if es_renovacion:

        # ====================================================
        # RESUMEN DE RENOVACIONES - 5 COLUMNAS
        # ====================================================

        todos_los_registros = {}

        for empresa_lista, registros_lista in empresas_con_registros:
            for registro in registros_lista:
                todos_los_registros[registro.pk] = registro

        todos_los_registros = list(todos_los_registros.values())

        for empresa in empresas_registro:

            registros_empresa = []

            for empresa_lista, registros_lista in empresas_con_registros:
                if empresa_lista.id == empresa.id:
                    registros_empresa = registros_lista
                    break



            # ====================================================
            # IDENTIFICAR AL ADJUDICATARIO
            # ====================================================

            claves_empresa = {
                (
                    registro.numero_proceso,
                    registro.numero_renglon,
                    registro.fecha_apertura,
                )
                for registro in registros_empresa
            }

            adjudicatarios = set()

            for registro in todos_los_registros:

                clave = (
                    registro.numero_proceso,
                    registro.numero_renglon,
                    registro.fecha_apertura,
                )

                if clave not in claves_empresa:
                    continue

                if registro.numero_oc:

                    empresa_ganadora = (
                        registro.empresa_proveedor
                        or registro.empresa_oferente
                    )

                    if empresa_ganadora:
                        adjudicatarios.add(empresa_ganadora.nombre)


            # ¿Esta empresa fue adjudicada?
            adjudicado = any(
                registro.numero_oc
                for registro in registros_empresa
            )

            if adjudicado:
                texto_adjudicado = "SI"
            else:
                nombres_adjudicatarios = {
                    registro.nombre_adjudicatario
                    for registro in registros_empresa
                    if getattr(registro, "nombre_adjudicatario", "")
                }

                texto_adjudicado = (
                    ", ".join(sorted(nombres_adjudicatarios))
                    if nombres_adjudicatarios
                    else "-"
                )
                


            # Procesos, renglones y fechas de esta empresa
            claves_empresa = {
                (
                    registro.numero_proceso,
                    registro.numero_renglon,
                    registro.fecha_apertura,
                )
                for registro in registros_empresa
            }

            tiene_otro_oferente = False

            for registro in todos_los_registros:

                clave = (
                    registro.numero_proceso,
                    registro.numero_renglon,
                    registro.fecha_apertura,
                )

                if clave not in claves_empresa:
                    continue

                otras_empresas = []

                if registro.empresa_oferente:
                    otras_empresas.append(registro.empresa_oferente)

                if registro.empresa_proveedor:
                    otras_empresas.append(registro.empresa_proveedor)

                if any(
                    otra.id != empresa.id
                    for otra in otras_empresas
                ):
                    tiene_otro_oferente = True
                    break

            fila = tabla_envios.add_row().cells

            fila[0].text = f"{numero_proveedor}. {fecha_envio or ''}"
            fila[1].text = empresa.cuit or ""
            fila[2].text = empresa.nombre or ""

            fila[3].text = texto_adjudicado
            if adjudicado:
                fila[4].text = "NO" if tiene_otro_oferente else "SI"
            else:
                fila[4].text = "-"
            numero_proveedor += 1

            for celda in fila:
                for parrafo in celda.paragraphs:
                    for run in parrafo.runs:
                        run.font.size = Pt(8)

    else:

        # ====================================================
        # RESUMEN ORIGINAL
        # ESTE CÓDIGO QUEDA COMO ESTABA
        # ====================================================

        for empresa in empresas_registro:

            registros_empresa = []

            for empresa_lista, registros_lista in empresas_con_registros:

                if empresa_lista.id == empresa.id:
                    registros_empresa = registros_lista
                    break

            registros_con_oferta = [
                registro
                for registro in registros_empresa
                if registro.precio_total_oferta is not None
            ]

            registros_cotizacion = sorted(
                registros_con_oferta,
                key=lambda registro: registro.precio_total_oferta,
                reverse=True
            )[:6]

            registro_cotizacion = (
                registros_cotizacion[0]
                if registros_cotizacion
                else None
            )

            cotizacion_5 = None
            cotizacion_10 = None

            if registro_cotizacion:
                cotizacion_5 = calcular_cotizacion(
                    registro_cotizacion,
                    5,
                    empresa.tipo_destinatario or "empresa",
                    prima_minima_pesos,
                    tc,
                )

                cotizacion_10 = calcular_cotizacion(
                    registro_cotizacion,
                    10,
                    empresa.tipo_destinatario or "empresa",
                    prima_minima_pesos,
                    tc,
                )

            fila = tabla_envios.add_row().cells

            fila[0].text = f"{numero_proveedor}. {fecha_envio or ''}"
            fila[1].text = empresa.cuit or ""

            nombre_proveedor = empresa.nombre or ""

            if len(nombre_proveedor) > 27:
                nombre_proveedor = nombre_proveedor[:24] + "..."

            fila[2].text = nombre_proveedor
            numero_proveedor += 1

            if cotizacion_5:
                fila[3].text = (
                    f'{cotizacion_5["moneda"]} '
                    f'{cotizacion_5["oferta"]:,.2f}'
                )
                fila[4].text = (
                    f'{cotizacion_5["moneda"]} '
                    f'{cotizacion_5["suma_asegurada"]:,.2f}'
                )
                fila[5].text = (
                    f'{cotizacion_5["moneda"]} '
                    f'{cotizacion_5["premio_final"]:,.2f}'
                )
            else:
                fila[3].text = "-"
                fila[4].text = "-"
                fila[5].text = "-"

            if cotizacion_10:
                fila[6].text = (
                    f'{cotizacion_10["moneda"]} '
                    f'{cotizacion_10["suma_asegurada"]:,.2f}'
                )
                fila[7].text = (
                    f'{cotizacion_10["moneda"]} '
                    f'{cotizacion_10["premio_final"]:,.2f}'
                )
            else:
                fila[6].text = "-"
                fila[7].text = "-"

            for celda in fila:
                for parrafo in celda.paragraphs:
                    for run in parrafo.runs:
                        run.font.size = Pt(7)



    # --------------------------------------------------------
    # GUARDAR
    # --------------------------------------------------------

    buffer = BytesIO()

    documento.save(buffer)

    buffer.seek(0)

    return buffer