from django.shortcuts import render, redirect
from .models import SeguimientoCartasFlow


from django.db.models import (
    Q,
    Case,
    When,
    Value,
    IntegerField,
    CharField,
    Sum,
    Exists,
    OuterRef,
    Subquery,
)

from django.core.paginator import Paginator

from django.db import transaction
from django.utils.dateparse import parse_date
import json
import base64

import logging

logger = logging.getLogger(__name__)

from io import BytesIO
from django.db.models.functions import Coalesce, Cast, Lower

from .models import (
    Lote,
    Empresa,
    SeguimientoCartasFlow,
    CartaPlantilla,
    CartaDefinicion,
    CartaCondicion,
    RegistroLicitacion,
)
import csv
import re
from openpyxl import Workbook
from decimal import Decimal
from datetime import datetime, date
from django.contrib import messages
from django.shortcuts import render, redirect, get_object_or_404
from django.urls import reverse
from .importadores import importar_excel
from django.http import HttpResponse, JsonResponse

from django.views.decorators.http import require_POST, require_GET
from django.views.decorators.clickjacking import xframe_options_sameorigin
from collections import defaultdict
from django.db.models import Q, Count
from .exportar_pdf import (
    construir_pdf,
    obtener_registros_filtrados,
    limpiar_nombre_archivo,
)
from .importadores import (
    importar_excel,
    importar_emails_excel,
)
from .exportar_word import generar_word_mails



# ============================================================
# GRÁFICO DE VENCIMIENTOS DE CONTRATOS
# ============================================================


def grafico_vencimientos(request):

    # --------------------------------------------------------
    # 1. FILTRO INDEPENDIENTE DE EMPRESA
    # --------------------------------------------------------

    empresa_seleccionada = request.GET.get("empresa_grafico", "")
    empresas_filtro = Empresa.objects.all().order_by("nombre")

    registros = (
        RegistroLicitacion.objects
        .filter(fecha_fin_contrato__isnull=False)
        .exclude(numero_oc__isnull=True)
        .exclude(numero_oc="")
        .exclude(numero_proceso__isnull=True)
        .exclude(numero_proceso="")
        .exclude(numero_renglon__isnull=True)
        .exclude(numero_renglon="")
        .exclude(fecha_apertura__isnull=True)
        .select_related(
            "empresa_oferente",
            "empresa_proveedor",
        )
        .order_by("-fecha_fin_contrato", "-id")
    )

    # --------------------------------------------------------
    # 2. CONSERVAR CADA MOVIMIENTO DE VENCIMIENTO
    # --------------------------------------------------------
    # La identificación del movimiento conserva la clave original:
    # PROCESO + RENGLÓN + FECHA DE APERTURA.
    # La búsqueda de competidores, en cambio, se hace solamente por
    # PROCESO + RENGLÓN, aunque la fecha de apertura sea distinta.

    registros_unicos = {}

    for registro in registros:

        clave_movimiento = (
            registro.numero_proceso,
            registro.numero_renglon,
            registro.fecha_apertura,
        )

        if clave_movimiento not in registros_unicos:
            registros_unicos[clave_movimiento] = registro

    # --------------------------------------------------------
    # 3. BUSCAR TODOS LOS PARTICIPANTES POR PROCESO + RENGLÓN
    # --------------------------------------------------------

    procesos = {
        clave[0]
        for clave in registros_unicos.keys()
    }

    claves_validas_competidores = {
        (clave[0], clave[1])
        for clave in registros_unicos.keys()
    }

    todos_los_registros = (
        RegistroLicitacion.objects
        .filter(numero_proceso__in=procesos)
        .exclude(numero_renglon__isnull=True)
        .exclude(numero_renglon="")
        .select_related(
            "empresa_oferente",
            "empresa_proveedor",
        )
    )

    registros_por_clave = {}

    for registro in todos_los_registros:

        clave_competidores = (
            registro.numero_proceso,
            registro.numero_renglon,
        )

        if clave_competidores not in claves_validas_competidores:
            continue

        registros_por_clave.setdefault(clave_competidores, []).append(registro)

    # --------------------------------------------------------
    # 4. AGRUPAR LOS VENCIMIENTOS POR MES
    # --------------------------------------------------------

    vencimientos = defaultdict(list)
    proveedores_por_periodo = defaultdict(set)

    for clave, registro_adjudicado in registros_unicos.items():

        clave_competidores = (clave[0], clave[1])
        participantes = registros_por_clave.get(clave_competidores, [])

        empresas_participantes = {}

        for participante in participantes:

            for empresa in (
                participante.empresa_oferente,
                participante.empresa_proveedor,
            ):
                if empresa:
                    empresas_participantes[empresa.id] = empresa

        # Filtro independiente de empresa:
        # si la empresa seleccionada participó en el proceso/renglón,
        # mostrar siempre a todos los participantes, incluidos competidores.
        empresa_filtro = None
        registro_oc_adjudicado = None

        registros_con_oc = [
            participante
            for participante in participantes
            if (participante.numero_oc or "").strip()
        ]

        # Identificar el registro adjudicado que tiene la OC.
        if registros_con_oc:
            registro_oc_adjudicado = next(
                (
                    participante
                    for participante in registros_con_oc
                    if participante.id == registro_adjudicado.id
                ),
                registros_con_oc[0],
            )

        empresa_adjudicada = None
        if registro_oc_adjudicado:
            empresa_adjudicada = (
                registro_oc_adjudicado.empresa_proveedor
                or registro_oc_adjudicado.empresa_oferente
            )

        if empresa_seleccionada:
            try:
                empresa_filtro = Empresa.objects.get(
                    pk=int(empresa_seleccionada)
                )
            except (ValueError, TypeError, Empresa.DoesNotExist):
                continue

            if empresa_filtro.id not in empresas_participantes:
                continue

        empresas_a_mostrar = empresas_participantes

        fecha = registro_adjudicado.fecha_fin_contrato
        periodo = fecha.strftime("%Y-%m")

        for empresa in empresas_a_mostrar.values():
            proveedores_por_periodo[periodo].add(empresa.id)

        for empresa in sorted(
            empresas_a_mostrar.values(),
            key=lambda e: e.nombre
        ):

            # Mostrar siempre el nombre de la empresa que recibió la OC,
            # nunca "SI". Limitar el texto a 15 caracteres para mantener
            # compacta la columna en la tabla y en el Word.
            adjudicado = "-"
            if empresa_adjudicada and empresa_adjudicada.nombre:
                adjudicado = empresa_adjudicada.nombre[:15]

            vencimientos[periodo].append({
                "comprador": registro_adjudicado.comprador or "",
                "proceso": registro_adjudicado.numero_proceso,
                "renglon": registro_adjudicado.numero_renglon,
                "fecha_fin": fecha.strftime("%d/%m/%Y"),
                "proveedor": empresa.nombre,
                "empresa_id": empresa.id,
                "adjudicado": adjudicado,
                "oc": (
                    registro_oc_adjudicado.numero_oc or ""
                    if registro_oc_adjudicado
                    else ""
                ),
            })

    # --------------------------------------------------------
    # 5. PREPARAR EL SELECTOR DE MESES
    # --------------------------------------------------------

    periodos_disponibles = sorted(
        vencimientos.keys(),
    )

    meses_disponibles = [
        {
            "valor": periodo,
            "etiqueta": datetime.strptime(
                periodo, "%Y-%m"
            ).strftime("%m/%Y"),
        }
        for periodo in periodos_disponibles
    ]

    # --------------------------------------------------------
    # 6. FILTRAR EXCLUSIVAMENTE LOS MESES SELECCIONADOS
    # --------------------------------------------------------

    meses_solicitados = request.GET.getlist("meses")

    # Si todavía no se envió el filtro, mostrar todos los meses.
    # Si se envió, respetar únicamente los meses elegidos.
    if "meses" in request.GET:
        meses_seleccionados = [
            periodo
            for periodo in meses_solicitados
            if periodo in vencimientos
        ]
    else:
        meses_seleccionados = sorted(vencimientos.keys())

    periodos = [
        periodo
        for periodo in sorted(vencimientos.keys())
        if periodo in meses_seleccionados
    ]

    # --------------------------------------------------------
    # 7. DATOS PARA EL GRÁFICO
    # --------------------------------------------------------

    etiquetas = [
        datetime.strptime(
            periodo, "%Y-%m"
        ).strftime("%m/%Y")
        for periodo in periodos
    ]

    cantidades = [
        len(vencimientos[periodo])
        for periodo in periodos
    ]

    detalles = [
        vencimientos[periodo]
        for periodo in periodos
    ]

    cantidades_proveedores = [
        len(proveedores_por_periodo[periodo])
        for periodo in periodos
    ]

    return render(
        request,
        "InfEje/grafico_vencimientos.html",
        {
            "etiquetas": json.dumps(etiquetas),
            "cantidades": json.dumps(cantidades),
            "detalles": json.dumps(
                detalles,
                ensure_ascii=False
            ),
            "cantidades_proveedores": json.dumps(
                cantidades_proveedores
            ),
            "empresas_filtro": empresas_filtro,
            "empresa_seleccionada": empresa_seleccionada,
            "meses_disponibles": meses_disponibles,
            "meses_seleccionados": meses_seleccionados,
        }
    )



@require_POST
def exportar_word_vencimientos_empresa(request):
    try:
        # "todas" genera UN SOLO documento con una sección por empresa.
        if request.POST.get("empresa_id", "").strip().lower() == "todas":
            return _exportar_word_vencimientos_todas_empresas(request)
        return _exportar_word_vencimientos_empresa_individual(request)
    except Exception:
        logger.exception(
            "ERROR AL GENERAR WORD DE VENCIMIENTOS"
        )
        return JsonResponse(
            {
                "ok": False,
                "error": "Error interno al generar el Word. Revisar logs."
            },
            status=500
        )


def _exportar_word_vencimientos_todas_empresas(request):
    """Genera un único informe consolidado de todas las empresas."""
    try:
        periodos = json.loads(request.POST.get("periodos_grafico", "[]"))
        if not isinstance(periodos, list) or not 1 <= len(periodos) <= 3:
            return JsonResponse(
                {
                    "ok": False,
                    "error": (
                        "Para generar el Word de todas las empresas "
                        "podés seleccionar como máximo 3 meses."
                    )
                },
                status=400
            )

        indices = []
        for periodo in periodos:
            mes, anio = map(int, str(periodo).split("/"))
            if mes < 1 or mes > 12 or anio < 1900:
                raise ValueError("Período inválido")
            indices.append(anio * 12 + mes - 1)

        if len(set(indices)) != len(indices):
            raise ValueError("Períodos repetidos")

        # Ordenar cronológicamente los períodos para que el primer mes
        # de la tabla de competidores sea el primero del gráfico.
        request.POST = request.POST.copy()
        request.POST["periodos_grafico"] = json.dumps(
            sorted(
                periodos,
                key=lambda p: (
                    int(str(p).split("/")[1]),
                    int(str(p).split("/")[0])
                )
            )
        )
        return _exportar_word_vencimientos_todas_empresas_consolidado(request)

    except (TypeError, ValueError):
        return JsonResponse(
            {"ok": False, "error": "No se pudieron validar los meses seleccionados."},
            status=400
        )


def _exportar_word_vencimientos_todas_empresas_consolidado(request):


    
    """
    Genera un Word individual para una empresa que aparece
    como proveedor/oferente en el gráfico de vencimientos.
    El gráfico se recibe como imagen desde el navegador.
    """

    # Informe consolidado: no se selecciona ni se carga una empresa individual.
    empresa = None

    imagen_data = request.POST.get("grafico", "")
    if not imagen_data.startswith("data:image/png;base64,"):
        return JsonResponse(
            {"ok": False, "error": "No se recibió la imagen del gráfico."},
            status=400
        )

    try:
        imagen_bytes = base64.b64decode(
            imagen_data.split(",", 1)[1]
        )
    except Exception:
        return JsonResponse(
            {"ok": False, "error": "La imagen del gráfico no es válida."},
            status=400
        )


    # Detalles del gráfico: se usan para reconstruir la tabla de
    # competidores con exactamente los meses y filtros exportados.
    try:
        detalles_grafico = json.loads(
            request.POST.get("detalles_grafico", "[]")
        )
        if not isinstance(detalles_grafico, list):
            detalles_grafico = []
    except (TypeError, ValueError):
        detalles_grafico = []

    # La tabla de competidores incluye solamente movimientos del primer
    # mes (primera barra) del gráfico exportado.
    try:
        periodos_grafico = json.loads(
            request.POST.get("periodos_grafico", "[]")
        )
        primer_periodo_competidores = (
            str(periodos_grafico[0]).strip()
            if isinstance(periodos_grafico, list) and periodos_grafico
            else ""
        )
    except (TypeError, ValueError):
        primer_periodo_competidores = ""

    if primer_periodo_competidores:
        try:
            mes_competidores, anio_competidores = map(
                int, primer_periodo_competidores.split("/")
            )
            periodo_competidores = (mes_competidores, anio_competidores)
        except (TypeError, ValueError):
            periodo_competidores = None

        if periodo_competidores:
            detalles_primer_mes = []
            for registro in detalles_grafico:
                fecha_fin_texto = str(registro.get("fecha_fin", "")).strip()
                if not fecha_fin_texto:
                    continue
                try:
                    fecha_fin = datetime.strptime(
                        fecha_fin_texto, "%d/%m/%Y"
                    )
                except ValueError:
                    continue

                if (
                    fecha_fin.month,
                    fecha_fin.year
                ) == periodo_competidores:
                    detalles_primer_mes.append(registro)

            detalles_grafico = detalles_primer_mes

    etiqueta_competidores = (
        primer_periodo_competidores
        if primer_periodo_competidores
        else "sin período"
    )

    # --------------------------------------------------------
    # DATOS DE LA EMPRESA
    # --------------------------------------------------------
    from docx import Document
    from docx.shared import Inches, Pt
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn

    documento = Document()
    seccion = documento.sections[0]
    seccion.top_margin = Inches(0.45)
    seccion.bottom_margin = Inches(0.45)
    seccion.left_margin = Inches(0.55)
    seccion.right_margin = Inches(0.55)

    estilo = documento.styles["Normal"]
    estilo.font.name = "Arial"
    estilo.font.size = Pt(8)

    # Único título del documento: nombre de la empresa.
    titulo = documento.add_heading("TODAS LAS EMPRESAS", level=1)
    titulo.alignment = WD_ALIGN_PARAGRAPH.LEFT
    titulo.paragraph_format.space_before = Pt(0)
    titulo.paragraph_format.space_after = Pt(8)
    for run in titulo.runs:
        run.font.name = "Arial"
        run.font.size = Pt(15)
        run.bold = True

    def formato_importe_word(valor):
        importe = (
            f"{valor:,.2f}"
            .replace(",", "X")
            .replace(".", ",")
            .replace("X", ".")
        )
        return f"u$s {importe}"

    # --------------------------------------------------------
    # TOTALES CONSOLIDADOS DE TODAS LAS EMPRESAS
    # Se aplican los mismos criterios de totales_por_empresa:
    # - información desde 2026;
    # - procesos/renglones deduplicados por empresa + proceso
    #   + renglón + año, conservando el registro más reciente;
    # - Total licitado: suma todas las ofertas;
    # - Total O/C: deduplica empresa + proceso + renglón + OC.
    # --------------------------------------------------------
    registros_totales = list(
        RegistroLicitacion.objects.filter(
            fecha_apertura__year__gte=2026
        ).select_related(
            "lote", "empresa_oferente", "empresa_proveedor"
        )
    )

    hoy = datetime.now().date()

    def fecha_del_nombre_lote_word(nombre):
        match = re.search(r"(\\d{4}-\\d{2}-\\d{2})", nombre or "")
        if not match:
            return None
        try:
            return datetime.strptime(match.group(1), "%Y-%m-%d").date()
        except ValueError:
            return None

    def peso_registro_word(registro):
        lote = registro.lote
        fecha_archivo = fecha_del_nombre_lote_word(
            lote.nombre_archivo if lote else ""
        )
        fecha_valida = (
            fecha_archivo
            if fecha_archivo and fecha_archivo <= hoy
            else None
        )
        fecha_carga = (
            lote.fecha_carga
            if lote and lote.fecha_carga
            else datetime.min
        )
        return (
            fecha_valida is not None,
            fecha_valida or datetime.min.date(),
            fecha_carga,
            registro.id or 0,
        )

    anios_totales = sorted({
        registro.fecha_apertura.year
        for registro in registros_totales
        if registro.fecha_apertura
    }, reverse=True)

    seleccionados_por_clave = {}
    for registro in registros_totales:
        if not registro.numero_proceso or not registro.numero_renglon:
            continue

        empresa_registro = (
            registro.empresa_oferente or registro.empresa_proveedor
        )
        if not empresa_registro:
            continue

        anio_registro = (
            registro.fecha_apertura.year
            if registro.fecha_apertura else None
        )
        clave = (
            empresa_registro.cuit,
            registro.numero_proceso,
            registro.numero_renglon,
            anio_registro,
        )
        anterior = seleccionados_por_clave.get(clave)
        if (
            anterior is None
            or peso_registro_word(registro) > peso_registro_word(anterior)
        ):
            seleccionados_por_clave[clave] = registro

    metricas_por_anio = {
        anio: {
            "procesos_set": set(),
            "renglones_set": set(),
            "procesos": 0,
            "renglones": 0,
            "licitado": Decimal("0"),
            "oc": Decimal("0"),
        }
        for anio in anios_totales
    }

    for registro in seleccionados_por_clave.values():
        if not registro.fecha_apertura:
            continue
        metrica = metricas_por_anio[registro.fecha_apertura.year]
        empresa_registro = (
            registro.empresa_oferente or registro.empresa_proveedor
        )
        # Se cuentan las participaciones de cada empresa, evitando que
        # una misma empresa/proceso/renglón repetido entre lotes se duplique.
        metrica["procesos_set"].add(
            (empresa_registro.cuit, registro.numero_proceso)
        )
        metrica["renglones_set"].add(
            (
                empresa_registro.cuit,
                registro.numero_proceso,
                registro.numero_renglon,
            )
        )

    for metrica in metricas_por_anio.values():
        metrica["procesos"] = len(metrica["procesos_set"])
        metrica["renglones"] = len(metrica["renglones_set"])
        del metrica["procesos_set"]
        del metrica["renglones_set"]

    # Total licitado: suma todas las ofertas registradas para todas las empresas.
    for registro in registros_totales:
        if (
            registro.empresa_oferente
            and registro.fecha_apertura
            and registro.precio_total_oferta is not None
        ):
            metricas_por_anio[registro.fecha_apertura.year]["licitado"] += (
                registro.precio_total_oferta
            )

    # Total O/C: deduplicar por empresa + proceso + renglón + número de OC.
    ocs_unicas_totales = {}
    for registro in registros_totales:
        if not (
            registro.empresa_proveedor
            and registro.numero_oc
            and registro.numero_proceso
            and registro.numero_renglon
            and registro.fecha_apertura
        ):
            continue

        clave_oc = (
            registro.empresa_proveedor.cuit,
            registro.numero_proceso,
            registro.numero_renglon,
            registro.numero_oc,
        )
        anterior = ocs_unicas_totales.get(clave_oc)
        if (
            anterior is None
            or peso_registro_word(registro) > peso_registro_word(anterior)
        ):
            ocs_unicas_totales[clave_oc] = registro

    for registro in ocs_unicas_totales.values():
        if (
            registro.fecha_apertura
            and registro.precio_total_compra is not None
        ):
            metricas_por_anio[registro.fecha_apertura.year]["oc"] += (
                registro.precio_total_compra
            )

    nombre_empresa_tabla = "TODAS LAS EMPRESAS"
    cuit_empresa_tabla = ""

    # --------------------------------------------------------
    # TABLA DE TOTALES COMO IMAGEN
    # Una fila por año y las métricas en columnas.
    # --------------------------------------------------------
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    from matplotlib.patches import Rectangle

    encabezados_totales = [
        "Año",
        "Procesos\ndistintos",
        "Procesos\nRenglones",
        "Total\nlicitado",
        "Total O/C",
    ]

    # Anchos de columnas: Año, cantidades e importes.
    anchos = [0.85, 1.15, 1.30, 1.55, 1.55]
    ancho_total = sum(anchos)

    # No mostrar años sin actividad: todos sus indicadores están en cero.
    anios_totales_con_datos = [
        anio
        for anio in anios_totales
        if any((
            metricas_por_anio[anio]["procesos"],
            metricas_por_anio[anio]["renglones"],
            metricas_por_anio[anio]["licitado"],
            metricas_por_anio[anio]["oc"],
        ))
    ]

    cantidad_filas = len(anios_totales_con_datos) + 1  # encabezado + años con datos
    alto_fila = 0.34
    alto_figura = max(1.35, cantidad_filas * alto_fila)

    fig, ax = plt.subplots(
        figsize=(8.5, alto_figura),
        dpi=240
    )
    ax.set_xlim(0, ancho_total)
    ax.set_ylim(0, cantidad_filas)
    ax.axis("off")

    gris = "#F1F3F5"
    borde = "#222222"

    def dibujar_celda_totales(
        x, y, ancho, alto, texto="",
        negrita=False, tamano=10.5,
        alinear="center", fondo="white"
    ):
        ax.add_patch(Rectangle(
            (x, y), ancho, alto,
            facecolor=fondo,
            edgecolor=borde,
            linewidth=0.65
        ))

        margen = 0.08
        if alinear == "left":
            tx = x + margen
            ha = "left"
        elif alinear == "right":
            tx = x + ancho - margen
            ha = "right"
        else:
            tx = x + ancho / 2
            ha = "center"

        ax.text(
            tx, y + alto / 2, str(texto),
            ha=ha, va="center",
            fontsize=tamano,
            fontweight="bold" if negrita else "normal",
            color="#111111",
            linespacing=1.10,
            wrap=True
        )

    x_posiciones = [0]
    for ancho in anchos:
        x_posiciones.append(x_posiciones[-1] + ancho)

    # Encabezado.
    y_encabezado = cantidad_filas - 1
    for indice, encabezado in enumerate(encabezados_totales):
        dibujar_celda_totales(
            x_posiciones[indice],
            y_encabezado,
            anchos[indice],
            1,
            encabezado,
            negrita=True,
            tamano=10,
            fondo=gris
        )

    # Una fila por año, de más reciente a más antiguo.
    for indice_fila, anio in enumerate(anios_totales_con_datos):
        y_fila = cantidad_filas - 2 - indice_fila
        metrica = metricas_por_anio[anio]

        valores_fila = [
            str(anio),
            str(metrica["procesos"]),
            str(metrica["renglones"]),
            formato_importe_word(metrica["licitado"]),
            formato_importe_word(metrica["oc"]),
        ]

        for indice_columna, valor in enumerate(valores_fila):
            dibujar_celda_totales(
                x_posiciones[indice_columna],
                y_fila,
                anchos[indice_columna],
                1,
                valor,
                negrita=(indice_columna == 0),
                tamano=10,
                alinear="center" if indice_columna == 0 else "right"
            )

    ax.set_ylim(0, cantidad_filas)
    fig.subplots_adjust(
        left=0.005, right=0.995, top=0.98, bottom=0.02
    )

    imagen_tabla = BytesIO()
    fig.savefig(
        imagen_tabla,
        format="png",
        dpi=220,
        bbox_inches="tight",
        pad_inches=0.015,
        facecolor="white"
    )
    plt.close(fig)
    imagen_tabla.seek(0)

    subtitulo_totales = documento.add_heading(
        "TOTALES Licitados y con Orden Compra.", level=2
    )
    subtitulo_totales.paragraph_format.space_before = Pt(4)
    subtitulo_totales.paragraph_format.space_after = Pt(3)
    for run in subtitulo_totales.runs:
        run.font.name = "Arial"
        run.font.size = Pt(11)
        run.bold = True

    parrafo_tabla = documento.add_paragraph()
    parrafo_tabla.paragraph_format.space_before = Pt(0)
    parrafo_tabla.paragraph_format.space_after = Pt(5)
    parrafo_tabla.alignment = WD_ALIGN_PARAGRAPH.LEFT
    parrafo_tabla.add_run().add_picture(
        imagen_tabla,
        width=Inches(6.85)
    )

    # --------------------------------------------------------
    # GRÁFICO DE VENCIMIENTOS (con los filtros aplicados)
    # --------------------------------------------------------
    parrafo_grafico = documento.add_paragraph()
    parrafo_grafico.paragraph_format.space_before = Pt(8)
    parrafo_grafico.paragraph_format.space_after = Pt(0)
    parrafo_grafico.alignment = WD_ALIGN_PARAGRAPH.CENTER
    subtitulo_grafico = documento.add_heading(
        "VENCIMIENTOS DE CONTRATOS", level=2
    )
    # El texto aclaratorio va debajo, en la misma línea de párrafo,
    # con interlineado simple y sin espacio adicional entre líneas.
    subtitulo_grafico.add_run().add_break()
    aclaracion_grafico = subtitulo_grafico.add_run(
        "(incluye las licitaciones que intervinieron en los PROCESOS/ITEM que están por vencer en el mes)"
    )
    subtitulo_grafico.paragraph_format.space_before = Pt(10)
    subtitulo_grafico.paragraph_format.space_after = Pt(4)
    subtitulo_grafico.paragraph_format.line_spacing = 1.0
    for run in subtitulo_grafico.runs:
        run.font.name = "Arial"
        run.font.size = Pt(11)
        run.bold = True

    parrafo_grafico = documento.add_paragraph()
    parrafo_grafico.paragraph_format.space_before = Pt(0)
    parrafo_grafico.paragraph_format.space_after = Pt(5)
    parrafo_grafico.alignment = WD_ALIGN_PARAGRAPH.LEFT
    parrafo_grafico.add_run().add_picture(
        BytesIO(imagen_bytes),
        width=Inches(5.5)
    )

    # --------------------------------------------------------
    # TABLA DE COMPETIDORES PARA LOS PROCESOS DE ESTA EMPRESA
    # Agrupada por PROCESO + ITEM con celdas combinadas verticalmente.
    # --------------------------------------------------------
    # Reunir los competidores de TODAS las empresas para el primer mes.
    # Se conserva una fila por empresa participante y movimiento.
    competidores_por_movimiento = []
    claves_agregadas = set()

    for registro in detalles_grafico:
        clave_movimiento = (
            str(registro.get("empresa_id", "")),
            str(registro.get("proceso", "")),
            str(registro.get("renglon", "")),
            str(registro.get("fecha_fin", "")),
        )
        if clave_movimiento in claves_agregadas:
            continue
        claves_agregadas.add(clave_movimiento)
        competidores_por_movimiento.append(registro)

    # Orden solicitado:
    # 1) Fecha de vencimiento, 2) Comprador, 3) Proceso, 4) Item.
    # Las fechas se convierten para ordenar cronológicamente y el Item
    # se ordena numéricamente cuando corresponde.
    def clave_orden_competidor(registro):
        fecha_texto = str(registro.get("fecha_fin", "") or "").strip()
        try:
            fecha_orden = datetime.strptime(fecha_texto, "%d/%m/%Y")
        except (TypeError, ValueError):
            fecha_orden = datetime.max

        comprador = str(registro.get("comprador", "") or "").strip().casefold()
        proceso = str(registro.get("proceso", "") or "").strip().casefold()
        item_texto = str(registro.get("renglon", "") or "").strip()
        try:
            item_orden = (0, int(item_texto))
        except ValueError:
            item_orden = (1, item_texto.casefold())

        return fecha_orden, comprador, proceso, item_orden

    competidores_por_movimiento.sort(key=clave_orden_competidor)

    # Cada grupo visual corresponde a una combinación de Fecha,
    # Comprador, Proceso e Item, para que las celdas combinadas
    # respeten exactamente el orden solicitado.
    grupos_competidores = {}
    for registro in competidores_por_movimiento:
        clave_grupo = (
            str(registro.get("fecha_fin", "") or "").strip(),
            str(registro.get("comprador", "") or "").strip(),
            str(registro.get("proceso", "") or "").strip(),
            str(registro.get("renglon", "") or "").strip(),
        )
        grupos_competidores.setdefault(clave_grupo, []).append(registro)

    subtitulo_competidores = documento.add_heading(
        f"COMPETIDORES de {etiqueta_competidores}", level=2
    )
    subtitulo_competidores.paragraph_format.space_before = Pt(8)
    subtitulo_competidores.paragraph_format.space_after = Pt(4)
    for run in subtitulo_competidores.runs:
        run.font.name = "Arial"
        run.font.size = Pt(11)
        run.bold = True

    tabla_competidores = documento.add_table(
        rows=1, cols=6
    )
    tabla_competidores.style = "Table Grid"
    tabla_competidores.alignment = WD_TABLE_ALIGNMENT.LEFT
    tabla_competidores.autofit = False

    # Anchos definitivos de las seis columnas (pulgadas). La tabla usa 7,40 pulgadas en total y no se estira al ancho de página.
    anchos_competidores = [2.05, 1.10, 0.40, 0.85, 1.15, 1.85]

    propiedades_tabla = tabla_competidores._tbl.tblPr

    ancho_total_competidores = sum(anchos_competidores)
    ancho_tabla_xml = propiedades_tabla.find(qn("w:tblW"))
    if ancho_tabla_xml is None:
        ancho_tabla_xml = OxmlElement("w:tblW")
        propiedades_tabla.append(ancho_tabla_xml)
    ancho_tabla_xml.set(
        qn("w:w"),
        str(int(Inches(ancho_total_competidores).twips))
    )
    ancho_tabla_xml.set(qn("w:type"), "dxa")

    justificacion = propiedades_tabla.find(qn("w:jc"))
    if justificacion is None:
        justificacion = OxmlElement("w:jc")
        propiedades_tabla.append(justificacion)
    justificacion.set(qn("w:val"), "left")

    layout = propiedades_tabla.find(qn("w:tblLayout"))
    if layout is None:
        layout = OxmlElement("w:tblLayout")
        propiedades_tabla.append(layout)
    layout.set(qn("w:type"), "fixed")

    for columna, ancho in zip(
        tabla_competidores.columns, anchos_competidores
    ):
        columna.width = Inches(ancho)

    grid = tabla_competidores._tbl.tblGrid
    for grid_col, ancho in zip(grid.gridCol_lst, anchos_competidores):
        grid_col.set(qn("w:w"), str(int(Inches(ancho).twips)))

    def fijar_ancho_celda(celda, ancho):
        celda.width = Inches(ancho)
        tc_pr = celda._tc.get_or_add_tcPr()
        tc_w = tc_pr.find(qn("w:tcW"))
        if tc_w is None:
            tc_w = OxmlElement("w:tcW")
            tc_pr.append(tc_w)
        tc_w.set(qn("w:w"), str(int(Inches(ancho).twips)))
        tc_w.set(qn("w:type"), "dxa")

    titulos_competidores = [
        "Comprador",
        "Proceso",
        "Item",
        "Fecha Vencimiento",
        "Adjudicado",
        "Licitó",
    ]
    for indice, titulo in enumerate(titulos_competidores):
        celda = tabla_competidores.rows[0].cells[indice]
        celda.text = titulo
        fijar_ancho_celda(celda, anchos_competidores[indice])
        celda.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER

    # Creamos una fila por empresa participante. Las primeras cinco
    # columnas se fusionan verticalmente dentro de cada Proceso + Item.
    for clave_grupo, registros_grupo in grupos_competidores.items():
        primera_fila_grupo = len(tabla_competidores.rows)

        for registro in registros_grupo:
            celdas = tabla_competidores.add_row().cells
            valores = [
                registro.get("comprador", ""),
                registro.get("proceso", ""),
                registro.get("renglon", ""),
                registro.get("fecha_fin", ""),
                registro.get("adjudicado", ""),
                (
                    str(registro.get("proveedor", "") or "")[:19] + "..."
                    if len(str(registro.get("proveedor", "") or "")) > 22
                    else str(registro.get("proveedor", "") or "")
                ),
            ]

            for indice, valor in enumerate(valores):
                celdas[indice].text = str(valor or "")
                fijar_ancho_celda(
                    celdas[indice],
                    anchos_competidores[indice]
                )
                celdas[indice].vertical_alignment = (
                    WD_CELL_VERTICAL_ALIGNMENT.CENTER
                )

        ultima_fila_grupo = len(tabla_competidores.rows) - 1

        if ultima_fila_grupo > primera_fila_grupo:
            for indice_columna in range(5):
                celda_superior = tabla_competidores.cell(
                    primera_fila_grupo, indice_columna
                )

                # Al fusionar, python-docx conserva el texto de todas las
                # celdas involucradas. Limpiamos las inferiores para que
                # el dato aparezca una sola vez en la celda combinada.
                for indice_fila in range(
                    primera_fila_grupo + 1,
                    ultima_fila_grupo + 1
                ):
                    tabla_competidores.cell(
                        indice_fila, indice_columna
                    ).text = ""

                celda_inferior = tabla_competidores.cell(
                    ultima_fila_grupo, indice_columna
                )
                celda_superior.merge(celda_inferior)

    for indice_fila, fila in enumerate(tabla_competidores.rows):
        # La altura queda automática: Word calcula una sola línea cuando
        # el nombre entra en el ancho de la celda, sin reservar espacio extra.
        fila.height = None
        fila.height_rule = None

        for celda in fila.cells:
            # Márgenes verticales pequeños y uniformes para evitar que
            # una fila quede visualmente más alta que las demás.
            propiedades_celda = celda._tc.get_or_add_tcPr()
            margenes = propiedades_celda.first_child_found_in("w:tcMar")
            if margenes is None:
                margenes = OxmlElement("w:tcMar")
                propiedades_celda.append(margenes)
            for lado in ("top", "bottom"):
                margen = margenes.find(qn(f"w:{lado}"))
                if margen is None:
                    margen = OxmlElement(f"w:{lado}")
                    margenes.append(margen)
                margen.set(qn("w:w"), "25")
                margen.set(qn("w:type"), "dxa")

            for parrafo in celda.paragraphs:
                parrafo.paragraph_format.space_before = Pt(0)
                parrafo.paragraph_format.space_after = Pt(0)
                parrafo.paragraph_format.line_spacing = 1.0
                for run in parrafo.runs:
                    run.font.name = "Arial"
                    run.font.size = Pt(7)
                    if indice_fila == 0:
                        run.bold = True
            if indice_fila == 0:
                propiedades = celda._tc.get_or_add_tcPr()
                sombreado = OxmlElement("w:shd")
                sombreado.set(qn("w:fill"), "174A7C")
                propiedades.append(sombreado)
                for parrafo in celda.paragraphs:
                    for run in parrafo.runs:
                        run.font.color.rgb = __import__(
                            "docx.shared", fromlist=["RGBColor"]
                        ).RGBColor(255, 255, 255)

    if not competidores_por_movimiento:
        fila_sin_datos = tabla_competidores.add_row().cells
        fila_sin_datos[0].merge(fila_sin_datos[5]).text = (
            "No hay competidores para los procesos incluidos en el gráfico."
        )

    buffer = BytesIO()
    documento.save(buffer)
    buffer.seek(0)

    marca_tiempo = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
    nombre_archivo = f"Vencimientos_Todas_las_Empresas_{marca_tiempo}.docx"

    respuesta = HttpResponse(
        buffer.getvalue(),
        content_type=(
            "application/vnd.openxmlformats-officedocument."
            "wordprocessingml.document"
        )
    )
    respuesta["Content-Disposition"] = (
        f'attachment; filename="{nombre_archivo}"'
    )
    return respuesta



def _exportar_word_vencimientos_empresa_individual(request):


    
    """
    Genera un Word individual para una empresa que aparece
    como proveedor/oferente en el gráfico de vencimientos.
    El gráfico se recibe como imagen desde el navegador.
    """

    try:
        empresa_id = int(request.POST.get("empresa_id", ""))
        empresa = Empresa.objects.get(pk=empresa_id)
    except (ValueError, TypeError, Empresa.DoesNotExist):
        return JsonResponse(
            {"ok": False, "error": "No se encontró la empresa."},
            status=400
        )

    imagen_data = request.POST.get("grafico", "")
    if not imagen_data.startswith("data:image/png;base64,"):
        return JsonResponse(
            {"ok": False, "error": "No se recibió la imagen del gráfico."},
            status=400
        )

    try:
        imagen_bytes = base64.b64decode(
            imagen_data.split(",", 1)[1]
        )
    except Exception:
        return JsonResponse(
            {"ok": False, "error": "La imagen del gráfico no es válida."},
            status=400
        )

    # La tabla de totales usa la empresa elegida en el combo del gráfico.
    empresa_grafico_id = request.POST.get("empresa_grafico", "").strip()
    try:
        empresa_tabla = (
            Empresa.objects.get(pk=int(empresa_grafico_id))
            if empresa_grafico_id
            else empresa
        )
    except (ValueError, TypeError, Empresa.DoesNotExist):
        empresa_tabla = empresa

    # Detalles del gráfico: se usan para reconstruir la tabla de
    # competidores con exactamente los meses y filtros exportados.
    try:
        detalles_grafico = json.loads(
            request.POST.get("detalles_grafico", "[]")
        )
        if not isinstance(detalles_grafico, list):
            detalles_grafico = []
    except (TypeError, ValueError):
        detalles_grafico = []

    # La tabla de competidores incluye solamente movimientos del primer
    # mes (primera barra) del gráfico exportado.
    try:
        periodos_grafico = json.loads(
            request.POST.get("periodos_grafico", "[]")
        )
        primer_periodo_competidores = (
            str(periodos_grafico[0]).strip()
            if isinstance(periodos_grafico, list) and periodos_grafico
            else ""
        )
    except (TypeError, ValueError):
        primer_periodo_competidores = ""

    if primer_periodo_competidores:
        try:
            mes_competidores, anio_competidores = map(
                int, primer_periodo_competidores.split("/")
            )
            periodo_competidores = (mes_competidores, anio_competidores)
        except (TypeError, ValueError):
            periodo_competidores = None

        if periodo_competidores:
            detalles_primer_mes = []
            for registro in detalles_grafico:
                fecha_fin_texto = str(registro.get("fecha_fin", "")).strip()
                if not fecha_fin_texto:
                    continue
                try:
                    fecha_fin = datetime.strptime(
                        fecha_fin_texto, "%d/%m/%Y"
                    )
                except ValueError:
                    continue

                if (
                    fecha_fin.month,
                    fecha_fin.year
                ) == periodo_competidores:
                    detalles_primer_mes.append(registro)

            detalles_grafico = detalles_primer_mes

    etiqueta_competidores = (
        primer_periodo_competidores
        if primer_periodo_competidores
        else "sin período"
    )

    # --------------------------------------------------------
    # DATOS DE LA EMPRESA
    # --------------------------------------------------------
    from docx import Document
    from docx.shared import Inches, Pt
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn

    documento = Document()
    seccion = documento.sections[0]
    seccion.top_margin = Inches(0.45)
    seccion.bottom_margin = Inches(0.45)
    seccion.left_margin = Inches(0.55)
    seccion.right_margin = Inches(0.55)

    estilo = documento.styles["Normal"]
    estilo.font.name = "Arial"
    estilo.font.size = Pt(8)

    # Único título del documento: nombre de la empresa.
    titulo = documento.add_heading(empresa.nombre or "Empresa", level=1)
    titulo.alignment = WD_ALIGN_PARAGRAPH.LEFT
    titulo.paragraph_format.space_before = Pt(0)
    titulo.paragraph_format.space_after = Pt(8)
    for run in titulo.runs:
        run.font.name = "Arial"
        run.font.size = Pt(15)
        run.bold = True

    # --------------------------------------------------------
    # TABLA DE TOTALES POR EMPRESA
    # Reproduce los mismos criterios de totales_por_empresa:
    # - datos desde 2026;
    # - procesos/renglones deduplicados por empresa + proceso
    #   + renglón + año, conservando el registro más reciente;
    # - Total licitado: suma todas las ofertas de la empresa oferente;
    # - Total O/C: deduplica por empresa + proceso + renglón + OC.
    # --------------------------------------------------------
    registros_totales = list(
        RegistroLicitacion.objects.filter(
            Q(cuit_oferente=empresa_tabla.cuit)
            | Q(cuit_proveedor=empresa_tabla.cuit),
            fecha_apertura__year__gte=2026,
        ).select_related(
            "lote", "empresa_oferente", "empresa_proveedor"
        )
    )

    hoy = datetime.now().date()

    def fecha_del_nombre_lote_word(nombre):
        match = re.search(r"(\\d{4}-\\d{2}-\\d{2})", nombre or "")
        if not match:
            return None
        try:
            return datetime.strptime(match.group(1), "%Y-%m-%d").date()
        except ValueError:
            return None

    def peso_registro_word(registro):
        lote = registro.lote
        fecha_archivo = fecha_del_nombre_lote_word(
            lote.nombre_archivo if lote else ""
        )
        fecha_valida = (
            fecha_archivo
            if fecha_archivo and fecha_archivo <= hoy
            else None
        )
        fecha_carga = (
            lote.fecha_carga
            if lote and lote.fecha_carga
            else datetime.min
        )
        return (
            fecha_valida is not None,
            fecha_valida or datetime.min.date(),
            fecha_carga,
            registro.id or 0,
        )

    # Los años se obtienen de los registros reales de la empresa,
    # no de los meses seleccionados para el gráfico ni de campos POST.
    anios_totales = sorted({
        registro.fecha_apertura.year
        for registro in registros_totales
        if registro.fecha_apertura
    }, reverse=True)

    # Contar procesos y renglones con el mismo criterio que la pantalla.
    seleccionados_por_clave = {}

    for registro in registros_totales:
        if not registro.numero_proceso or not registro.numero_renglon:
            continue

        empresa_registro = (
            registro.empresa_oferente or registro.empresa_proveedor
        )
        if not empresa_registro or empresa_registro.cuit != empresa_tabla.cuit:
            continue

        anio_registro = (
            registro.fecha_apertura.year
            if registro.fecha_apertura
            else None
        )
        if anio_registro not in anios_totales:
            continue

        clave = (
            empresa_registro.cuit,
            registro.numero_proceso,
            registro.numero_renglon,
            anio_registro,
        )
        anterior = seleccionados_por_clave.get(clave)

        if (
            anterior is None
            or peso_registro_word(registro) > peso_registro_word(anterior)
        ):
            seleccionados_por_clave[clave] = registro

    metricas_por_anio = {
        anio: {
            "procesos_set": set(),
            "renglones_set": set(),
            "procesos": 0,
            "renglones": 0,
            "licitado": Decimal("0"),
            "oc": Decimal("0"),
        }
        for anio in anios_totales
    }

    for registro in seleccionados_por_clave.values():
        if not registro.fecha_apertura:
            continue
        metrica = metricas_por_anio[registro.fecha_apertura.year]
        metrica["procesos_set"].add(registro.numero_proceso)
        metrica["renglones_set"].add(
            (registro.numero_proceso, registro.numero_renglon)
        )

    for anio, metrica in metricas_por_anio.items():
        metrica["procesos"] = len(metrica["procesos_set"])
        metrica["renglones"] = len(metrica["renglones_set"])
        del metrica["procesos_set"]
        del metrica["renglones_set"]

    # Total licitado: igual que totales_por_empresa, suma todas las ofertas
    # vinculadas a la empresa oferente, sin deduplicar por lote.
    for registro in registros_totales:
        if (
            registro.empresa_oferente
            and registro.empresa_oferente.cuit == empresa_tabla.cuit
            and registro.fecha_apertura
            and registro.precio_total_oferta is not None
        ):
            metricas_por_anio[registro.fecha_apertura.year]["licitado"] += (
                registro.precio_total_oferta
            )

    # Total O/C: misma clave de deduplicación que la pantalla.
    # La clave NO incluye el año, para no sumar dos veces una misma OC.
    ocs_unicas_totales = {}

    for registro in registros_totales:
        if not (
            registro.empresa_proveedor
            and registro.empresa_proveedor.cuit == empresa_tabla.cuit
            and registro.numero_oc
            and registro.numero_proceso
            and registro.numero_renglon
            and registro.fecha_apertura
        ):
            continue

        clave_oc = (
            registro.empresa_proveedor.cuit,
            registro.numero_proceso,
            registro.numero_renglon,
            registro.numero_oc,
        )
        anterior = ocs_unicas_totales.get(clave_oc)

        if (
            anterior is None
            or peso_registro_word(registro) > peso_registro_word(anterior)
        ):
            ocs_unicas_totales[clave_oc] = registro

    for registro in ocs_unicas_totales.values():
        if (
            registro.fecha_apertura
            and registro.precio_total_compra is not None
        ):
            metricas_por_anio[registro.fecha_apertura.year]["oc"] += (
                registro.precio_total_compra
            )

    def formato_importe_word(valor):
        importe = (
            f"{valor:,.2f}"
            .replace(",", "X")
            .replace(".", ",")
            .replace("X", ".")
        )
        return f"u$s {importe}"

    # --------------------------------------------------------
    # TABLA DE TOTALES COMO IMAGEN
    # Una fila por año y las métricas en columnas.
    # --------------------------------------------------------
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    from matplotlib.patches import Rectangle

    nombre_empresa_tabla = (empresa_tabla.nombre or "").strip()
    cuit_empresa_tabla = str(empresa_tabla.cuit or "")

    encabezados_totales = [
        "Año",
        "Procesos\ndistintos",
        "Procesos\nRenglones",
        "Total\nlicitado",
        "Total O/C",
    ]

    # Anchos de columnas: Año, cantidades e importes.
    anchos = [0.85, 1.15, 1.30, 1.55, 1.55]
    ancho_total = sum(anchos)

    # No mostrar años sin actividad: todos sus indicadores están en cero.
    anios_totales_con_datos = [
        anio
        for anio in anios_totales
        if any((
            metricas_por_anio[anio]["procesos"],
            metricas_por_anio[anio]["renglones"],
            metricas_por_anio[anio]["licitado"],
            metricas_por_anio[anio]["oc"],
        ))
    ]

    cantidad_filas = len(anios_totales_con_datos) + 1  # encabezado + años con datos
    alto_fila = 0.34
    alto_figura = max(1.35, cantidad_filas * alto_fila)

    fig, ax = plt.subplots(
        figsize=(8.5, alto_figura),
        dpi=240
    )
    ax.set_xlim(0, ancho_total)
    ax.set_ylim(0, cantidad_filas)
    ax.axis("off")

    gris = "#F1F3F5"
    borde = "#222222"

    def dibujar_celda_totales(
        x, y, ancho, alto, texto="",
        negrita=False, tamano=10.5,
        alinear="center", fondo="white"
    ):
        ax.add_patch(Rectangle(
            (x, y), ancho, alto,
            facecolor=fondo,
            edgecolor=borde,
            linewidth=0.65
        ))

        margen = 0.08
        if alinear == "left":
            tx = x + margen
            ha = "left"
        elif alinear == "right":
            tx = x + ancho - margen
            ha = "right"
        else:
            tx = x + ancho / 2
            ha = "center"

        ax.text(
            tx, y + alto / 2, str(texto),
            ha=ha, va="center",
            fontsize=tamano,
            fontweight="bold" if negrita else "normal",
            color="#111111",
            linespacing=1.10,
            wrap=True
        )

    x_posiciones = [0]
    for ancho in anchos:
        x_posiciones.append(x_posiciones[-1] + ancho)

    # Encabezado.
    y_encabezado = cantidad_filas - 1
    for indice, encabezado in enumerate(encabezados_totales):
        dibujar_celda_totales(
            x_posiciones[indice],
            y_encabezado,
            anchos[indice],
            1,
            encabezado,
            negrita=True,
            tamano=10,
            fondo=gris
        )

    # Una fila por año, de más reciente a más antiguo.
    for indice_fila, anio in enumerate(anios_totales_con_datos):
        y_fila = cantidad_filas - 2 - indice_fila
        metrica = metricas_por_anio[anio]

        valores_fila = [
            str(anio),
            str(metrica["procesos"]),
            str(metrica["renglones"]),
            formato_importe_word(metrica["licitado"]),
            formato_importe_word(metrica["oc"]),
        ]

        for indice_columna, valor in enumerate(valores_fila):
            dibujar_celda_totales(
                x_posiciones[indice_columna],
                y_fila,
                anchos[indice_columna],
                1,
                valor,
                negrita=(indice_columna == 0),
                tamano=10,
                alinear="center" if indice_columna == 0 else "right"
            )

    ax.set_ylim(0, cantidad_filas)
    fig.subplots_adjust(
        left=0.005, right=0.995, top=0.98, bottom=0.02
    )

    imagen_tabla = BytesIO()
    fig.savefig(
        imagen_tabla,
        format="png",
        dpi=220,
        bbox_inches="tight",
        pad_inches=0.015,
        facecolor="white"
    )
    plt.close(fig)
    imagen_tabla.seek(0)

    # El CUIT queda debajo del nombre de la empresa, fuera de la tabla.
    parrafo_cuit = documento.add_paragraph()
    parrafo_cuit.paragraph_format.space_before = Pt(0)
    parrafo_cuit.paragraph_format.space_after = Pt(4)
    run_cuit = parrafo_cuit.add_run(f"CUIT: {cuit_empresa_tabla}")
    run_cuit.font.name = "Arial"
    run_cuit.font.size = Pt(9)

    subtitulo_totales = documento.add_heading(
        "TOTALES Licitados y con Orden Compra.", level=2
    )
    subtitulo_totales.paragraph_format.space_before = Pt(4)
    subtitulo_totales.paragraph_format.space_after = Pt(3)
    for run in subtitulo_totales.runs:
        run.font.name = "Arial"
        run.font.size = Pt(11)
        run.bold = True

    parrafo_tabla = documento.add_paragraph()
    parrafo_tabla.paragraph_format.space_before = Pt(0)
    parrafo_tabla.paragraph_format.space_after = Pt(5)
    parrafo_tabla.alignment = WD_ALIGN_PARAGRAPH.LEFT
    parrafo_tabla.add_run().add_picture(
        imagen_tabla,
        width=Inches(6.85)
    )

    # --------------------------------------------------------
    # GRÁFICO DE VENCIMIENTOS (con los filtros aplicados)
    # --------------------------------------------------------
    parrafo_grafico = documento.add_paragraph()
    parrafo_grafico.paragraph_format.space_before = Pt(8)
    parrafo_grafico.paragraph_format.space_after = Pt(0)
    parrafo_grafico.alignment = WD_ALIGN_PARAGRAPH.CENTER
    subtitulo_grafico = documento.add_heading(
        "VENCIMIENTOS DE CONTRATOS", level=2
    )
    # El texto aclaratorio va debajo, en la misma línea de párrafo,
    # con interlineado simple y sin espacio adicional entre líneas.
    subtitulo_grafico.add_run().add_break()
    aclaracion_grafico = subtitulo_grafico.add_run(
        "(incluye las licitaciones que intervinieron en los PROCESOS/ITEM que están por vencer en el mes)"
    )
    subtitulo_grafico.paragraph_format.space_before = Pt(10)
    subtitulo_grafico.paragraph_format.space_after = Pt(4)
    subtitulo_grafico.paragraph_format.line_spacing = 1.0
    for run in subtitulo_grafico.runs:
        run.font.name = "Arial"
        run.font.size = Pt(11)
        run.bold = True

    parrafo_grafico = documento.add_paragraph()
    parrafo_grafico.paragraph_format.space_before = Pt(0)
    parrafo_grafico.paragraph_format.space_after = Pt(5)
    parrafo_grafico.alignment = WD_ALIGN_PARAGRAPH.LEFT
    parrafo_grafico.add_run().add_picture(
        BytesIO(imagen_bytes),
        width=Inches(5.5)
    )

    # --------------------------------------------------------
    # TABLA DE COMPETIDORES PARA LOS PROCESOS DE ESTA EMPRESA
    # Agrupada por PROCESO + ITEM con celdas combinadas verticalmente.
    # --------------------------------------------------------
    claves_empresa = {
        (
            str(registro.get("proceso", "")),
            str(registro.get("renglon", "")),
            str(registro.get("fecha_fin", "")),
        )
        for registro in detalles_grafico
        if str(registro.get("empresa_id", "")) == str(empresa.id)
    }

    # Primero reunimos los registros de cada movimiento de la empresa.
    # La fecha_fin identifica el movimiento que se está incluyendo; luego
    # las filas se agrupan visualmente por Proceso + Item.
    competidores_por_movimiento = []
    claves_agregadas = set()

    for registro in detalles_grafico:
        clave_movimiento = (
            str(registro.get("proceso", "")),
            str(registro.get("renglon", "")),
            str(registro.get("fecha_fin", "")),
        )
        if clave_movimiento not in claves_empresa:
            continue

        clave_fila = (
            str(registro.get("empresa_id", "")),
            *clave_movimiento,
        )
        if clave_fila in claves_agregadas:
            continue

        claves_agregadas.add(clave_fila)
        competidores_por_movimiento.append(registro)

    # Orden solicitado:
    # 1) Fecha de vencimiento, 2) Comprador, 3) Proceso, 4) Item.
    # Las fechas se convierten para ordenar cronológicamente y el Item
    # se ordena numéricamente cuando corresponde.
    def clave_orden_competidor(registro):
        fecha_texto = str(registro.get("fecha_fin", "") or "").strip()
        try:
            fecha_orden = datetime.strptime(fecha_texto, "%d/%m/%Y")
        except (TypeError, ValueError):
            fecha_orden = datetime.max

        comprador = str(registro.get("comprador", "") or "").strip().casefold()
        proceso = str(registro.get("proceso", "") or "").strip().casefold()
        item_texto = str(registro.get("renglon", "") or "").strip()
        try:
            item_orden = (0, int(item_texto))
        except ValueError:
            item_orden = (1, item_texto.casefold())

        return fecha_orden, comprador, proceso, item_orden

    competidores_por_movimiento.sort(key=clave_orden_competidor)

    # Cada grupo visual corresponde a una combinación de Fecha,
    # Comprador, Proceso e Item, para que las celdas combinadas
    # respeten exactamente el orden solicitado.
    grupos_competidores = {}
    for registro in competidores_por_movimiento:
        clave_grupo = (
            str(registro.get("fecha_fin", "") or "").strip(),
            str(registro.get("comprador", "") or "").strip(),
            str(registro.get("proceso", "") or "").strip(),
            str(registro.get("renglon", "") or "").strip(),
        )
        grupos_competidores.setdefault(clave_grupo, []).append(registro)

    subtitulo_competidores = documento.add_heading(
        f"COMPETIDORES de {etiqueta_competidores}", level=2
    )
    subtitulo_competidores.paragraph_format.space_before = Pt(8)
    subtitulo_competidores.paragraph_format.space_after = Pt(4)
    for run in subtitulo_competidores.runs:
        run.font.name = "Arial"
        run.font.size = Pt(11)
        run.bold = True

    tabla_competidores = documento.add_table(
        rows=1, cols=6
    )
    tabla_competidores.style = "Table Grid"
    tabla_competidores.alignment = WD_TABLE_ALIGNMENT.LEFT
    tabla_competidores.autofit = False

    # Anchos definitivos de las seis columnas (pulgadas). La tabla usa 7,40 pulgadas en total y no se estira al ancho de página.
    anchos_competidores = [2.05, 1.10, 0.40, 0.85, 1.15, 1.85]

    propiedades_tabla = tabla_competidores._tbl.tblPr

    ancho_total_competidores = sum(anchos_competidores)
    ancho_tabla_xml = propiedades_tabla.find(qn("w:tblW"))
    if ancho_tabla_xml is None:
        ancho_tabla_xml = OxmlElement("w:tblW")
        propiedades_tabla.append(ancho_tabla_xml)
    ancho_tabla_xml.set(
        qn("w:w"),
        str(int(Inches(ancho_total_competidores).twips))
    )
    ancho_tabla_xml.set(qn("w:type"), "dxa")

    justificacion = propiedades_tabla.find(qn("w:jc"))
    if justificacion is None:
        justificacion = OxmlElement("w:jc")
        propiedades_tabla.append(justificacion)
    justificacion.set(qn("w:val"), "left")

    layout = propiedades_tabla.find(qn("w:tblLayout"))
    if layout is None:
        layout = OxmlElement("w:tblLayout")
        propiedades_tabla.append(layout)
    layout.set(qn("w:type"), "fixed")

    for columna, ancho in zip(
        tabla_competidores.columns, anchos_competidores
    ):
        columna.width = Inches(ancho)

    grid = tabla_competidores._tbl.tblGrid
    for grid_col, ancho in zip(grid.gridCol_lst, anchos_competidores):
        grid_col.set(qn("w:w"), str(int(Inches(ancho).twips)))

    def fijar_ancho_celda(celda, ancho):
        celda.width = Inches(ancho)
        tc_pr = celda._tc.get_or_add_tcPr()
        tc_w = tc_pr.find(qn("w:tcW"))
        if tc_w is None:
            tc_w = OxmlElement("w:tcW")
            tc_pr.append(tc_w)
        tc_w.set(qn("w:w"), str(int(Inches(ancho).twips)))
        tc_w.set(qn("w:type"), "dxa")

    titulos_competidores = [
        "Comprador",
        "Proceso",
        "Item",
        "Fecha Vencimiento",
        "Adjudicado",
        "Licitó",
    ]
    for indice, titulo in enumerate(titulos_competidores):
        celda = tabla_competidores.rows[0].cells[indice]
        celda.text = titulo
        fijar_ancho_celda(celda, anchos_competidores[indice])
        celda.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER

    # Creamos una fila por empresa participante. Las primeras cinco
    # columnas se fusionan verticalmente dentro de cada Proceso + Item.
    for clave_grupo, registros_grupo in grupos_competidores.items():
        primera_fila_grupo = len(tabla_competidores.rows)

        for registro in registros_grupo:
            celdas = tabla_competidores.add_row().cells
            valores = [
                registro.get("comprador", ""),
                registro.get("proceso", ""),
                registro.get("renglon", ""),
                registro.get("fecha_fin", ""),
                registro.get("adjudicado", ""),
                (
                    str(registro.get("proveedor", "") or "")[:19] + "..."
                    if len(str(registro.get("proveedor", "") or "")) > 22
                    else str(registro.get("proveedor", "") or "")
                ),
            ]

            for indice, valor in enumerate(valores):
                celdas[indice].text = str(valor or "")
                fijar_ancho_celda(
                    celdas[indice],
                    anchos_competidores[indice]
                )
                celdas[indice].vertical_alignment = (
                    WD_CELL_VERTICAL_ALIGNMENT.CENTER
                )

        ultima_fila_grupo = len(tabla_competidores.rows) - 1

        if ultima_fila_grupo > primera_fila_grupo:
            for indice_columna in range(5):
                celda_superior = tabla_competidores.cell(
                    primera_fila_grupo, indice_columna
                )

                # Al fusionar, python-docx conserva el texto de todas las
                # celdas involucradas. Limpiamos las inferiores para que
                # el dato aparezca una sola vez en la celda combinada.
                for indice_fila in range(
                    primera_fila_grupo + 1,
                    ultima_fila_grupo + 1
                ):
                    tabla_competidores.cell(
                        indice_fila, indice_columna
                    ).text = ""

                celda_inferior = tabla_competidores.cell(
                    ultima_fila_grupo, indice_columna
                )
                celda_superior.merge(celda_inferior)

    for indice_fila, fila in enumerate(tabla_competidores.rows):
        # La altura queda automática: Word calcula una sola línea cuando
        # el nombre entra en el ancho de la celda, sin reservar espacio extra.
        fila.height = None
        fila.height_rule = None

        for celda in fila.cells:
            # Márgenes verticales pequeños y uniformes para evitar que
            # una fila quede visualmente más alta que las demás.
            propiedades_celda = celda._tc.get_or_add_tcPr()
            margenes = propiedades_celda.first_child_found_in("w:tcMar")
            if margenes is None:
                margenes = OxmlElement("w:tcMar")
                propiedades_celda.append(margenes)
            for lado in ("top", "bottom"):
                margen = margenes.find(qn(f"w:{lado}"))
                if margen is None:
                    margen = OxmlElement(f"w:{lado}")
                    margenes.append(margen)
                margen.set(qn("w:w"), "25")
                margen.set(qn("w:type"), "dxa")

            for parrafo in celda.paragraphs:
                parrafo.paragraph_format.space_before = Pt(0)
                parrafo.paragraph_format.space_after = Pt(0)
                parrafo.paragraph_format.line_spacing = 1.0
                for run in parrafo.runs:
                    run.font.name = "Arial"
                    run.font.size = Pt(7)
                    if indice_fila == 0:
                        run.bold = True
            if indice_fila == 0:
                propiedades = celda._tc.get_or_add_tcPr()
                sombreado = OxmlElement("w:shd")
                sombreado.set(qn("w:fill"), "174A7C")
                propiedades.append(sombreado)
                for parrafo in celda.paragraphs:
                    for run in parrafo.runs:
                        run.font.color.rgb = __import__(
                            "docx.shared", fromlist=["RGBColor"]
                        ).RGBColor(255, 255, 255)

    if not competidores_por_movimiento:
        fila_sin_datos = tabla_competidores.add_row().cells
        fila_sin_datos[0].merge(fila_sin_datos[5]).text = (
            "No hay competidores para los procesos incluidos en el gráfico."
        )

    buffer = BytesIO()
    documento.save(buffer)
    buffer.seek(0)

    nombre = re.sub(
        r'[\\/:*?"<>|]+',
        "_",
        empresa.nombre or f"Empresa_{empresa.id}"
    ).strip(" ._")
    marca_tiempo = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
    nombre_archivo = f"{nombre}_{marca_tiempo}.docx"

    respuesta = HttpResponse(
        buffer.getvalue(),
        content_type=(
            "application/vnd.openxmlformats-officedocument."
            "wordprocessingml.document"
        )
    )
    respuesta["Content-Disposition"] = (
        f'attachment; filename="{nombre_archivo}"'
    )
    return respuesta


def consultar(request):

    # ========================================================
    # DATOS PARA LOS FILTROS
    # ========================================================

    lotes = (
        Lote.objects
        .all()
        .order_by("-fecha_carga")
    )

    # Las empresas salen EXCLUSIVAMENTE de la tabla Empresa.
    # Como el CUIT es unique=True, no hay empresas duplicadas.
    empresas = (
        Empresa.objects
        .all()
        .annotate(
            nombre_orden=Lower("nombre")
        )
        .order_by("nombre_orden")
    )

    archivos_iniciales = (
        Empresa.objects
        .exclude(archivo_inicial__isnull=True)
        .exclude(archivo_inicial="")
        .values_list("archivo_inicial", flat=True)
        .distinct()
        .order_by("-archivo_inicial")
    )

    estados = (
        RegistroLicitacion.objects
        .exclude(estado__isnull=True)
        .exclude(estado="")
        .values_list("estado", flat=True)
        .distinct()
        .order_by("estado")
    )

    # ========================================================
    # CONSULTA BASE
    # ========================================================

    registros = RegistroLicitacion.objects.all()

    # ========================================================
    # FILTRO POR FECHA DE FIN DEL CONTRATO
    #
    # 1. Buscar movimientos con OC dentro del período.
    # 2. Buscar movimientos SIN OC de los mismos
    #    procesos + renglones.
    # 3. Unir ambos conjuntos.
    # ========================================================

    fecha_fin_desde = parse_date(
        request.GET.get("fecha_fin_desde", "")
    )

    fecha_fin_hasta = parse_date(
        request.GET.get("fecha_fin_hasta", "")
    )

    modo_busqueda_fecha = request.GET.get("modo_busqueda_fecha") == "1"

    if modo_busqueda_fecha or fecha_fin_desde or fecha_fin_hasta:
        # ----------------------------------------------------
        # 1. MOVIMIENTOS CON OC DENTRO DEL PERÍODO
        # ----------------------------------------------------

        ocs_en_periodo = (
            RegistroLicitacion.objects
            .exclude(
                Q(numero_oc__isnull=True) |
                Q(numero_oc="")
            )
            .exclude(
                Q(numero_proceso__isnull=True) |
                Q(numero_proceso="")
            )
            .exclude(
                Q(numero_renglon__isnull=True) |
                Q(numero_renglon="")
            )
            .filter(
                fecha_fin_contrato__isnull=False
            )
        )

        if fecha_fin_desde:
            ocs_en_periodo = ocs_en_periodo.filter(
                fecha_fin_contrato__gte=fecha_fin_desde
            )

        if fecha_fin_hasta:
            ocs_en_periodo = ocs_en_periodo.filter(
                fecha_fin_contrato__lte=fecha_fin_hasta
            )

        # ----------------------------------------------------
        # 2. MOVIMIENTOS SIN OC DE LOS MISMOS PROCESOS
        #    Y RENGLONES
        # ----------------------------------------------------

        ocs_coincidentes = (
            ocs_en_periodo
            .filter(
                numero_proceso=OuterRef("numero_proceso"),
                numero_renglon=OuterRef("numero_renglon"),
            )
        )

        movimientos_sin_oc = (
            RegistroLicitacion.objects
            .filter(
                Q(numero_oc__isnull=True) |
                Q(numero_oc="")
            )
            .exclude(
                Q(numero_proceso__isnull=True) |
                Q(numero_proceso="")
            )
            .exclude(
                Q(numero_renglon__isnull=True) |
                Q(numero_renglon="")
            )
            .annotate(
                tiene_oc_en_periodo=Exists(ocs_coincidentes)
            )
            .filter(
                tiene_oc_en_periodo=True
            )
        )

        # ----------------------------------------------------
        # 3. UNIR LOS DOS CONJUNTOS
        # ----------------------------------------------------

        registros = registros.filter(
            Q(
                id__in=Subquery(
                    ocs_en_periodo.values("id")
                )
            )
            |
            Q(
                id__in=Subquery(
                    movimientos_sin_oc.values("id")
                )
            )
        )


        # ----------------------------------------------------
        # FILTROS EXCLUSIVOS DE PROCESOS A VENCER
        # ----------------------------------------------------

        empresa_vencimiento_id = request.GET.get(
            "empresa_vencimiento"
        )

        empresa_vencimiento_seleccionada = None



        lineas_competidores = request.GET.get(
            "lineas_competidores",
            "no"
        )

        if empresa_vencimiento_id:
            try:
                empresa_vencimiento_seleccionada = (
                    Empresa.objects.get(
                        id=int(empresa_vencimiento_id)
                    )
                )

                # Movimientos de la empresa seleccionada
                # dentro del período de vencimiento.
                registros_empresa = (
                    registros
                    .filter(
                        Q(
                            cuit_oferente=empresa_vencimiento_seleccionada.cuit
                        )
                        |
                        Q(
                            cuit_proveedor=empresa_vencimiento_seleccionada.cuit
                        )
                    )
                    .exclude(
                        Q(numero_proceso__isnull=True) |
                        Q(numero_proceso="")
                    )
                    .exclude(
                        Q(numero_renglon__isnull=True) |
                        Q(numero_renglon="")
                    )
                )

                if lineas_competidores == "si":

                    # Buscar movimientos de otras empresas
                    # que coincidan en proceso y renglón.
                    combinaciones_empresa = (
                        registros_empresa
                        .filter(
                            numero_proceso=OuterRef("numero_proceso"),
                            numero_renglon=OuterRef("numero_renglon"),
                        )
                    )

                    registros = (
                        RegistroLicitacion.objects
                        .annotate(
                            coincide_proceso_renglon=Exists(
                                combinaciones_empresa
                            )
                        )
                        .filter(
                            coincide_proceso_renglon=True
                        )
                    )

                else:
                    # NO: mostrar solamente la empresa seleccionada.
                    registros = registros_empresa

            except (
                ValueError,
                TypeError,
                Empresa.DoesNotExist,
            ):
                empresa_vencimiento_seleccionada = None

        numero_proceso_vencimiento = request.GET.get(
            "numero_proceso_vencimiento",
            ""
        ).strip()

        if numero_proceso_vencimiento:
            registros = registros.filter(
                numero_proceso__icontains=
                numero_proceso_vencimiento
            )


        # ----------------------------------------------------
        # MODO EXCLUSIVO DE BÚSQUEDA POR FECHA DE FIN
        # No ejecutar filtros normales, competidores ni totales.
        # ----------------------------------------------------

        registros = (
            registros
            .select_related(
                "lote",
                "empresa_oferente",
                "empresa_proveedor",
            )
            .order_by(
                "numero_proceso",
                "numero_renglon",
                "id",
            )
        )


        # ----------------------------------------------------
        # TOTALES DE LA BÚSQUEDA POR FECHA
        # Misma lógica de Totales por Empresa
        # ----------------------------------------------------

        registros_totales_fecha = list(
            registros.select_related(
                "lote",
                "empresa_oferente",
                "empresa_proveedor",
            )
        )

        hoy = datetime.now().date()

        def fecha_del_nombre_lote_fecha(nombre):
            match = re.search(
                r"(\d{4}-\d{2}-\d{2})",
                nombre or ""
            )

            if not match:
                return None

            try:
                return datetime.strptime(
                    match.group(1),
                    "%Y-%m-%d"
                ).date()
            except ValueError:
                return None

        def peso_registro_fecha(registro):

            lote = registro.lote

            fecha_archivo = fecha_del_nombre_lote_fecha(
                lote.nombre_archivo if lote else ""
            )

            fecha_valida = (
                fecha_archivo
                if fecha_archivo and fecha_archivo <= hoy
                else None
            )

            fecha_carga = (
                lote.fecha_carga
                if lote and lote.fecha_carga
                else datetime.min
            )

            return (
                fecha_valida is not None,
                fecha_valida or datetime.min.date(),
                fecha_carga,
                registro.id,
            )

        # ----------------------------------------------------
        # 1. TOTAL LICITADO
        # Una oferta por empresa + proceso + renglón
        # ----------------------------------------------------

        ofertas_seleccionadas = {}

        for registro in registros_totales_fecha:

            if not registro.numero_proceso or not registro.numero_renglon:
                continue

            empresa = registro.empresa_oferente

            if not empresa:
                continue

            clave = (
                empresa.cuit,
                registro.numero_proceso,
                registro.numero_renglon,
            )

            anterior = ofertas_seleccionadas.get(clave)

            if (
                anterior is None
                or peso_registro_fecha(registro)
                > peso_registro_fecha(anterior)
            ):
                ofertas_seleccionadas[clave] = registro

        total_ofertas_resultados = sum(
            (
                registro.precio_total_oferta or Decimal("0")
                for registro in ofertas_seleccionadas.values()
            ),
            Decimal("0")
        )

        # ----------------------------------------------------
        # 2. TOTAL O/C
        # Una misma OC no se suma dos veces
        # ----------------------------------------------------

        ocs_seleccionadas = {}

        for registro in registros_totales_fecha:

            if (
                not registro.numero_oc
                or not registro.numero_proceso
                or not registro.numero_renglon
            ):
                continue

            empresa = (
                registro.empresa_proveedor
                or registro.empresa_oferente
            )

            if not empresa:
                continue

            clave_oc = (
                empresa.cuit,
                registro.numero_proceso,
                registro.numero_renglon,
                registro.numero_oc,
            )

            anterior = ocs_seleccionadas.get(clave_oc)

            if (
                anterior is None
                or peso_registro_fecha(registro)
                > peso_registro_fecha(anterior)
            ):
                ocs_seleccionadas[clave_oc] = registro

        total_oc_resultados = sum(
            (
                registro.precio_total_compra or Decimal("0")
                for registro in ocs_seleccionadas.values()
            ),
            Decimal("0")
        )



        # ----------------------------------------------------
        # 3. AGRUPAR RESULTADOS POR EMPRESA + PROCESO + RENGLÓN
        #    Sumar las O/C distintas de cada combinación.
        # ----------------------------------------------------

        grupos_resultados = {}

        for registro in registros_totales_fecha:

            if not registro.numero_proceso or not registro.numero_renglon:
                continue

            empresa = (
                registro.empresa_proveedor
                or registro.empresa_oferente
            )

            if not empresa:
                clave = (
                    "SIN_EMPRESA",
                    registro.id,
                )
            else:
                clave = (
                    empresa.cuit,
                    registro.numero_proceso,
                    registro.numero_renglon,
                )

            if clave not in grupos_resultados:
                grupos_resultados[clave] = {
                    "empresa": empresa,
                    "registro": registro,
                    "peso": peso_registro_fecha(registro),
                    "ocs": {},
                }

            grupo = grupos_resultados[clave]

            # Preferir como fila representativa una que tenga O/C.
            # Si ambas tienen O/C o ambas no tienen, elegir la más reciente.
            peso_actual = (
                bool(registro.numero_oc),
                peso_registro_fecha(registro),
            )

            peso_anterior = (
                bool(grupo["registro"].numero_oc),
                grupo["peso"],
            )

            if peso_actual > peso_anterior:
                grupo["registro"] = registro
                grupo["peso"] = peso_registro_fecha(registro)

            # Guardar cada O/C una sola vez dentro del grupo.
            if registro.numero_oc:
                clave_oc = registro.numero_oc

                anterior = grupo["ocs"].get(clave_oc)

                if (
                    anterior is None
                    or peso_registro_fecha(registro)
                    > peso_registro_fecha(anterior)
                ):
                    grupo["ocs"][clave_oc] = registro

        registros_agrupados = []

        for grupo in grupos_resultados.values():

            registro = grupo["registro"]
            ocs = grupo["ocs"]

            # Sumar los importes de las O/C distintas.
            total_compra_grupo = sum(
                (
                    oc.precio_total_compra or Decimal("0")
                    for oc in ocs.values()
                ),
                Decimal("0"),
            )

            # Datos adicionales para mostrar en la tabla.
            registro.precio_total_compra_agrupado = total_compra_grupo
            registro.empresa_agrupada = grupo["empresa"]
            registro.ordenes_compra_agrupadas = " / ".join(
                sorted(ocs.keys())
            )

            registro.cantidad_ocs_agrupadas = len(ocs)

            registros_agrupados.append(registro)

        # Contar empresas únicas (proveedor o, si falta, oferente).
        cantidad_proveedores = len({
            grupo["empresa"].id
            for grupo in grupos_resultados.values()
            if grupo["empresa"]
        })

        # ----------------------------------------------------
        # 4. PAGINACIÓN SOBRE LOS REGISTROS AGRUPADOS
        # ----------------------------------------------------

        paginador = Paginator(registros_agrupados, 200)

        pagina_actual = paginador.get_page(
            request.GET.get("page")
        )

        registros_pagina = pagina_actual.object_list
        total_registros = paginador.count




        # ========================================================
        # COMPETIDORES POR PROCESO + RENGLÓN
        # Para la búsqueda por vencimiento.
        # Buscar en TODOS los lotes.
        # ========================================================

        competidores_por_clave = {}

        claves_consulta = {
            (
                registro.numero_proceso,
                registro.numero_renglon,
            )
            for registro in registros_pagina
            if registro.numero_proceso and registro.numero_renglon
        }

        if claves_consulta:

            registros_competidores = (
                RegistroLicitacion.objects
                .filter(
                    numero_proceso__in=[
                        clave[0] for clave in claves_consulta
                    ],
                    numero_renglon__in=[
                        clave[1] for clave in claves_consulta
                    ],
                )
                .select_related(
                    "empresa_oferente",
                    "empresa_proveedor",
                )
            )

            for otro in registros_competidores:

                clave = (
                    otro.numero_proceso,
                    otro.numero_renglon,
                )

                if clave not in claves_consulta:
                    continue

                empresa = (
                    otro.empresa_oferente
                    or otro.empresa_proveedor
                )

                if not empresa:
                    continue

                if empresa.tipo_destinatario == "empresa":
                    nombre_competidor = (
                        empresa.nombre_pila
                        or empresa.nombre
                        or ""
                    )
                else:
                    nombre_competidor = empresa.nombre or ""

                if clave not in competidores_por_clave:
                    competidores_por_clave[clave] = {}

                competidores_por_clave[clave][
                    empresa.cuit
                ] = nombre_competidor


        # ========================================================
        # ASIGNAR COMPETIDORES A LOS REGISTROS VISIBLES
        # ========================================================

        for registro in registros_pagina:

            clave = (
                registro.numero_proceso,
                registro.numero_renglon,
            )

            empresas_competidoras = competidores_por_clave.get(
                clave,
                {}
            )

            cuit_actual = None

            if registro.empresa_oferente:
                cuit_actual = registro.empresa_oferente.cuit

            elif registro.empresa_proveedor:
                cuit_actual = registro.empresa_proveedor.cuit

            nombres = [
                nombre
                for cuit, nombre in empresas_competidoras.items()
                if cuit != cuit_actual
            ]

            registro.competidores = " ; ".join(
                sorted(
                    (nombre for nombre in nombres if nombre),
                    key=str.lower
                )
            )



        parametros = request.GET.copy()
        parametros.pop("page", None)
        parametros.pop("cargar_bloque", None)
        query_string = parametros.urlencode()

        contexto = {
            "lotes": lotes,
            "empresas": empresas,
            "archivos_iniciales": archivos_iniciales,
            "archivos_iniciales_seleccionados": [],
            "todas_archivos": True,
            "estados": estados,
            "registros": registros_pagina,
            "pagina_actual": pagina_actual,
            "total_registros": total_registros,
            "query_string": query_string,
            "lotes_seleccionados": [],
            "empresa_seleccionada": None,
            "estado_seleccionado": "",
            "oc_seleccionado": "",
            "proceso_seleccionado": "",
            "mostrar_adjudicados": False,
            "ids_adjudicados_otra_empresa": [],
            "totales_empresas": [],
            "total_procesos_distintos": 0,
            "total_procesos_renglones": 0,
            "total_ofertas": Decimal("0"),
            "total_oc": Decimal("0"),
            "anios_totales": [],


            "total_ofertas_resultados": total_ofertas_resultados,
            "total_oc_resultados": total_oc_resultados,
            "cantidad_proveedores": cantidad_proveedores,

            "fecha_fin_desde": request.GET.get("fecha_fin_desde", ""),
            "fecha_fin_hasta": request.GET.get("fecha_fin_hasta", ""),
            "modo_busqueda_fecha": True,


            "empresa_vencimiento_seleccionada": empresa_vencimiento_seleccionada,
            "empresa_vencimiento_id": empresa_vencimiento_id,
            "lineas_competidores": lineas_competidores,
            "numero_proceso_vencimiento": numero_proceso_vencimiento,

        }

        if (
            request.headers.get("x-requested-with") == "XMLHttpRequest"
            and request.GET.get("cargar_bloque") == "1"
        ):
            return render(
                request,
                "InfEje/partials/filas_resultados.html",
                contexto,
            )

        return render(
            request,
            "InfEje/consultar.html",
            contexto,
        )

    archivos_iniciales_seleccionados = request.GET.getlist(
        "archivo_inicial"
    )

    todas_archivos = (
        request.GET.get("todas_archivos", "1") == "1"
    )

    # ========================================================
    # FILTRO POR LOTE
    # ========================================================

    lotes_seleccionados = request.GET.getlist("lote")

    if lotes_seleccionados:
        registros = registros.filter(
            lote_id__in=lotes_seleccionados
        )

    # ========================================================
    # FILTRO POR archivos_iniciales_seleccionados
    # ========================================================

    if not todas_archivos:
        if archivos_iniciales_seleccionados:
            registros = registros.filter(
                Q(
                    empresa_oferente__archivo_inicial__in=
                    archivos_iniciales_seleccionados
                )
                |
                Q(
                    empresa_proveedor__archivo_inicial__in=
                    archivos_iniciales_seleccionados
                )
            )
        else:
            registros = registros.none()


    # ========================================================
    # FILTRO POR EMPRESA
    #
    # El usuario selecciona una Empresa.
    # Obtenemos su CUIT.
    #
    # Luego buscamos SOLAMENTE por CUIT:
    #
    # cuit_oferente
    #       O
    # cuit_proveedor
    # ========================================================

    empresa_id = request.GET.get("empresa")

    empresa_seleccionada = None

    if empresa_id:

        try:

            empresa_seleccionada = Empresa.objects.get(
                id=int(empresa_id)
            )

            cuit = empresa_seleccionada.cuit

            registros = registros.filter(
                Q(cuit_oferente=cuit)
                |
                Q(cuit_proveedor=cuit)
            )

        except (
            ValueError,
            TypeError,
            Empresa.DoesNotExist,
        ):

            empresa_seleccionada = None



    # ========================================================
    # FILTRO POR ESTADO
    #
    # Recordar:
    # Estado puede no existir en algunos Excel.
    # Por eso NO se utiliza para determinar si existe
    # una contratación.
    # ========================================================

    estado = request.GET.get("estado")

    if estado:

        registros = registros.filter(
            estado=estado
        )




    # Guardar la consulta para Totales antes de aplicar
    # el filtro exclusivo de Orden de Compra.
    registros_para_totales = registros


    # ========================================================
    # FILTRO POR ORDEN DE COMPRA
    # ========================================================

    oc = request.GET.get("oc", "")

    if oc == "si":

        registros = registros.exclude(
            Q(numero_oc__isnull=True) |
            Q(numero_oc="")
        )

    elif oc == "no":

        registros = registros.filter(
            Q(numero_oc__isnull=True) |
            Q(numero_oc="")
        )

    elif oc:

        # Cuando el filtro trae una OC concreta (por ejemplo,
        # seleccionada mediante doble clic), buscar esa OC exacta.
        registros = registros.filter(
            numero_oc=oc
        )

    # ========================================================
    # FILTRO POR NÚMERO DE PROCESO
    # ========================================================

    proceso = request.GET.get("proceso")

    if proceso:

        registros = registros.filter(
            numero_proceso__icontains=proceso
        )

        registros_para_totales = registros_para_totales.filter(
            numero_proceso__icontains=proceso
        )
        
    # ========================================================
    # EXCLUIR EN RESULTADOS PROCESOS + RENGLONES
    # ADJUDICADOS A OTRA EMPRESA
    #
    # Solo afecta la pestaña RESULTADOS.
    # ========================================================

    mostrar_adjudicados = (
        request.GET.get("mostrar_adjudicados", "0") == "1"
    )

    ids_adjudicados_otra_empresa = []




    # Detectamos qué procesos/renglones tienen alguna adjudicación.
    # Solo necesitamos guardar las claves, no los CUIT de cada empresa.
    adjudicaciones = (
        RegistroLicitacion.objects
        .exclude(
            Q(numero_oc__isnull=True) |
            Q(numero_oc="")
        )
        .exclude(numero_proceso__isnull=True)
        .exclude(numero_proceso="")
        .exclude(numero_renglon__isnull=True)
        .exclude(numero_renglon="")
        .filter(
            (
                Q(cuit_oferente__isnull=False) &
                ~Q(cuit_oferente="")
            ) |
            (
                Q(cuit_proveedor__isnull=False) &
                ~Q(cuit_proveedor="")
            )
        )
        .values_list(
            "numero_proceso",
            "numero_renglon",
        )
        .distinct()
    )

    empresas_con_oc = set(adjudicaciones)




    # Revisamos solamente los registros que ya quedaron
    # dentro de la búsqueda actual.
    ids_a_excluir = []

    registros_actuales = registros.values_list(
        "id",
        "numero_proceso",
        "numero_renglon",
        "numero_oc",
        "cuit_oferente",
        "cuit_proveedor",
    )

    for (
        registro_id,
        numero_proceso,
        numero_renglon,
        numero_oc,
        cuit_oferente,
        cuit_proveedor,
    ) in registros_actuales:

        # Si esta fila ya tiene OC, se conserva.
        if numero_oc:
            continue

        if not numero_proceso or not numero_renglon:
            continue

        clave = (
            numero_proceso,
            numero_renglon,
        )

        if clave not in empresas_con_oc:
            continue



        # Este Proceso + Renglón ya fue adjudicado.
        # Por lo tanto, esta fila queda identificada
        # como "Asig", independientemente de cuál
        # sea la empresa.

        ids_adjudicados_otra_empresa.append(
            registro_id
        )

        if not mostrar_adjudicados:
            ids_a_excluir.append(
                registro_id
            )



    # Mostrar siempre los registros adjudicados a otra empresa.
    # No excluir registros de la consulta.
    ids_a_excluir = []
    # ========================================================
    # COMPETIDORES POR PROCESO + RENGLÓN
    #
    # Funciona siempre, haya o no empresa seleccionada.
    # Busca en TODOS los lotes.
    # ========================================================

    competidores_por_clave = {}

    # --------------------------------------------------------
    # Obtener las combinaciones PROCESO + RENGLÓN
    # que aparecen en la consulta actual
    # --------------------------------------------------------

    claves_consulta = set(
        registros
        .exclude(numero_proceso__isnull=True)
        .exclude(numero_proceso="")
        .exclude(numero_renglon__isnull=True)
        .values_list(
            "numero_proceso",
            "numero_renglon",
        )
    )

    # --------------------------------------------------------
    # Buscar posibles competidores en TODOS los lotes
    # --------------------------------------------------------

    if claves_consulta:

        registros_competidores = (
            RegistroLicitacion.objects
            .filter(
                numero_proceso__in=[
                    clave[0]
                    for clave in claves_consulta
                ],
                numero_renglon__in=[
                    clave[1]
                    for clave in claves_consulta
                ],
            )
            .select_related(
                "empresa_oferente",
                "empresa_proveedor",
            )
        )

        # ----------------------------------------------------
        # Guardar empresas por combinación exacta
        # PROCESO + RENGLÓN
        # ----------------------------------------------------

        for otro in registros_competidores:

            clave = (
                otro.numero_proceso,
                otro.numero_renglon,
            )

            # Evitar mezclar proceso/renglón
            if clave not in claves_consulta:
                continue

            empresa = None

            if otro.empresa_oferente:

                empresa = otro.empresa_oferente

            elif otro.empresa_proveedor:

                empresa = otro.empresa_proveedor

            if not empresa:
                continue

            if clave not in competidores_por_clave:

                competidores_por_clave[clave] = {}


            if empresa.tipo_destinatario == "empresa":
                nombre_competidor = (
                    empresa.nombre_pila
                    or empresa.nombre
                    or ""
                )
            else:
                nombre_competidor = (
                    empresa.nombre
                    or ""
                )

            competidores_por_clave[
                clave
            ][empresa.cuit] = nombre_competidor
            
    # ========================================================
    # TOTALES POR EMPRESA
    #
    # TOTAL LICITADO:
    # Se conserva EXACTAMENTE la lógica anterior:
    # - Para Empresa + Proceso + Renglón duplicados en distintos
    #   lotes, conservar el lote más reciente cuya fecha sea <= hoy.
    # - Si Proceso + Renglón tiene OC en cualquier registro de la base,
    #   excluir toda esa combinación del Total licitado.
    #
    # TOTAL O/C:
    # - Se calcula por separado, tomando registros con numero_oc.
    # - Se identifica la empresa adjudicataria (empresa_proveedor,
    #   con fallback a empresa_oferente).
    # - Si una misma OC aparece en distintos lotes, se conserva
    #   solamente el registro del lote más reciente según el mismo
    #   criterio de fecha utilizado para Total licitado.
    # - Ambos importes se agrupan por año de fecha_apertura.
    # ========================================================

    hoy = datetime.now().date()

    def fecha_del_nombre_lote(nombre):
        match = re.search(r"(\\d{4}-\\d{2}-\\d{2})", nombre or "")
        if not match:
            return None
        try:
            return datetime.strptime(
                match.group(1),
                "%Y-%m-%d"
            ).date()
        except ValueError:
            return None

    def peso_registro(registro):
        fecha_archivo = fecha_del_nombre_lote(
            registro.lote.nombre_archivo
        )

        fecha_valida = (
            fecha_archivo
            if fecha_archivo and fecha_archivo <= hoy
            else None
        )

        return (
            fecha_valida is not None,
            fecha_valida or datetime.min.date(),
            registro.lote.fecha_carga,
            registro.id,
        )

    # Todas las claves Proceso + Renglón que tienen OC en la base.
    # Esta regla global se mantiene sin cambios para Total licitado.
    claves_con_oc = set(
        RegistroLicitacion.objects
        .exclude(numero_proceso__isnull=True)
        .exclude(numero_proceso="")
        .exclude(numero_renglon__isnull=True)
        .exclude(numero_renglon="")
        .exclude(
            Q(numero_oc__isnull=True) |
            Q(numero_oc="")
        )
        .values_list(
            "numero_proceso",
            "numero_renglon",
        )
        .distinct()
    )

    # Se usan los filtros compartidos (Lote, Empresa, Estado y Proceso).
    # El filtro Con OC / Sin OC no participa de esta pestaña.
    registros_para_totales = list(
        registros_para_totales
        .select_related(
            "lote",
            "empresa_oferente",
            "empresa_proveedor",
        )
    )

    # --------------------------------------------------------
    # 1) TOTAL LICITADO
    # --------------------------------------------------------
    # Esta selección replica la lógica que ya estaba funcionando.
    seleccionados_por_clave = {}
    for registro in registros_para_totales:

        if not registro.numero_proceso or not registro.numero_renglon:
            continue

        # La oferta se imputa siempre al oferente,
        # aunque el renglón tenga una OC adjudicada.
        empresa_registro = registro.empresa_oferente

        if not empresa_registro:
            continue

        clave = (
            empresa_registro.cuit,
            registro.numero_proceso,
            registro.numero_renglon,
        )

        candidato = (
            peso_registro(registro),
            registro,
        )

        anterior = seleccionados_por_clave.get(clave)

        if anterior is None or candidato[0] > anterior[0]:
            seleccionados_por_clave[clave] = candidato

    # Acumulador común por empresa.
    acumulado_empresas = {}

    def obtener_datos_empresa(empresa):
        cuit = empresa.cuit

        if cuit not in acumulado_empresas:
            acumulado_empresas[cuit] = {
                "empresa": empresa.nombre,
                "cuit": cuit,
                "procesos": set(),
                "procesos_renglones": 0,
                "procesos_por_anio": {},
                "renglones_por_anio": {},
                "total_ofertas": Decimal("0"),
                "total_oc": Decimal("0"),
                "anuales": {},
            }

        return acumulado_empresas[cuit]

    def obtener_anual(datos, anio):
        if anio not in datos["anuales"]:
            datos["anuales"][anio] = {
                "licitado": Decimal("0"),
                "oc": Decimal("0"),
            }

        return datos["anuales"][anio]

    for _, registro in seleccionados_por_clave.values():

        if registro.empresa_oferente:
            empresa_registro = registro.empresa_oferente
        elif registro.empresa_proveedor:
            empresa_registro = registro.empresa_proveedor
        else:
            continue

        datos = obtener_datos_empresa(empresa_registro)

        datos["procesos"].add(registro.numero_proceso)
        datos["procesos_renglones"] += 1

        if registro.precio_total_oferta is not None:
            datos["total_ofertas"] += registro.precio_total_oferta

            if registro.fecha_apertura:
                anual = obtener_anual(
                    datos,
                    registro.fecha_apertura.year
                )
                anual["licitado"] += registro.precio_total_oferta

    # --------------------------------------------------------
    # 2) TOTAL O/C
    # --------------------------------------------------------
    # Una misma OC puede aparecer repetida en distintos lotes.
    # La clave incluye empresa, proceso, renglón y número de OC,
    # para no sumar dos veces la misma orden.
    ocs_seleccionadas = {}

    for registro in registros_para_totales:

        if not registro.numero_oc:
            continue

        if not registro.numero_proceso or not registro.numero_renglon:
            continue

        # La empresa adjudicataria es el proveedor.
        # Se deja el oferente como respaldo por si el vínculo de
        # empresa_proveedor no está cargado en algún registro.
        empresa_oc = None

        if registro.empresa_proveedor:
            empresa_oc = registro.empresa_proveedor
        elif registro.empresa_oferente:
            empresa_oc = registro.empresa_oferente

        if not empresa_oc:
            continue

        clave_oc = (
            empresa_oc.cuit,
            registro.numero_proceso,
            registro.numero_renglon,
            registro.numero_oc,
        )

        candidato = (
            peso_registro(registro),
            registro,
        )

        anterior = ocs_seleccionadas.get(clave_oc)

        if anterior is None or candidato[0] > anterior[0]:
            ocs_seleccionadas[clave_oc] = candidato

    for _, registro in ocs_seleccionadas.values():

        if registro.empresa_proveedor:
            empresa_oc = registro.empresa_proveedor
        elif registro.empresa_oferente:
            empresa_oc = registro.empresa_oferente
        else:
            continue

        datos = obtener_datos_empresa(empresa_oc)

        if (
            registro.precio_total_compra is not None
            and registro.fecha_apertura
        ):
            datos["total_oc"] += registro.precio_total_compra

            anual = obtener_anual(
                datos,
                registro.fecha_apertura.year
            )
            anual["oc"] += registro.precio_total_compra

    # --------------------------------------------------------
    # 3) PREPARAR DATOS PARA LA TABLA
    # --------------------------------------------------------
    anios = sorted({
        anio
        for datos in acumulado_empresas.values()
        for anio in datos["anuales"].keys()
    })

    totales_empresas = []

    for datos in acumulado_empresas.values():

        anuales_lista = []

        for anio in anios:
            anual = datos["anuales"].get(
                anio,
                {
                    "licitado": Decimal("0"),
                    "oc": Decimal("0"),
                }
            )

            anuales_lista.append({
                "anio": anio,
                "licitado": anual["licitado"],
                "oc": anual["oc"],
            })

        totales_empresas.append({
            "empresa": datos["empresa"],
            "cuit": datos["cuit"],
            "procesos_distintos": len(datos["procesos"]),
            "procesos_renglones": datos["procesos_renglones"],
            "total_ofertas": datos["total_ofertas"],
            "total_oc": datos["total_oc"],
            "anuales_lista": anuales_lista,
        })

    # Ordenar por Total licitado: mayor a menor.
    # En caso de empate, ordenar por empresa.
    totales_empresas.sort(
        key=lambda x: (-x["total_ofertas"], x["empresa"].lower())
    )

    total_procesos_distintos = len({
        (cuit, proceso)
        for cuit, datos in acumulado_empresas.items()
        for proceso in datos["procesos"]
    })

    total_procesos_renglones = sum(
        datos["procesos_renglones"]
        for datos in acumulado_empresas.values()
    )

    total_ofertas = sum(
        (
            datos["total_ofertas"]
            for datos in acumulado_empresas.values()
        ),
        Decimal("0")
    )

    total_oc = sum(
        (
            datos["total_oc"]
            for datos in acumulado_empresas.values()
        ),
        Decimal("0")
    )

    # Totales generales por año para la fila TOTAL de la tabla.
    anios_totales = []

    for anio in anios:
        total_licitado_anio = sum(
            (
                datos["anuales"].get(
                    anio,
                    {"licitado": Decimal("0"), "oc": Decimal("0")}
                )["licitado"]
                for datos in acumulado_empresas.values()
            ),
            Decimal("0")
        )

        total_oc_anio = sum(
            (
                datos["anuales"].get(
                    anio,
                    {"licitado": Decimal("0"), "oc": Decimal("0")}
                )["oc"]
                for datos in acumulado_empresas.values()
            ),
            Decimal("0")
        )

        anios_totales.append({
            "anio": anio,
            "licitado": total_licitado_anio,
            "oc": total_oc_anio,
        })

    # ========================================================
    # ORDEN DE LOS RESULTADOS
    # ========================================================
    registros = (
        registros
        .select_related(
            "lote",
            "empresa_oferente",
            "empresa_proveedor"
        )
        .annotate(
            empresa_orden=Coalesce(
                "empresa_oferente__nombre",
                "empresa_proveedor__nombre",
            ),

            tiene_oc=Case(
                When(
                    numero_oc__isnull=False,
                    then=Value(1)
                ),
                When(
                    numero_oc="",
                    then=Value(0)
                ),
                default=Value(0),
                output_field=IntegerField(),
            ),

            renglon_orden=Cast(
                "numero_renglon",
                IntegerField(),
            ),
        )


            .order_by(
            "empresa_orden",
            "-tiene_oc",
            "comprador",
            "numero_proceso",
            "renglon_orden",
            "id",
        )


    )
    # ========================================================
    # TOTALES GENERALES DE RESULTADOS
    # Se calculan sobre TODOS los registros filtrados.
    # ========================================================

    total_ofertas_resultados = (
        registros.aggregate(
            total=Sum("precio_total_oferta")
        )["total"] or Decimal("0")
    )

    total_oc_resultados = (
        registros
        .filter(numero_oc__isnull=False)
        .exclude(numero_oc="")
        .aggregate(
            total=Sum("precio_total_compra")
        )["total"] or Decimal("0")
    )


    # ========================================================
    # PAGINACIÓN CONDICIONAL
    #
    # Todas las empresas: 200 registros por página.
    # Empresa específica: mostrar todos sus registros.
    # ========================================================

    if empresa_seleccionada:

        paginador = None
        pagina_actual = None
        registros_pagina = registros
        total_registros = registros.count()

    else:

        paginador = Paginator(registros, 200)

        pagina_actual = paginador.get_page(
            request.GET.get("page")
        )

        registros_pagina = pagina_actual.object_list
        total_registros = paginador.count


    # ========================================================
    # ASIGNAR COMPETIDORES SOLAMENTE A LOS REGISTROS VISIBLES
    # ========================================================

    for registro in registros_pagina:

        clave = (
            registro.numero_proceso,
            registro.numero_renglon,
        )

        empresas_competidoras = competidores_por_clave.get(
            clave,
            {}
        )

        cuit_actual = None

        if registro.empresa_oferente:
            cuit_actual = registro.empresa_oferente.cuit

        elif registro.empresa_proveedor:
            cuit_actual = registro.empresa_proveedor.cuit

        nombres = [
            nombre
            for cuit, nombre in empresas_competidoras.items()
            if cuit != cuit_actual
        ]

        registro.competidores = " ; ".join(
            sorted(nombres, key=str.lower)
        )

    # Conservar los filtros al cambiar de página.
    parametros = request.GET.copy()
    parametros.pop("page", None)

    query_string = parametros.urlencode()

    # ========================================================
    # CONTEXTO
    # ========================================================

    contexto = {

        "lotes": lotes,
        "empresas": empresas,
        "archivos_iniciales": archivos_iniciales,
        "archivos_iniciales_seleccionados": archivos_iniciales_seleccionados,
        "todas_archivos": todas_archivos,
        "estados": estados,


        "registros": registros_pagina,
        "pagina_actual": pagina_actual,
        "total_registros": total_registros,
        "query_string": query_string,

        "lotes_seleccionados": lotes_seleccionados,
        "empresa_seleccionada": empresa_seleccionada,
        "estado_seleccionado": estado,
        "oc_seleccionado": oc,
        "proceso_seleccionado": proceso,
        "mostrar_adjudicados": mostrar_adjudicados,
        "ids_adjudicados_otra_empresa": ids_adjudicados_otra_empresa,
        # Segunda pestaña: Totales por Empresa
        "totales_empresas": totales_empresas,
        "total_procesos_distintos": total_procesos_distintos,
        "total_procesos_renglones": total_procesos_renglones,
        "total_ofertas": total_ofertas,
        "total_oc": total_oc,
        "anios_totales": anios_totales,
        "total_ofertas_resultados": total_ofertas_resultados,
        "total_oc_resultados": total_oc_resultados,
        "fecha_fin_desde": request.GET.get("fecha_fin_desde", ""),
        "fecha_fin_hasta": request.GET.get("fecha_fin_hasta", ""),

    }


    # ========================================================
    # RESPUESTA AJAX: DEVOLVER SOLAMENTE LAS FILAS
    # ========================================================

    if (
        request.headers.get("x-requested-with") == "XMLHttpRequest"
        and request.GET.get("cargar_bloque") == "1"
    ):
        return render(
            request,
            "InfEje/partials/filas_resultados.html",
            contexto
        )

        
    return render(
        request,
        "InfEje/consultar.html",
        contexto
    )



@require_GET
def totales_por_empresa(request):

    registros = RegistroLicitacion.objects.all()

    # ----------------------------------------------------
    # APLICAR LOS MISMOS FILTROS DE LA PANTALLA
    # EXCEPTO EL FILTRO DE ORDEN DE COMPRA (OC)
    # ----------------------------------------------------

    archivos_iniciales_seleccionados = request.GET.getlist("archivo_inicial")
    todas_archivos = request.GET.get("todas_archivos", "1") == "1"

    lotes_seleccionados = request.GET.getlist("lote")
    if lotes_seleccionados:
        registros = registros.filter(lote_id__in=lotes_seleccionados)

    if not todas_archivos:
        if archivos_iniciales_seleccionados:
            registros = registros.filter(
                Q(empresa_oferente__archivo_inicial__in=archivos_iniciales_seleccionados)
                | Q(empresa_proveedor__archivo_inicial__in=archivos_iniciales_seleccionados)
            )
        else:
            registros = registros.none()

    empresa_id = request.GET.get("empresa")
    if empresa_id:
        try:
            empresa_seleccionada = Empresa.objects.get(id=int(empresa_id))
            registros = registros.filter(
                Q(cuit_oferente=empresa_seleccionada.cuit)
                | Q(cuit_proveedor=empresa_seleccionada.cuit)
            )
        except (ValueError, TypeError, Empresa.DoesNotExist):
            pass

    estado = request.GET.get("estado")
    if estado:
        registros = registros.filter(estado=estado)

    proceso = request.GET.get("proceso")
    if proceso:
        registros = registros.filter(numero_proceso__icontains=proceso)

    registros_para_totales = registros

    # ----------------------------------------------------
    # TOTALES POR EMPRESA
    # ----------------------------------------------------

    hoy = datetime.now().date()

    def fecha_del_nombre_lote(nombre):
        match = re.search(r"(\d{4}-\d{2}-\d{2})", nombre or "")
        if not match:
            return None
        try:
            return datetime.strptime(
                match.group(1), "%Y-%m-%d"
            ).date()
        except ValueError:
            return None

    def peso_registro(registro):
        fecha_archivo = fecha_del_nombre_lote(
            registro.lote.nombre_archivo
        )

        fecha_valida = (
            fecha_archivo
            if fecha_archivo and fecha_archivo <= hoy
            else None
        )

        return (
            fecha_valida is not None,
            fecha_valida or datetime.min.date(),
            registro.lote.fecha_carga,
            registro.id,
        )

    # ----------------------------------------------------
    # REGISTROS CON LOS FILTROS COMPARTIDOS
    # ----------------------------------------------------

    # Los totales se calculan únicamente con información desde 2026.
    registros_para_totales = list(
        registros_para_totales.filter(
            fecha_apertura__year__gte=2026
        ).select_related(
            "lote",
            "empresa_oferente",
            "empresa_proveedor",
        )
    )



    # ----------------------------------------------------
    # 1. TOTAL LICITADO
    # Sumar todas las ofertas, incluso si tienen OC.
    # No eliminar filas por duplicación entre lotes.
    # ----------------------------------------------------

    seleccionados_por_clave = {}

    acumulado_empresas = {}

    def obtener_datos_empresa(empresa):
        cuit = empresa.cuit

        if cuit not in acumulado_empresas:
            acumulado_empresas[cuit] = {
                "empresa": empresa.nombre,
                "cuit": cuit,
                "procesos": set(),
                "procesos_renglones": 0,
                "procesos_por_anio": {},
                "renglones_por_anio": {},
                "total_ofertas": Decimal("0"),
                "total_oc": Decimal("0"),
                "anuales": {},
            }

        return acumulado_empresas[cuit]

    def obtener_anual(datos, anio):
        if anio not in datos["anuales"]:
            datos["anuales"][anio] = {
                "licitado": Decimal("0"),
                "oc": Decimal("0"),
            }

        return datos["anuales"][anio]

    # Primero conservamos la lógica actual para contar
    # procesos y renglones sin duplicarlos.
    for registro in registros_para_totales:

        if not registro.numero_proceso or not registro.numero_renglon:
            continue

        empresa = registro.empresa_oferente or registro.empresa_proveedor

        if not empresa:
            continue

        anio_registro = (
            registro.fecha_apertura.year
            if registro.fecha_apertura
            else None
        )

        # La misma combinación puede existir en años distintos.
        # Se deduplica dentro del año, no entre años.
        clave = (
            empresa.cuit,
            registro.numero_proceso,
            registro.numero_renglon,
            anio_registro,
        )

        anterior = seleccionados_por_clave.get(clave)

        if anterior is None or peso_registro(registro) > peso_registro(anterior):
            seleccionados_por_clave[clave] = registro

    for registro in seleccionados_por_clave.values():

        empresa = registro.empresa_oferente or registro.empresa_proveedor

        if not empresa:
            continue

        datos = obtener_datos_empresa(empresa)
        datos["procesos"].add(registro.numero_proceso)
        datos["procesos_renglones"] += 1

        if registro.fecha_apertura:
            anio = str(registro.fecha_apertura.year)
            datos["procesos_por_anio"].setdefault(anio, set()).add(
                registro.numero_proceso
            )
            datos["renglones_por_anio"].setdefault(anio, set()).add(
                f"{registro.numero_proceso}||{registro.numero_renglon}"
            )

    # Ahora sumamos TODAS las ofertas, independientemente de la OC.
    for registro in registros_para_totales:

        if registro.precio_total_oferta is None:
            continue

        empresa = registro.empresa_oferente

        if not empresa:
            continue

        datos = obtener_datos_empresa(empresa)
        datos["total_ofertas"] += registro.precio_total_oferta

        if registro.fecha_apertura:
            anual = obtener_anual(
                datos,
                registro.fecha_apertura.year,
            )
            anual["licitado"] += registro.precio_total_oferta




    # ----------------------------------------------------
    # 2. TOTAL O/C
    #
    # Se calcula independientemente del Total licitado.
    # Se toma la empresa adjudicataria (empresa_proveedor).
    # Se evita repetir la misma OC por proceso/renglón
    # cuando aparece en distintos lotes.
    # ----------------------------------------------------

    registros_oc = [
        registro
        for registro in registros_para_totales
        if registro.numero_oc
        and registro.numero_proceso
        and registro.numero_renglon
        and registro.empresa_proveedor
    ]

    seleccionados_oc = {}

    for registro in registros_oc:

        empresa = registro.empresa_proveedor

        clave_oc = (
            empresa.cuit,
            registro.numero_proceso,
            registro.numero_renglon,
            registro.numero_oc,
        )

        anterior = seleccionados_oc.get(clave_oc)

        if anterior is None or peso_registro(registro) > peso_registro(anterior):
            seleccionados_oc[clave_oc] = registro

    for registro in seleccionados_oc.values():

        empresa = registro.empresa_proveedor
        datos = obtener_datos_empresa(empresa)

        if (
            registro.precio_total_compra is not None
            and registro.fecha_apertura
        ):
            anual = obtener_anual(
                datos,
                registro.fecha_apertura.year,
            )

            anual["oc"] += registro.precio_total_compra
            datos["total_oc"] += registro.precio_total_compra

    # ----------------------------------------------------
    # FILTRO INDEPENDIENTE DE EMPRESA PARA ESTA PESTAÑA
    # Se aplica sobre los acumulados ya calculados para que
    # la fila TOTAL también refleje solamente la empresa elegida.
    # ----------------------------------------------------

    empresas_totales_filtro = Empresa.objects.all().order_by("nombre")
    empresa_totales_id = request.GET.get("empresa_totales", "")

    if empresa_totales_id:
        try:
            empresa_totales_seleccionada = Empresa.objects.get(
                pk=int(empresa_totales_id)
            )
            acumulado_empresas = {
                cuit: datos
                for cuit, datos in acumulado_empresas.items()
                if cuit == empresa_totales_seleccionada.cuit
            }
        except (ValueError, TypeError, Empresa.DoesNotExist):
            empresa_totales_id = ""

    # ----------------------------------------------------
    # 3. PREPARAR AÑOS Y TOTALES PARA LA TABLA
    # ----------------------------------------------------

    anios_totales = sorted({
        anio
        for datos in acumulado_empresas.values()
        for anio in datos["anuales"]
    })

    totales_empresas = []

    for datos in acumulado_empresas.values():

        totales_anuales = []

        for anio in anios_totales:
            anual = datos["anuales"].get(anio, {})

            totales_anuales.append({
                "anio": anio,
                "licitado": anual.get(
                    "licitado", Decimal("0")
                ),
                "oc": anual.get(
                    "oc", Decimal("0")
                ),
            })

        procesos_por_anio_json = {
            anio: sorted(datos["procesos_por_anio"].get(str(anio), set()))
            for anio in anios_totales
        }
        renglones_por_anio_json = {
            anio: sorted(datos["renglones_por_anio"].get(str(anio), set()))
            for anio in anios_totales
        }

        totales_empresas.append({
            "empresa": datos["empresa"],
            "cuit": datos["cuit"],
            "procesos_distintos": len(datos["procesos"]),
            "procesos_renglones": datos["procesos_renglones"],
            "procesos_por_anio_json": json.dumps(
                procesos_por_anio_json, ensure_ascii=False
            ),
            "renglones_por_anio_json": json.dumps(
                renglones_por_anio_json, ensure_ascii=False
            ),
            "total_ofertas": datos["total_ofertas"],
            "total_licitado": datos["total_ofertas"],
            "total_oc": datos["total_oc"],
            "totales_anuales": totales_anuales,
        })

    # Ordenar por Total licitado: mayor a menor.
    totales_empresas.sort(
        key=lambda x: (
            -x["total_licitado"],
            x["empresa"].lower(),
        )
    )

    total_procesos_distintos = len({
        (cuit, proceso)
        for cuit, datos in acumulado_empresas.items()
        for proceso in datos["procesos"]
    })

    total_procesos_renglones = sum(
        datos["procesos_renglones"]
        for datos in acumulado_empresas.values()
    )

    # Para la fila TOTAL, contar claves empresa + proceso y
    # empresa + proceso + renglón dentro de los años seleccionables.
    procesos_totales_por_anio = {
        str(anio): sorted({
            f"{cuit}||{proceso}"
            for cuit, datos in acumulado_empresas.items()
            for proceso in datos["procesos_por_anio"].get(str(anio), set())
        })
        for anio in anios_totales
    }
    renglones_totales_por_anio = {
        str(anio): sorted({
            f"{cuit}||{renglon}"
            for cuit, datos in acumulado_empresas.items()
            for renglon in datos["renglones_por_anio"].get(str(anio), set())
        })
        for anio in anios_totales
    }

    total_ofertas = sum(
        (
            datos["total_ofertas"]
            for datos in acumulado_empresas.values()
        ),
        Decimal("0"),
    )

    total_oc = sum(
        (
            datos["total_oc"]
            for datos in acumulado_empresas.values()
        ),
        Decimal("0"),
    )

    totales_generales_anuales = []

    for anio in anios_totales:

        total_licitado_anio = sum(
            (
                datos["anuales"].get(
                    anio, {}
                ).get("licitado", Decimal("0"))
                for datos in acumulado_empresas.values()
            ),
            Decimal("0"),
        )

        total_oc_anio = sum(
            (
                datos["anuales"].get(
                    anio, {}
                ).get("oc", Decimal("0"))
                for datos in acumulado_empresas.values()
            ),
            Decimal("0"),
        )

        totales_generales_anuales.append({
            "anio": anio,
            "licitado": total_licitado_anio,
            "oc": total_oc_anio,
        })

    return render(
        request,
        "InfEje/partials/totales_por_empresa.html",
        {
            "totales_empresas": totales_empresas,
            "total_procesos_distintos": total_procesos_distintos,
            "total_procesos_renglones": total_procesos_renglones,
            "procesos_totales_por_anio_json": json.dumps(
                procesos_totales_por_anio, ensure_ascii=False
            ),
            "renglones_totales_por_anio_json": json.dumps(
                renglones_totales_por_anio, ensure_ascii=False
            ),
            "total_ofertas": total_ofertas,
            "total_oc": total_oc,
            "anios_totales": anios_totales,
            "totales_generales_anuales": totales_generales_anuales,
            "empresas_totales_filtro": empresas_totales_filtro,
            "empresa_totales_id": empresa_totales_id,
        }
    )




@require_GET
def api_vencimientos_carta(request):
    carta_id = request.GET.get("cartaId", "")

    if not carta_id:
        return JsonResponse({
            "ok": False,
            "error": "No se recibió el ID de la carta."
        }, status=400)

    try:
        definicion = CartaDefinicion.objects.get(pk=carta_id)
    except CartaDefinicion.DoesNotExist:
        return JsonResponse({
            "ok": False,
            "error": "No se encontró la definición de la carta."
        }, status=404)

    if not definicion.es_renovacion:
        return JsonResponse({
            "ok": False,
            "error": "La carta seleccionada no es una renovación."
        }, status=400)

    fecha_desde = definicion.fecha_desde
    fecha_hasta = definicion.fecha_hasta

    if not fecha_desde or not fecha_hasta:
        return JsonResponse({
            "ok": False,
            "error": "La carta no tiene configuradas las fechas Desde y Hasta."
        }, status=400)

    # 1. Buscar los contratos que vencen en el período.
    # 1. Buscar los contratos que vencen en el período.
    registros_vencimiento = (
        RegistroLicitacion.objects
        .filter(
            fecha_fin_contrato__range=(fecha_desde, fecha_hasta)
        )
        .exclude(numero_proceso__isnull=True)
        .exclude(numero_proceso="")
        .exclude(numero_renglon__isnull=True)
        .exclude(numero_renglon="")
        .exclude(fecha_apertura__isnull=True)
    )

    # 2. Obtener las claves exactas:
    #    Proceso + Renglón + Fecha de apertura.
    claves = set(
        registros_vencimiento.values_list(
            "numero_proceso",
            "numero_renglon",
            "fecha_apertura",
        ).distinct()
    )

    # 3. Recuperar todos los movimientos coincidentes,
    #    sin validar nuevamente la fecha de fin.
    from django.db.models import Q

    filtro = Q(pk__in=[])

    for proceso, renglon, apertura in claves:
        filtro |= Q(
            numero_proceso=proceso,
            numero_renglon=renglon,
            fecha_apertura=apertura,
        )

    registros = (
        RegistroLicitacion.objects
        .filter(filtro)
        .select_related(
            "empresa_oferente",
            "empresa_proveedor",
        )
    )

    # 4. Devolver únicamente empresas con movimientos.
    empresas = {}

    for registro in registros:
        for empresa in (
            registro.empresa_oferente,
            registro.empresa_proveedor,
        ):
            if not empresa or not empresa.email:
                continue

            empresas[empresa.id] = {
                "id": empresa.id,
                "nombre": empresa.nombre or "",
                "email": empresa.email or "",
            }

    print("====================================")
    print("CONTRATOS QUE VENCEN:", registros_vencimiento.count())
    print("MOVIMIENTOS COINCIDENTES:", registros.count())
    print("EMPRESAS DEVUELTAS:", len(empresas))
    print("====================================")

    return JsonResponse({
        "ok": True,
        "empresas": sorted(
            empresas.values(),
            key=lambda empresa: empresa["nombre"].lower()
        )
    })



@require_POST
def eliminar_lote(request, lote_id):
    # ========================================================
    # ELIMINAR LOTE Y SUS REGISTROS
    # ========================================================

    lote = get_object_or_404(Lote, id=lote_id)
    nombre = lote.nombre_archivo
    cantidad = lote.registros.count()

    # RegistroLicitacion.lote usa on_delete=models.CASCADE,
    # por lo que al eliminar el lote se eliminan sus registros.
    lote.delete()

    messages.success(
        request,
        f"Lote '{nombre}' eliminado correctamente. "
        f"Se eliminaron {cantidad} registros."
    )

    return redirect("consultar")


def importar(request):

    if request.method == "POST":

        archivo = request.FILES.get("archivo")

        if not archivo:

            messages.error(
                request,
                "Debe seleccionar un archivo Excel."
            )

            return redirect("importar")

        if not archivo.name.lower().endswith(
            (".xlsx", ".xls")
        ):

            messages.error(
                request,
                "El archivo debe ser Excel (.xlsx o .xls)."
            )

            return redirect("importar")

        try:

            lote, cantidad, empresas_creadas = (
                importar_excel(
                    archivo,
                    archivo.name
                )
            )

            messages.success(
                request,
                (
                    f"Archivo importado correctamente. "
                    f"Lote: {lote.nombre_archivo}. "
                    f"Registros: {cantidad}. "
                    f"Empresas nuevas: {empresas_creadas}."
                )
            )

            return redirect("importar")

        except ValueError as error:

            messages.error(
                request,
                str(error)
            )

        except Exception as error:

            messages.error(
                request,
                f"Error durante la importación: {error}"
            )

    return render(
        request,
        "InfEje/importar.html"
    )

def empresas_para_pdf(request):

    registros, _ = obtener_registros_filtrados(request)

    empresas = {}

    for registro in registros:

        empresa = None

        if registro.empresa_oferente:
            empresa = registro.empresa_oferente

        elif registro.empresa_proveedor:
            empresa = registro.empresa_proveedor

        if not empresa:
            continue

        empresas[empresa.id] = {
            "id": empresa.id,
            "nombre": empresa.nombre,
            "cuit": empresa.cuit,
        }

    resultado = sorted(
        empresas.values(),
        key=lambda x: x["nombre"].lower(),
    )

    return JsonResponse({
        "empresas": resultado
    })

def exportar_pdf_empresa(request, empresa_id):

    try:
        empresa = Empresa.objects.get(
            id=empresa_id
        )

    except Empresa.DoesNotExist:

        return HttpResponse(
            "Empresa no encontrada.",
            status=404,
        )

    # ========================================================
    # OBTENER TODOS LOS REGISTROS DE LA CONSULTA
    # (sin filtro de empresa)
    # para poder encontrar competidores
    # ========================================================

    registros_todos, _ = obtener_registros_filtrados(
        request,
        ignorar_empresa=True,
    )

    # ========================================================
    # ARMAR COMPETIDORES POR PROCESO + RENGLÓN
    # ========================================================

    competidores_por_clave = {}

    for otro in registros_todos:

        clave = (
            otro.numero_proceso,
            otro.numero_renglon,
        )

        empresa_otro = None

        if otro.empresa_oferente:
            empresa_otro = otro.empresa_oferente

        elif otro.empresa_proveedor:
            empresa_otro = otro.empresa_proveedor

        if not empresa_otro:
            continue

        if clave not in competidores_por_clave:
            competidores_por_clave[clave] = {}

        competidores_por_clave[clave][
            empresa_otro.cuit
        ] = empresa_otro.nombre

    # ========================================================
    # FILTRAR SOLAMENTE LA EMPRESA SELECCIONADA
    # ========================================================

    registros = registros_todos.filter(
        Q(cuit_oferente=empresa.cuit) |
        Q(cuit_proveedor=empresa.cuit)
    )

    # ========================================================
    # SACAR LA EMPRESA PROPIA DE LOS COMPETIDORES
    # ========================================================

    for clave, empresas_competidoras in competidores_por_clave.items():

        competidores_por_clave[clave] = [
            nombre
            for cuit, nombre
            in empresas_competidoras.items()
            if cuit != empresa.cuit
        ]

        competidores_por_clave[clave].sort(
            key=str.lower
        )

    # ========================================================
    # GENERAR PDF
    # ========================================================

    buffer = construir_pdf(
        registros,
        empresa=empresa,
        competidores_por_clave=competidores_por_clave,
    )

    nombre_archivo = (
        limpiar_nombre_archivo(
            empresa.nombre
        )
        + ".pdf"
    )

    respuesta = HttpResponse(
        buffer.getvalue(),
        content_type="application/pdf",
    )

    respuesta["Content-Disposition"] = (
        f'inline; filename="{nombre_archivo}"'
    )

    return respuesta
    
def empresas(request):


    empresas = (
        Empresa.objects
        .all()
        .annotate(
            nombre_orden=Lower("nombre")
        )
        .order_by("nombre_orden")
    )
    total_empresas = empresas.count()

    total_email1 = (
        empresas
        .exclude(email__isnull=True)
        .exclude(email="")
        .count()
    )

    total_email2 = (
        empresas
        .exclude(email_2__isnull=True)
        .exclude(email_2="")
        .count()
    )

    total_email3 = (
        empresas
        .exclude(email_3__isnull=True)
        .exclude(email_3="")
        .count()
    )

    return render(
        request,
        "InfEje/empresas.html",
        {
            "empresas": empresas,
            "total_empresas": total_empresas,
            "total_email1": total_email1,
            "total_email2": total_email2,
            "total_email3": total_email3,
        }
    )



def exportar_empresas(request):
    """
    Exporta TODAS las empresas existentes en la tabla Empresa
    al Excel maestro PROVEEDORES_serv_limpieza.xlsx.

    El archivo se genera directamente desde la base de datos,
    por lo que no depende de los registros de licitaciones.
    """

    empresas = (
        Empresa.objects
        .all()
        .annotate(
            nombre_orden=Lower("nombre")
        )
        .order_by("nombre_orden")
    )

    workbook = Workbook()
    hoja = workbook.active
    hoja.title = "Empresas"

    # ========================================================
    # ENCABEZADOS
    # ========================================================

    hoja.append([
        "CUIT",
        "Nombre",
        "Nombre pila",
        "Archivo inicial",
        "mail1",
        "mail2",
        "mail3",
        "Telefono",
        "Provincia",
        "Tipo destinatario",
        "Comentarios",
    ])

    # ========================================================
    # EMPRESAS
    # ========================================================

    for empresa in empresas:
        hoja.append([
            empresa.cuit or "",
            empresa.nombre or "",
            empresa.nombre_pila or "",
            empresa.archivo_inicial or "",
            empresa.email or "",
            empresa.email_2 or "",
            empresa.email_3 or "",
            empresa.telefono or "",
            empresa.provincia or "",
            empresa.tipo_destinatario or "empresa",
            empresa.comentarios or "",
        ])

    # ========================================================
    # FORMATO BÁSICO
    # ========================================================

    hoja.freeze_panes = "A2"
    hoja.auto_filter.ref = hoja.dimensions

    anchos = {
        "A": 18,  # CUIT
        "B": 45,  # Nombre
        "C": 30,  # nombre pila
        "D": 35,  # Archivo inicial
        "E": 35,  # mail1
        "F": 35,  # mail2
        "G": 35,  # mail3
        "H": 22,  # Telefono
        "I": 22,  # Provincia
        "J": 20,  # Tipo destinatario
        "K": 50,  # Comentarios
    }

    for columna, ancho in anchos.items():
        hoja.column_dimensions[columna].width = ancho

    # ========================================================
    # RESPUESTA
    # ========================================================

    respuesta = HttpResponse(
        content_type=(
            "application/vnd.openxmlformats-officedocument."
            "spreadsheetml.sheet"
        )
    )

    respuesta["Content-Disposition"] = (
        'attachment; filename="PROVEEDORES_serv_limpieza.xlsx"'
    )

    workbook.save(respuesta)

    return respuesta


def importar_emails(request):

    if request.method == "POST":

        archivo = request.FILES.get(
            "archivo"
        )

        if not archivo:

            messages.error(
                request,
                "Debe seleccionar un archivo Excel."
            )

            return redirect(
                "importar_emails"
            )

        try:

            (
                actualizadas,
                nuevas,
                no_encontradas,
            ) = importar_emails_excel(
                archivo
            )

            mensaje = (
                f"Empresas actualizadas: "
                f"{actualizadas}. "
                f"Empresas nuevas: "
                f"{nuevas}."
            )

            if no_encontradas:

                mensaje += (
                    f" CUIT no encontrados: "
                    f"{len(no_encontradas)}."
                )

            messages.success(
                request,
                mensaje
            )

            return redirect(
                "empresas"
            )

        except Exception as error:

            messages.error(
                request,
                f"Error al importar mails: {error}"
            )

    return render(
        request,
        "InfEje/importar_emails.html"
    )

def guardar_emails(request, empresa_id):

    if request.method != "POST":
        return redirect("empresas")

    try:
        empresa = Empresa.objects.get(
            id=empresa_id
        )

    except Empresa.DoesNotExist:
        return redirect("empresas")

    # ========================================================
    # TELEFONO
    # ========================================================

    empresa.telefono = (
        request.POST.get("telefono") or None
    )

    # ========================================================
    # PROVINCIA
    # ========================================================

    empresa.provincia = (
        request.POST.get("provincia") or None
    )

    # ========================================================
    # EMAILS
    # ========================================================

    empresa.email = (
        request.POST.get("email") or None
    )

    empresa.email_2 = (
        request.POST.get("email_2") or None
    )

    empresa.email_3 = (
        request.POST.get("email_3") or None
    )

    # ========================================================
    # nombre_pila
    # ========================================================

    empresa.nombre_pila = (
        request.POST.get("nombre_pila") or None
    )


    # ========================================================
    # COMENTARIOS
    # ========================================================

    empresa.comentarios = (
        request.POST.get("comentarios") or None
    )
    # ========================================================

    empresa.datos_web = (
        int(request.POST.get("datos_web"))
        if request.POST.get("datos_web")
        else None
    )
    # ========================================================
    # archivo_inicial
    # ========================================================
    empresa.archivo_inicial = (
        request.POST.get("archivo_inicial") or None
    )


    empresa.tipo_destinatario = (
        "empresa"
        if request.POST.get("tipo_destinatario")
        else "persona"
    )

    empresa.genero = (
        request.POST.get("genero")
        or None
    )

    # ========================================================
    # GUARDAR
    # ========================================================

    empresa.save(
        update_fields=[

            "telefono",
            "provincia",
            "email",
            "email_2",
            "email_3",
            "comentarios",
            "datos_web",
            "archivo_inicial",
            "tipo_destinatario",
            "genero",
            "nombre_pila",
        ]
    )

    mensaje = f"Datos de {empresa.nombre} actualizados correctamente."

    # Si el guardado viene por AJAX, devolver JSON
    # sin recargar la pantalla.
    if request.headers.get("x-requested-with") == "XMLHttpRequest":
        return JsonResponse({
            "ok": True,
            "mensaje": mensaje,
        })

    messages.success(request, mensaje)

    return redirect("empresas")

def armar_estrategia(compradores):
    """
    Arma el texto de estrategia según la cantidad
    de compradores únicos.
    """

    compradores = [
        comprador.strip()
        for comprador in compradores
        if comprador and comprador.strip()
    ]

    # Eliminar duplicados conservando el orden
    compradores_unicos = list(
        dict.fromkeys(compradores)
    )

    cantidad = len(compradores_unicos)

    if cantidad == 0:
        return ""

    if cantidad == 1:
        return compradores_unicos[0]

    if cantidad == 2:
        return (
            f"{compradores_unicos[0]} "
            f"y en {compradores_unicos[1]}"
        )

    if cantidad == 3:
        return (
            f"{compradores_unicos[0]}, "
            f"{compradores_unicos[1]} "
            f"y en {compradores_unicos[2]}"
        )

    return (
        f"{compradores_unicos[0]}, "
        f"{compradores_unicos[1]} "
        f"y en {compradores_unicos[2]} "
        f"entre otros"
    )

def exportar_csv_doppler(request):

    # ========================================================
    # TOMAR LOS REGISTROS SEGÚN LOS FILTROS DE LA PANTALLA
    # ========================================================

    registros, _ = obtener_registros_filtrados(request)

    # ========================================================
    # AGRUPAR POR CUIT
    # ========================================================

    empresas = {}

    for registro in registros:

        empresa = None

        if registro.empresa_oferente:
            empresa = registro.empresa_oferente

        elif registro.empresa_proveedor:
            empresa = registro.empresa_proveedor

        if not empresa:
            continue

        cuit = empresa.cuit

        if cuit not in empresas:

            empresas[cuit] = {
                "empresa": empresa,
                "compradores": [],
            }

        if registro.comprador:

            comprador = registro.comprador.strip()

            if (
                comprador
                and comprador
                not in empresas[cuit]["compradores"]
            ):

                empresas[cuit]["compradores"].append(
                    comprador
                )

    # ========================================================
    # CREAR CSV
    # ========================================================

    respuesta = HttpResponse(
        content_type="text/csv; charset=utf-8"
    )

    respuesta["Content-Disposition"] = (
        'attachment; filename="doppler_licitaciones.csv"'
    )

    # BOM para UTF-8
    respuesta.write("\ufeff")

    escritor = csv.writer(
        respuesta,
        delimiter=";",
        lineterminator="\n",
    )

    # ========================================================
    # ENCABEZADO
    # ========================================================

    escritor.writerow([
        "EMAIL",
        "NOMBRE",
        "APELLIDO",
        "APORTE",
        "LOCALIDAD",
        "CLIENTE",
        "estrategia",
        "FECHA_CREACION",
    ])

    fecha_creacion = datetime.now().strftime(
        "%d/%m/%Y"
    )

    # ========================================================
    # EMPRESAS
    # ========================================================

    for datos in empresas.values():

        empresa = datos["empresa"]

        nombre_empresa = (
            empresa.nombre or ""
        ).strip()

        estrategia = armar_estrategia(
            datos["compradores"]
        )

        cliente = nombre_empresa

        # ----------------------------------------------------
        # PERSONA / EMPRESA
        # ----------------------------------------------------
        cuit = str(empresa.cuit or "").strip()

        es_persona = cuit.startswith(
            ("20", "23", "24", "27")
        )

        if es_persona:

            partes = nombre_empresa.split()

            if len(partes) >= 2:

                apellido = partes[-1]

                nombre = " ".join(
                    partes[:-1]
                )

            else:

                nombre = nombre_empresa
                apellido = ""

            aporte = ""

        else:

            nombre = nombre_empresa
            apellido = ""
            aporte = ""

        # ----------------------------------------------------
        # EMAILS
        # ----------------------------------------------------

        emails = [
            empresa.email,
            empresa.email_2,
            empresa.email_3,
        ]

        emails_validos = []

        for email in emails:

            if not email:
                continue

            email = str(email).strip()

            if not email:
                continue

            if email.lower() in [
                e.lower()
                for e in emails_validos
            ]:
                continue

            emails_validos.append(email)

        # ----------------------------------------------------
        # UNA FILA POR EMAIL
        # ----------------------------------------------------

        for email in emails_validos:

            escritor.writerow([
                email,
                nombre,
                apellido,
                aporte,
                "",
                cliente,
                estrategia,
                fecha_creacion,
            ])

    return respuesta

def guardar_ficha_empresa(request, empresa_id):

    if request.method != "POST":
        return redirect("consultar")

    try:
        empresa = Empresa.objects.get(
            id=empresa_id
        )

    except Empresa.DoesNotExist:
        return redirect("consultar")

    empresa.telefono = (
        request.POST.get("telefono") or None
    )

    empresa.email = (
        request.POST.get("email") or None
    )

    empresa.email_2 = (
        request.POST.get("email_2") or None
    )

    empresa.email_3 = (
        request.POST.get("email_3") or None
    )
    empresa.nombre_pila = (
        request.POST.get("nombre_pila") or None
    )
    empresa.comentarios = (
        request.POST.get("comentarios") or None
    )
    empresa.novedades = (
        request.POST.get("novedades") or None
    )
    empresa.tipo_destinatario = (
        "empresa" if request.POST.get("tipo_destinatario") else "persona"
    )
    empresa.save(
        update_fields=[
            "telefono",
            "email",
            "email_2",
            "email_3",
            "comentarios",
            "novedades",
            "tipo_destinatario",
            "nombre_pila",
        ]
    )



    if request.headers.get("X-Requested-With") == "XMLHttpRequest":
        return JsonResponse({
            "ok": True,
            "mensaje": "Información guardada correctamente."
        })

    messages.success(
        request,
        f"Información de {empresa.nombre} actualizada correctamente."
    )

    return redirect(
        f"{reverse('consultar')}?{request.GET.urlencode()}"
    )





def exportar_word_mails(request):

    carta_id = request.GET.get("carta")



    definicion_carta = CartaDefinicion.objects.filter(
        id=carta_id,
        activa=True,
    ).first()

    if not definicion_carta:
        return HttpResponse(
            "La carta seleccionada no existe o está inactiva.",
            status=400,
        )

    carta = str(definicion_carta.codigo)



    print("ID RECIBIDO:", carta_id)
    print("ID DEFINICIÓN:", definicion_carta.id)
    print("CÓDIGO DE LA CARTA:", definicion_carta.codigo)
    print("NOMBRE DE LA CARTA:", definicion_carta.nombre)

    # ========================================================
    # TOMAR LOS REGISTROS SEGÚN LOS FILTROS DE LA PANTALLA
    # ========================================================

    registros, _ = obtener_registros_filtrados(request)

    registros = (
        registros
        .select_related(
            "empresa_oferente",
            "empresa_proveedor",
            "lote",
        )
    )



    # ========================================================
    # RENOVACIONES: BUSCAR CONTRATOS Y SUS PARTICIPANTES
    # ========================================================
    # Inicializar para todas las cartas.
    # Renovaciones reemplaza este diccionario con sus fechas.
    fechas_fin_por_clave = {}
    if definicion_carta and definicion_carta.es_renovacion:

        fecha_desde = definicion_carta.fecha_desde
        fecha_hasta = definicion_carta.fecha_hasta

        # Validar las fechas configuradas en Editar Carta
        if not fecha_desde or not fecha_hasta:
            return HttpResponse(
                "Para generar la carta de renovación, "
                "tenés que configurar las fechas Desde y Hasta.",
                status=400,
            )

        if fecha_desde > fecha_hasta:
            return HttpResponse(
                "La fecha Desde no puede ser posterior "
                "a la fecha Hasta.",
                status=400,
            )

        # 1. Encontrar los registros cuyo contrato vence
        #    dentro del período configurado.
        registros_vencimiento = (
            RegistroLicitacion.objects
            .filter(
                fecha_fin_contrato__range=(
                    fecha_desde,
                    fecha_hasta,
                )
            )
            .exclude(numero_proceso__isnull=True)
            .exclude(numero_proceso="")
            .exclude(numero_renglon__isnull=True)
            .exclude(numero_renglon="")
            .exclude(fecha_apertura__isnull=True)
        )
        print("====================================")
        print("CARTA:", definicion_carta.nombre)
        print("ES RENOVACIÓN:", definicion_carta.es_renovacion)
        print("DESDE:", fecha_desde)
        print("HASTA:", fecha_hasta)
        print("CONTRATOS ENCONTRADOS:", registros_vencimiento.count())
        print("====================================")
        # 2. Obtener las combinaciones exactas:
        #    Proceso + Renglón + Fecha de apertura.
        claves_renovacion = set(
            registros_vencimiento.values_list(
                "numero_proceso",
                "numero_renglon",
                "fecha_apertura",
            ).distinct()
        )

        # 3. Buscar todos los movimientos coincidentes,
        #    SIN filtrar por fecha_fin_contrato.
        filtro_claves = Q(pk__in=[])

        for proceso, renglon, apertura in claves_renovacion:
            filtro_claves |= Q(
                numero_proceso=proceso,
                numero_renglon=renglon,
                fecha_apertura=apertura,
            )

        registros = (
            RegistroLicitacion.objects
            .filter(filtro_claves)
            .select_related(
                "empresa_oferente",
                "empresa_proveedor",
                "lote",
            )
        )

        # Fechas de vencimiento de todas las O/C,
        # aunque la empresa adjudicataria no tenga mail.

        fechas_fin_por_clave = {}

        for registro in registros:
            if registro.numero_oc and registro.fecha_fin_contrato:
                clave = (
                    registro.numero_proceso,
                    registro.numero_renglon,
                    registro.fecha_apertura,
                )

                fecha_actual = fechas_fin_por_clave.get(clave)

                if fecha_actual is None or registro.fecha_fin_contrato > fecha_actual:
                    fechas_fin_por_clave[clave] = registro.fecha_fin_contrato


        # ====================================================
        # GUARDAR EL ADJUDICATARIO DE CADA PROCESO
        # ANTES DE FILTRAR LAS EMPRESAS SELECCIONADAS
        # ====================================================

        adjudicatarios_por_clave = {}

        registros_con_oc = registros.exclude(
            Q(numero_oc__isnull=True) | Q(numero_oc="")
        )

        for registro in registros_con_oc:

            clave = (
                registro.numero_proceso,
                registro.numero_renglon,
                registro.fecha_apertura,
            )

            empresa_ganadora = (
                registro.empresa_proveedor
                or registro.empresa_oferente
            )

            if empresa_ganadora:
                adjudicatarios_por_clave.setdefault(
                    clave, set()
                ).add(empresa_ganadora.nombre or "")





        print("MOVIMIENTOS RECUPERADOS:", registros.count())


        # ====================================================
        # IDENTIFICAR ADJUDICATARIOS DE CADA PROCESO
        # ====================================================

        adjudicatarios_por_clave = {}

        registros_con_oc = (
            registros
            .exclude(Q(numero_oc__isnull=True) | Q(numero_oc=""))
            .select_related(
                "empresa_proveedor",
                "empresa_oferente",
            )
        )

        for registro in registros_con_oc:

            clave = (
                registro.numero_proceso,
                registro.numero_renglon,
                registro.fecha_apertura,
            )

            empresa_ganadora = (
                registro.empresa_proveedor
                or registro.empresa_oferente
            )

            if empresa_ganadora:

                adjudicatarios_por_clave.setdefault(
                    clave, set()
                ).add(empresa_ganadora.nombre or "")



        print(
            "EMPRESAS CON MOVIMIENTOS:",
            registros.values(
                "empresa_oferente_id",
                "empresa_proveedor_id",
            ).distinct().count()
        )

    # ========================================================
    # EXCLUIR EN WORD PROCESOS + RENGLONES
    # YA ADJUDICADOS
    #
    # Si el Proceso + Renglón tiene OC:
    # - la fila que tiene OC se conserva
    # - cualquier otra fila sin OC se excluye
    #   aunque sea de la misma empresa adjudicataria.
    # ========================================================

    mostrar_adjudicados = True

    if not mostrar_adjudicados and carta != "4":
        claves_con_oc = set(
            RegistroLicitacion.objects
            .exclude(
                Q(numero_oc__isnull=True) |
                Q(numero_oc="")
            )
            .exclude(numero_proceso__isnull=True)
            .exclude(numero_proceso="")
            .exclude(numero_renglon__isnull=True)
            .exclude(numero_renglon="")
            .values_list(
                "numero_proceso",
                "numero_renglon",
            )
        )

        ids_a_excluir_word = []

        for registro in registros:

            if registro.numero_oc:
                continue

            if (
                not registro.numero_proceso
                or not registro.numero_renglon
            ):
                continue

            clave = (
                registro.numero_proceso,
                registro.numero_renglon,
            )

            if clave in claves_con_oc:
                ids_a_excluir_word.append(
                    registro.id
                )

        if ids_a_excluir_word:
            registros = registros.exclude(
                id__in=ids_a_excluir_word
            )

            
    # ========================================================
    # EMPRESAS SELECCIONADAS PARA LA PLANILLA DE ENVÍOS
    # ========================================================

    empresa_ids = request.GET.getlist(
        "empresa_ids"
    )

    prima_minima_pesos = Decimal(
        request.GET.get(
            "prima_minima_pesos",
            "18000"
        )
    )

    tc = Decimal(
        request.GET.get(
            "tc",
            "1510"
        )
    )


    if empresa_ids:

        # Solamente empresas que todavía tienen
        # al menos un registro después de aplicar
        # los filtros de Word.
        empresas_con_registros_ids = set()

        for registro in registros:


            if registro.empresa_oferente_id:
                empresas_con_registros_ids.add(registro.empresa_oferente_id)

            if registro.empresa_proveedor_id:
                empresas_con_registros_ids.add(registro.empresa_proveedor_id)
                
        empresas_para_registro = (
            Empresa.objects
            .filter(
                id__in=empresa_ids
            )
            .filter(
                id__in=empresas_con_registros_ids
            )
            .order_by("nombre")
        )

    else:
        empresas_para_registro = None












    # ========================================================
    # FILTRO ADICIONAL: EMPRESAS SELECCIONADAS PARA WORD
    # ========================================================

    empresa_ids = request.GET.getlist("empresa_ids")

    if empresa_ids:

        registros = registros.filter(
            Q(
                empresa_oferente_id__in=empresa_ids
            )
            |
            Q(
                empresa_proveedor_id__in=empresa_ids
            )
        )



    # ====================================================
    # ASIGNAR NOMBRE DEL ADJUDICATARIO A CADA REGISTRO
    # ====================================================

    if definicion_carta and definicion_carta.es_renovacion:

        for registro in registros:

            clave = (
                registro.numero_proceso,
                registro.numero_renglon,
                registro.fecha_apertura,
            )

            registro.nombre_adjudicatario = ", ".join(
                sorted(
                    adjudicatarios_por_clave.get(clave, set())
                )
            )


        
    # ========================================================
    # COMPETIDORES POR PROCESO + RENGLÓN
    # ========================================================

    competidores_por_clave = {}
    # Asociar el adjudicatario a cada movimiento,
    # aunque la empresa ganadora no esté seleccionada.

    if definicion_carta.es_renovacion:

        for registro in registros:

            clave = (
                registro.numero_proceso,
                registro.numero_renglon,
                registro.fecha_apertura,
            )

            registro.nombre_adjudicatario = ", ".join(
                sorted(
                    adjudicatarios_por_clave.get(clave, set())
                )
            )



    claves_consulta = set(
        registros
        .exclude(numero_proceso__isnull=True)
        .exclude(numero_proceso="")
        .exclude(numero_renglon__isnull=True)
        .values_list(
            "numero_proceso",
            "numero_renglon",
        )
    )

    if claves_consulta:

        registros_competidores = (
            RegistroLicitacion.objects
            .filter(
                numero_proceso__in=[
                    clave[0]
                    for clave in claves_consulta
                ],
                numero_renglon__in=[
                    clave[1]
                    for clave in claves_consulta
                ],
            )
            .select_related(
                "empresa_oferente",
                "empresa_proveedor",
            )
        )

        for otro in registros_competidores:

            clave = (
                otro.numero_proceso,
                otro.numero_renglon,
            )

            if clave not in claves_consulta:
                continue

            empresa = None

            if otro.empresa_oferente:
                empresa = otro.empresa_oferente

            elif otro.empresa_proveedor:
                empresa = otro.empresa_proveedor

            if not empresa:
                continue

            if clave not in competidores_por_clave:
                competidores_por_clave[clave] = {}


            if empresa.tipo_destinatario == "empresa":
                nombre_competidor = (
                    empresa.nombre_pila                    
                )
            else:
                nombre_competidor = empresa.nombre

            competidores_por_clave[
                clave
            ][empresa.cuit] = nombre_competidor
    # ========================================================
    # ASIGNAR COMPETIDORES A CADA REGISTRO
    # ========================================================

    for registro in registros:

        clave = (
            registro.numero_proceso,
            registro.numero_renglon,
        )

        empresas_competidoras = (
            competidores_por_clave.get(
                clave,
                {}
            )
        )

        # ----------------------------------------------------
        # Identificar la empresa de esta fila
        # ----------------------------------------------------

        cuit_actual = None

        if registro.empresa_oferente:
            cuit_actual = (
                registro.empresa_oferente.cuit
            )

        elif registro.empresa_proveedor:
            cuit_actual = (
                registro.empresa_proveedor.cuit
            )

        # ----------------------------------------------------
        # Excluir la propia empresa
        # ----------------------------------------------------

        nombres = [
            nombre
            for cuit, nombre
            in empresas_competidoras.items()
            if cuit != cuit_actual
        ]


        registro.competidores = " ; ".join(
            sorted(
                (nombre for nombre in nombres if nombre),
                key=str.lower
            )
        )



    # ========================================================
    # AGRUPAR POR EMPRESA
    # ========================================================

    empresas = {}


    for registro in registros:

        empresas_del_registro = []

        if registro.empresa_oferente:
            empresas_del_registro.append(
                registro.empresa_oferente
            )

        # En las renovaciones hay que asociar el movimiento
        # tanto al oferente como al proveedor.
        if (
            registro.empresa_proveedor
            and (
                (definicion_carta and definicion_carta.es_renovacion)
                or carta == "4"
                or not registro.empresa_oferente
            )
        ):
            empresas_del_registro.append(
                registro.empresa_proveedor
            )

        for empresa in empresas_del_registro:

            # Si se seleccionaron empresas para el Word,
            # incluir únicamente esas empresas.
            if empresa_ids and str(empresa.id) not in empresa_ids:
                continue

            if empresa.id not in empresas:
                empresas[empresa.id] = {
                    "empresa": empresa,
                    "registros": [],
                }

            empresas[empresa.id]["registros"].append(
                registro
            )


    # ========================================================
    # ORDENAR EMPRESAS
    # ========================================================

    empresas_ordenadas = sorted(
        empresas.values(),
        key=lambda x: (
            x["empresa"].nombre or ""
        ).lower()
    )

    empresas_con_registros = [
        (
            datos["empresa"],
            datos["registros"],
        )
        for datos in empresas_ordenadas
    ]

    # ========================================================
    # DATOS DE COTIZACIÓN
    # ========================================================

    prima_minima_pesos = Decimal(
        request.GET.get(
            "prima_minima_pesos",
            "18000"
        )
    )

    tc = Decimal(
        request.GET.get(
            "tc",
            "1510"
        )
    )


    # ========================================================
    # GENERAR WORD
    # ========================================================

    # La definición ya fue obtenida al comienzo de la función.
    # "carta" ya contiene su código.

    if definicion_carta:
        imprimir_movimientos = definicion_carta.incluir_movimientos
        incluir_cotizacion = definicion_carta.incluir_cotizacion
    else:
        imprimir_movimientos = (
            request.GET.get("imprimir_movimientos", "0") == "1"
        )
        incluir_cotizacion = False


    fecha_desde = request.GET.get("fechaDesdeVencimiento", "")
    fecha_hasta = request.GET.get("fechaHastaVencimiento", "")

    buffer = generar_word_mails(
        empresas_con_registros,
        empresas_para_registro=empresas_para_registro,
        fecha_envio=date.today().strftime("%d/%m/%Y"),
        prima_minima_pesos=prima_minima_pesos,
        tc=tc,
        carta=carta,
        imprimir_movimientos=imprimir_movimientos,
        incluir_cotizacion=incluir_cotizacion,
        fecha_desde=fecha_desde,
        fecha_hasta=fecha_hasta,
        fechas_fin_por_clave=fechas_fin_por_clave,
    )



    respuesta = HttpResponse(
        buffer.getvalue(),
        content_type=(
            "application/vnd.openxmlformats-officedocument."
            "wordprocessingml.document"
        )
    )

    respuesta["Content-Disposition"] = (
        'attachment; '
        'filename="mails_licitaciones.docx"'
    )

    return respuesta


from django.db.models import Count
from django.shortcuts import render


def seguimiento_cartas(request):

    empresas = (
        Empresa.objects
        .all()
        .order_by("nombre")
    )

    # Se muestran TODOS los eventos del flujo.
    seguimientos = (
        SeguimientoCartasFlow.objects
        .select_related("empresa", "carta")
        .order_by(
            "empresa__nombre",
            "fecha_envio",
            "id",
        )
    )

    # Total de movimientos registrados.
    total_movimientos = seguimientos.count()

    # Cantidad de movimientos agrupados por la carta que se muestra
    # en la tabla. Los registros sin carta se agrupan por evento.
    resumen_eventos = (
        seguimientos
        .values("carta__nombre")
        .annotate(cantidad=Count("id"))
        .order_by("carta__nombre")
    )

    # Cartas configuradas y activas, ordenadas por nombre.



    cartas_activas = (
        CartaDefinicion.objects
        .filter(activa=True)
        .prefetch_related("condiciones")
        .order_by("nombre")
    )

    for carta in cartas_activas:
        print(f"\nCARTA: {carta.nombre} | CÓDIGO: {carta.codigo} | ID: {carta.id}")

        for condicion in carta.condiciones.all():
            print(
                f"    {condicion.tipo} -> "
                f"{condicion.codigo_evento}"
            )

    return render(
        request,
        "InfEje/seguimiento_cartas.html",
        {
            "empresas": empresas,
            "seguimientos": seguimientos,
            "total_movimientos": total_movimientos,
            "resumen_eventos": resumen_eventos,
            "cartas_activas": cartas_activas,
        }
    )


def exportar_excel_seguimiento_cartas(request):

    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
    from django.http import HttpResponse


    # =========================================================
    # TODOS LOS EVENTOS Y CARTAS CONFIGURADAS
    # =========================================================

    seguimientos = (
        SeguimientoCartasFlow.objects
        .select_related("empresa", "carta")
        .order_by("empresa__nombre", "id")
    )

    cartas_definidas = list(
        CartaDefinicion.objects
        .prefetch_related("condiciones")
        .order_by("nombre")
    )

    # Relacionar los códigos de evento con las cartas configuradas.
    cartas_por_evento = {}

    for carta_def in cartas_definidas:
        for condicion in carta_def.condiciones.all():
            if condicion.tipo == "incluir":
                cartas_por_evento.setdefault(
                    condicion.codigo_evento,
                    carta_def
                )

    def obtener_carta_registro(registro):
        # Si el movimiento tiene una carta asociada, usarla.
        if registro.carta_id and registro.carta:
            return registro.carta

        # Para movimientos anteriores sin carta asociada,
        # buscar la definición mediante sus condiciones.
        return cartas_por_evento.get(registro.evento)

    # =========================================================
    # AGRUPAR POR PROVEEDOR
    # =========================================================

    proveedores = {}

    for seguimiento in seguimientos:
        proveedores.setdefault(
            seguimiento.empresa_id, []
        ).append(seguimiento)

    # =========================================================
    # CLASIFICAR PROVEEDORES
    # =========================================================
    # =========================================================
    # CLASIFICAR PROVEEDORES SEGÚN LA ÚLTIMA CARTA ENVIADA
    # =========================================================


    # ============================================================
    # CLASIFICAR PROVEEDORES SEGÚN LA ÚLTIMA CARTA
    # ============================================================

    destinos_excel = {
        (carta.agrupacion_destino or "demas").strip().lower()
        for carta in cartas_definidas
    }
    destinos_excel.add("demas")

    grupos_por_destino = {
        destino: [] for destino in destinos_excel
    }

    for empresa_id, registros in proveedores.items():

        # Conservar todos los movimientos del proveedor
        registros = sorted(
            registros,
            key=lambda r: (
                r.fecha_envio is None,
                r.fecha_envio,
                r.id
            )
        )

        # Buscar el último movimiento enviado que tenga una carta identificada
        registros_con_fecha = [
            registro
            for registro in registros
            if registro.fecha_envio is not None
            and obtener_carta_registro(registro) is not None
        ]

        if registros_con_fecha:
            ultimo_registro = registros_con_fecha[-1]
            ultima_carta = obtener_carta_registro(ultimo_registro)

            destino = (
                ultima_carta.agrupacion_destino or "demas"
            ).strip().lower()
        else:
            destino = "demas"

        # Si el destino no existe, enviar a Demás
        if destino not in grupos_por_destino:
            destino = "demas"

        # Se guarda el proveedor con TODOS sus movimientos
        grupos_por_destino[destino].append(registros)
 

    # =========================================================
    # CREAR EXCEL
    # =========================================================



    wb = Workbook()

    # Destinos que se utilizan en el Excel.
    destinos_excel = {
        (carta.agrupacion_destino or "demas").strip().lower()
        for carta in cartas_definidas
    }

    destinos_excel.add("demas")

    # Relacionar cada destino con su pestaña.
    hojas_excel = {}

    hoja_inicial = wb.active
    wb.remove(hoja_inicial)

    for destino in sorted(destinos_excel):

        if destino == "demas":
            nombre_hoja = "Demás"
        else:

            carta_destino = next(
                (
                    carta
                    for carta in cartas_definidas
                    if (carta.codigo or "").strip().lower() == destino
                ),
                None
            )

            if carta_destino:
                nombre_hoja = carta_destino.nombre[:31]
            else:
                nombre_hoja = destino[:31]

        ws = wb.create_sheet(nombre_hoja)
        hojas_excel[destino] = ws


    # =========================================================
    # ESTILOS
    # =========================================================

    fuente_titulo = Font(
        bold=True
    )

    borde_separador = Border(
        bottom=Side(
            style="thin"
        )
    )

    # =========================================================
    # FUNCIÓN PARA ESCRIBIR CADA PESTAÑA
    # =========================================================


    def escribir_pestana(ws, grupos, titulo, resumen=False):
        # Título en A1
        celda_titulo = ws["A1"]
        celda_titulo.value = titulo
        celda_titulo.font = Font(bold=True)


        # Borde superior e inferior desde A hasta F
        borde_titulo = Border(
            top=Side(style="medium"),
            bottom=Side(style="medium")
        )

        for columna in range(1, 6):
            ws.cell(
                row=1,
                column=columna
            ).border = borde_titulo


        # Resumen solamente para la pestaña Demás


        # Resumen solamente para la pestaña Demás
        if resumen:

            total_proveedores = len(grupos)

            ws["A2"] = "Proveedores"
            ws["B2"] = total_proveedores

            fila_resumen = 3

            # Mostrar únicamente las cartas que tienen movimientos,
            # con sus nombres reales y cantidades.
            for carta_def in cartas_definidas:

                cantidad = sum(
                    1
                    for registros in grupos
                    for registro in registros
                    if (
                        (carta_registro := obtener_carta_registro(registro))
                        is not None
                        and carta_registro.pk == carta_def.pk
                    )
                )

                if cantidad:
                    ws.cell(
                        row=fila_resumen,
                        column=1,
                        value=carta_def.nombre
                    )
                    ws.cell(
                        row=fila_resumen,
                        column=2,
                        value=cantidad
                    )
                    fila_resumen += 1

            for fila_resumen_estilo in range(2, fila_resumen):
                for columna in (1, 2):
                    celda = ws.cell(
                        row=fila_resumen_estilo,
                        column=columna
                    )
                    celda.font = Font(bold=True)
                    celda.alignment = Alignment(horizontal="left")

            # Dejar una fila vacía antes de los encabezados.
            fila = fila_resumen + 1

        else:
            fila = 3

        encabezados = [
            "Empresa",
            "Evento",
            "Fecha envío",
            "Fecha respuesta",
            "Teléfono/Mails/Provincia",
        ]


        borde_encabezado = Border(
            top=Side(style="medium"),
            bottom=Side(style="medium")
        )

        for columna, encabezado in enumerate(encabezados, start=1):

            celda = ws.cell(
                row=fila,
                column=columna,
                value=encabezado
            )

            celda.font = fuente_titulo
            celda.border = borde_encabezado


        fila += 1

        # -----------------------------------------
        # PROVEEDORES
        # -----------------------------------------

        for registros in grupos:

            # -----------------------------------------
            # IMPRIMIR TODAS LAS CARTAS DEL PROVEEDOR
            # -----------------------------------------

            for registro in registros:

                ws.cell(
                    row=fila,
                    column=1,
                    value=registro.empresa.nombre
                )

                ws.cell(
                    row=fila,
                    column=2,
                    value=(
                        registro.carta.nombre
                        if registro.carta
                        else registro.evento
                    )
                )


                fecha_envio = registro.fecha_envio
                fecha_respuesta = registro.fecha_respuesta

                celda_fecha_envio = ws.cell(
                    row=fila,
                    column=3,
                    value=fecha_envio
                )

                celda_fecha_respuesta = ws.cell(
                    row=fila,
                    column=4,
                    value=fecha_respuesta
                )

                if fecha_envio is not None:
                    celda_fecha_envio.number_format = "dd/mm/yyyy"

                if fecha_respuesta is not None:
                    celda_fecha_respuesta.number_format = "dd/mm/yyyy"

                fila += 1

            # -----------------------------------------
            # CONTACTOS: UNA SOLA FILA DESPUÉS DE TODAS LAS CARTAS
            # -----------------------------------------

            empresa = registros[0].empresa

            contactos = [
                empresa.telefono,
                empresa.email,
                empresa.email_2,
                empresa.email_3,
                empresa.provincia,
            ]


            # Datos de WEB: agregar solo si tiene valor
            if empresa.datos_web is not None:
                contactos.append(
                    empresa.get_datos_web_display()
                )

            contactos = [
                str(dato).strip()
                for dato in contactos
                if dato and str(dato).strip()
            ]

            celda_contactos = ws.cell(
                row=fila,
                column=5,
                value="\n".join(contactos)
            )

            celda_contactos.alignment = Alignment(
                vertical="top",
                wrap_text=True
            )

            # Datos de WEB en rojo
            if empresa.datos_web is not None:
                celda_contactos.font = Font(color="FF0000")

            fila += 1


            # -----------------------------------------
            # LÍNEA ENTRE PROVEEDORES
            # -----------------------------------------

            for columna in range(1, 6):
                ws.cell(
                    row=fila,
                    column=columna
                ).border = borde_separador

            fila += 1

        # -----------------------------------------
        # ANCHO DE COLUMNAS
        # -----------------------------------------


        anchos = {
            "A": 35,
            "B": 18,
            "C": 15,
            "D": 18,
            "E": 45,
        }

        for columna, ancho in anchos.items():

            ws.column_dimensions[
                columna
            ].width = ancho

    # =========================================================
    # ESCRIBIR LAS PESTAÑAS DINÁMICAS
    # =========================================================

    fecha_informe = date.today().strftime("%d/%m/%Y")


    for destino, ws in hojas_excel.items():

        grupos = grupos_por_destino.get(destino, [])

        if destino == "demas":
            titulo = "Demás"
            resumen = True

        else:
            carta_destino = next(
                (
                    carta for carta in cartas_definidas
                    if (carta.codigo or "").strip().lower() == destino
                ),
                None
            )

            titulo = (
                carta_destino.nombre
                if carta_destino
                else destino
            )
            resumen = False
            
        escribir_pestana(
            ws,
            grupos,
            titulo,
            resumen=resumen
        )


    # =========================================================
    # RESPUESTA
    # =========================================================

    respuesta = HttpResponse(
        content_type=(
            "application/vnd.openxmlformats-officedocument."
            "spreadsheetml.sheet"
        )
    )



    respuesta[
        "Content-Disposition"
    ] = (
        'attachment; '
        f'filename="Licitaciones-Informe {date.today().strftime("%Y-%m-%d")}.xlsx"'
    )


    wb.save(
        respuesta
    )

    return respuesta



@require_POST
def aplicar_cartas_enviadas(request):

    try:
        print("========== APLICAR CARTAS ENVIADAS ==========")
        datos = json.loads(request.body)
        envios = datos.get("envios", [])




        carta_valor = datos.get("carta")

        carta_obj = None

        if carta_valor:
            try:
                carta_obj = CartaDefinicion.objects.filter(
                    id=int(carta_valor)
                ).first()
            except (ValueError, TypeError):
                carta_obj = None


            # Si no existe ese código, el selector puede haber enviado el ID.
            if carta_obj is None and str(carta_valor).isdigit():
                carta_obj = CartaDefinicion.objects.filter(
                    id=int(carta_valor)
                ).first()


                
        if not envios:
            return JsonResponse(
                {
                    "ok": False,
                    "error": "No hay eventos para aplicar."
                },
                status=400
            )

        cantidad = 0

        for envio in envios:

            empresa_id = envio.get("empresa_id")
            evento = envio.get("evento")
            fecha_texto = envio.get("fecha")

            if not empresa_id or not evento or not fecha_texto:
                continue

            try:
                fecha = datetime.strptime(
                    fecha_texto,
                    "%Y-%m-%d"
                ).date()

            except (ValueError, TypeError):
                continue

            empresa = Empresa.objects.filter(
                id=empresa_id
            ).first()

            if not empresa:
                continue
            print("CARTA RECIBIDA:", carta_valor)
            print("CARTA ENCONTRADA:", carta_obj)
            print("APLICANDO EVENTO:", empresa.id, evento, fecha)
            SeguimientoCartasFlow.objects.create(
                empresa=empresa,
                carta=carta_obj,
                evento=evento,
                fecha_envio=fecha,
            )
            cantidad += 1

        if cantidad == 0:
            return JsonResponse(
                {
                    "ok": False,
                    "error": "No se pudo registrar ningún evento."
                },
                status=400
            )

        return JsonResponse(
            {
                "ok": True,
                "cantidad": cantidad
            }
        )

    except Exception as e:

        print(
            "ERROR APLICAR EVENTO CARTA:",
            e
        )

        return JsonResponse(
            {
                "ok": False,
                "error": str(e)
            },
            status=500
        )







@require_POST
def guardar_seguimiento_carta(request):
    """
    Crea nuevos eventos en el historial del flujo.

    Cada cambio de etapa agrega un nuevo registro.
    Nunca se modifica el evento anterior.
    """

    try:
        datos = json.loads(request.body)

        seguimientos = datos.get("seguimientos", [])

        if not seguimientos:
            return JsonResponse(
                {
                    "ok": False,
                    "error": "No hay eventos para guardar."
                },
                status=400
            )

        cantidad = 0

        for dato in seguimientos:
            empresa_id = dato.get("empresa_id")
            evento = dato.get("evento")

            if not empresa_id or not evento:
                continue

            empresa = Empresa.objects.filter(
                id=empresa_id
            ).first()

            if not empresa:
                continue

            fecha_envio = None
            fecha_texto = dato.get("fecha")

            if fecha_texto:
                try:
                    fecha_envio = datetime.strptime(
                        fecha_texto,
                        "%Y-%m-%d"
                    ).date()
                except (ValueError, TypeError):
                    fecha_envio = None
            print("APLICANDO EVENTO:", empresa.id, evento, fecha)
            SeguimientoCartasFlow.objects.create(
                empresa=empresa,
                evento=evento,
                fecha_envio=fecha_envio,
                acciones=dato.get("acciones") or None,
            )

            cantidad += 1

        if cantidad == 0:
            return JsonResponse(
                {
                    "ok": False,
                    "error": "No se pudo guardar ningún evento."
                },
                status=400
            )

        return JsonResponse(
            {
                "ok": True,
                "cantidad": cantidad
            }
        )

    except Exception as e:
        print(
            "ERROR GUARDAR SEGUIMIENTO:",
            e
        )

        return JsonResponse(
            {
                "ok": False,
                "error": str(e)
            },
            status=500
        )


@require_POST
def eliminar_seguimiento_carta(request):

    try:

        datos = json.loads(request.body)
        ids = datos.get("ids", [])

        if not ids:
            return JsonResponse({
                "ok": False,
                "error": "No hay cartas seleccionadas."
            }, status=400)

        SeguimientoCartasFlow.objects.filter(
            id__in=ids
        ).delete()

        return JsonResponse({
            "ok": True
        })

    except Exception as e:

        return JsonResponse(
            {
                "ok": False,
                "error": str(e)
            },
            status=500
        )

@xframe_options_sameorigin

def editar_carta(request):

    codigo_carta = (
        request.POST.get("carta")
        or request.GET.get("carta")
        or "1"
    )


    definicion_id = (
        request.POST.get("definicion_id")
        or request.GET.get("definicion_id")
    )

    if definicion_id in ("None", "null", ""):
        definicion_id = None
    # ------------------------------------------------------------
    # TIPO DE CARTA: EMPRESA, MUJER U HOMBRE
    # ------------------------------------------------------------

    destinatario_vista = (
        request.POST.get("destinatario_vista")
        or request.GET.get("destinatario_vista")
        or "empresa"
    )

    if destinatario_vista == "mujer":
        tipo_destinatario = "persona"
        genero = "mujer"
    elif destinatario_vista == "hombre":
        tipo_destinatario = "persona"
        genero = "hombre"
    else:
        destinatario_vista = "empresa"
        tipo_destinatario = "empresa"
        genero = None

    tipo_plantilla = destinatario_vista

    # ------------------------------------------------------------
    # EMPRESA PARA VISTA PREVIA
    # ------------------------------------------------------------

    empresas = Empresa.objects.all().order_by("nombre")

    empresa_id = (
        request.GET.get("empresa_id")
        or request.POST.get("empresa_id")
    )

    empresa_seleccionada = None

    if empresa_id:
        empresa_seleccionada = Empresa.objects.filter(
            pk=empresa_id
        ).first()

    # ------------------------------------------------------------
    # DEFINICIÓN SELECCIONADA
    # ------------------------------------------------------------

    definicion = None

    if codigo_carta != "__nueva__":
        definicion = CartaDefinicion.objects.filter(
            codigo=codigo_carta
        ).first()

        if definicion is None and definicion_id:
            definicion = CartaDefinicion.objects.filter(
                pk=definicion_id,
                codigo=codigo_carta
            ).first()


    # Si una definición anterior no tenía código, asignarle uno.
    if definicion and not definicion.codigo:
        definicion.codigo = f"CARTA_{definicion.pk}"
        definicion.save(update_fields=["codigo"])

    # ------------------------------------------------------------
    # CARGAR LA PLANTILLA PARA LA VISTA ACTUAL
    # ------------------------------------------------------------

    codigo_plantilla = (
        str(definicion.codigo)
        if definicion and definicion.codigo
        else str(codigo_carta)
    )


    plantilla = CartaPlantilla.objects.filter(
        carta=codigo_plantilla,
        tipo_destinatario=tipo_plantilla,
    ).first()


    # Si todavía no existe, preparar una instancia vacía
    # sin crear un registro en la base de datos.
    if plantilla is None:

        plantilla = CartaPlantilla(
            carta=codigo_plantilla,
            tipo_destinatario=tipo_plantilla,
        )



    # ------------------------------------------------------------
    # ELIMINAR CARTA PERSONALIZADA
    # ------------------------------------------------------------

    if (
        request.method == "POST"
        and request.POST.get("accion") == "eliminar"
    ):
        try:
            definicion_eliminar = definicion

            # Buscar por ID si no se encontró por código.
            if definicion_eliminar is None and definicion_id:
                definicion_eliminar = CartaDefinicion.objects.filter(
                    pk=definicion_id
                ).first()

            codigos_protegidos = {
                "1", "2", "3",
                *[f"R{i}" for i in range(1, 13)],
                "Fin", "Click",
            }

            if definicion_eliminar is None:
                messages.error(
                    request,
                    "No se encontró la carta que querés eliminar."
                )

            elif (
                not definicion_eliminar.codigo
                or definicion_eliminar.codigo in codigos_protegidos
            ):
                messages.error(
                    request,
                    "No se puede eliminar una carta predefinida."
                )

            else:
                with transaction.atomic():
                    codigo_eliminar = definicion_eliminar.codigo

                    # Las plantillas guardan el código como texto.
                    CartaPlantilla.objects.filter(
                        carta=str(codigo_eliminar)
                    ).delete()

                    # Las condiciones se eliminan por CASCADE.
                    definicion_eliminar.delete()

                messages.success(
                    request,
                    "La carta y sus plantillas se eliminaron correctamente."
                )

        except Exception as error:
            messages.error(
                request,
                f"No se pudo eliminar la carta: {error}"
            )

        return redirect(
            f"/editar-carta/?carta=1"
            f"&empresa_id={empresa_id or ''}"
            f"&destinatario_vista={destinatario_vista}"
        )




    # ------------------------------------------------------------
    # GUARDAR
    # ------------------------------------------------------------

    if request.method == "POST":

        nombre = (request.POST.get("nombre") or "").strip()
        codigo = (request.POST.get("codigo") or "").strip()

        fecha_desde_texto = request.POST.get("fecha_desde") or ""
        fecha_hasta_texto = request.POST.get("fecha_hasta") or ""

        fecha_desde = (
            parse_date(fecha_desde_texto)
            if fecha_desde_texto else None
        )

        fecha_hasta = (
            parse_date(fecha_hasta_texto)
            if fecha_hasta_texto else None
        )

        es_nueva = codigo_carta == "__nueva__"

        if es_nueva and not nombre:
            messages.error(
                request,
                "Ingresá el nombre de la nueva carta."
            )

        elif (
            (fecha_desde_texto and not fecha_desde)
            or (fecha_hasta_texto and not fecha_hasta)
        ):
            messages.error(
                request,
                "Ingresá fechas válidas."
            )

        elif (
            fecha_desde
            and fecha_hasta
            and fecha_desde > fecha_hasta
        ):
            messages.error(
                request,
                "La fecha Desde no puede ser posterior a Hasta."
            )

        else:
            try:
                with transaction.atomic():

                    # Crear o actualizar la definición.
                    if definicion is None:
                        definicion = CartaDefinicion()
                        # Si se está guardando una carta predefinida (1, 2, 3, R1...)
                        # usar ese mismo código. Si se genera CARTA_<id>, al volver
                        # a buscarla el selector no encuentra la configuración guardada.
                        if not es_nueva and codigo_carta:
                            definicion.codigo = str(codigo_carta)
                            nombres_base = {
                                "1": "Carta 1. Presentación",
                                "2": "Carta 2. Simulación",
                                "3": "Carta 3. Invitación",
                                "Fin": "Fin",
                                "Click": "Click",
                            }
                            if str(codigo_carta).startswith("R") and str(codigo_carta)[1:].isdigit():
                                definicion.nombre = f"Renov {int(str(codigo_carta)[1:]):02d}"
                            else:
                                definicion.nombre = nombres_base.get(str(codigo_carta), str(codigo_carta))

                    if nombre:
                        definicion.nombre = nombre

                    if codigo:
                        definicion.codigo = codigo

                    definicion.tipo_destinatario = tipo_destinatario
                    definicion.genero = genero

                    definicion.incluir_movimientos = (
                        request.POST.get("incluir_movimientos") == "on"
                    )

                    definicion.incluir_cotizacion = (
                        request.POST.get("incluir_cotizacion") == "on"
                    )

                    definicion.requiere_email = (
                        request.POST.get("requiere_email") == "on"
                    )

                    if request.method == "POST" and definicion:
                        definicion.todos_proveedores = (
                            request.POST.get("todos_proveedores") == "on"
                        )

                    definicion.es_renovacion = (
                        request.POST.get("es_renovacion") == "on"
                    )


                    definicion.agrupacion_destino = (
                        request.POST.get("agrupacion_destino", "demas")
                    )

                    definicion.fecha_desde = fecha_desde
                    definicion.fecha_hasta = fecha_hasta

                    # En una carta nueva queda activa por defecto.
                    definicion.activa = (
                        request.POST.get("activa") == "on"
                        if "activa" in request.POST
                        else es_nueva
                    )






                    definicion.save()

                    if not definicion.codigo:
                        definicion.codigo = (
                            f"CARTA_{definicion.pk}"
                        )
                        definicion.save(update_fields=["codigo"])

                    # ------------------------------------------------
                    # GUARDAR CONDICIONES
                    # Solo si el formulario contiene esos campos.
                    # ------------------------------------------------

                    if "condiciones_presentes" in request.POST:

                        incluir = request.POST.getlist(
                            "condicion_incluir"
                        )

                        excluir = request.POST.getlist(
                            "condicion_excluir"
                        )

                        definicion.condiciones.all().delete()

                        condiciones = set()

                        for evento in incluir:
                            evento = evento.strip()
                            if evento:
                                condiciones.add(("incluir", evento))

                        for evento in excluir:
                            evento = evento.strip()
                            if evento:
                                condiciones.add(("excluir", evento))

                        for tipo_condicion, evento in sorted(condiciones):
                            CartaCondicion.objects.create(
                                carta=definicion,
                                tipo=tipo_condicion,
                                codigo_evento=evento,
                            )

                    # ------------------------------------------------
                    # GUARDAR ASUNTO Y CONTENIDO DE LA PLANTILLA
                    # ------------------------------------------------


                    plantilla, _ = CartaPlantilla.objects.get_or_create(
                        carta=str(definicion.codigo),
                        tipo_destinatario=tipo_plantilla,
                    )

                    plantilla.asunto = (
                        request.POST.get("asunto") or ""
                    )

                    plantilla.contenido_html = (
                        request.POST.get("contenido_html") or ""
                    )

                    plantilla.save()



                return redirect(
                    f"/editar-carta/?carta={definicion.codigo}"
                    f"&definicion_id={definicion.pk}"
                    f"&empresa_id={empresa_id or ''}"
                    f"&destinatario_vista={destinatario_vista}"
                )

            except Exception as error:
                messages.error(
                    request,
                    f"No se pudo guardar la carta: {error}"
                )

    # ------------------------------------------------------------
    # LISTAS DE LOS COMBOS Y CARTAS
    # ------------------------------------------------------------


    cartas_definidas = sorted(
        list(
            CartaDefinicion.objects
            .exclude(codigo__isnull=True)
            .exclude(codigo="")
            .values("codigo", "nombre")
        ),
        key=lambda carta: carta["nombre"].casefold()
    )

    # NOMBRE COMPLETO DE LA CARTA SELECCIONADA
    nombre_carta = next(
        (
            item["nombre"]
            for item in cartas_definidas
            if item["codigo"] == codigo_carta
        ),
        codigo_carta
    )

    # ------------------------------------------------------------
    # NOMBRE COMPLETO DE LA CARTA SELECCIONADA
    # ------------------------------------------------------------

    nombre_carta = next(
        (
            item["nombre"]
            for item in cartas_definidas
            if item["codigo"] == codigo_carta
        ),
        codigo_carta
    )

    # ------------------------------------------------------------
    # OPCIONES PARA LOS COMBOS INCLUIR Y EXCLUIR
    # ------------------------------------------------------------

    opciones_condicion = list(
        CartaDefinicion.objects
        .filter(activa=True)
        .order_by("nombre")
        .values_list("id", "nombre")
    )

    opciones_condicion = [
        {
            "codigo": str(carta_id),
            "nombre": nombre,
        }
        for carta_id, nombre in opciones_condicion
    ]

    incluir_seleccionados = set()
    excluir_seleccionados = set()

    if definicion:
        incluir_seleccionados = set(
            definicion.condiciones.filter(tipo="incluir")
            .values_list("codigo_evento", flat=True)
        )

        excluir_seleccionados = set(
            definicion.condiciones.filter(tipo="excluir")
            .values_list("codigo_evento", flat=True)
        )

    # ------------------------------------------------------------
    # MOSTRAR PANTALLA
    # ------------------------------------------------------------
    
    return render(
        request,
        "InfEje/editar_carta.html",
        {
            "plantilla": plantilla,
            "empresas": empresas,
            "empresa_seleccionada": empresa_seleccionada,
            "definicion": definicion,


            "puede_eliminar": (
                bool(definicion and definicion.codigo)
                and definicion.codigo not in {
                    "1", "2", "3",
                    *[f"R{i}" for i in range(1, 13)],
                    "Fin", "Click",
                }
            ),



            "cartas_definidas": cartas_definidas,
            "condiciones": (
                definicion.condiciones.all()
                if definicion else []
            ),
            "opciones_condicion": opciones_condicion,
            "incluir_seleccionados": incluir_seleccionados,
            "excluir_seleccionados": excluir_seleccionados,
            "es_carta_nueva": codigo_carta == "__nueva__",
            "destinatario_vista": destinatario_vista,
            "codigo_carta": codigo_carta,
            "nombre_carta": nombre_carta,



            
        }
    )


def obtener_plantilla_carta(request, carta, tipo_destinatario):

    tipo = (
        request.GET.get("destinatario_vista")
        or request.POST.get("destinatario_vista")
        or tipo_destinatario
    )

    if tipo not in ("empresa", "mujer", "hombre"):
        return JsonResponse(
            {"error": "Tipo de destinatario inválido."},
            status=400,
        )

    plantilla = CartaPlantilla.objects.filter(
        carta=str(carta),
        tipo_destinatario=tipo,
    ).first()

    if not plantilla:
        return JsonResponse(
            {"error": "No existe una plantilla para esa carta y destinatario."},
            status=404,
        )

    return JsonResponse({
        "asunto": plantilla.asunto or "",
        "contenido_html": plantilla.contenido_html or "",
    })



@require_POST
def guardar_plantilla_carta(request):

    try:
        datos = json.loads(request.body)

        carta = str(datos.get("carta"))
        tipo = datos.get("destinatario_vista")

        if tipo not in ("empresa", "mujer", "hombre"):
            return JsonResponse({
                "ok": False,
                "error": "Tipo de destinatario inválido."
            }, status=400)

        asunto = datos.get("asunto") or ""
        contenido_html = datos.get("contenido_html") or ""

        plantilla, creada = CartaPlantilla.objects.get_or_create(
            carta=carta,
            tipo_destinatario=tipo,
        )

        plantilla.asunto = asunto
        plantilla.contenido_html = contenido_html
        plantilla.save()

        return JsonResponse({
            "ok": True,
            "creada": creada
        })

    except Exception as e:

        print("ERROR GUARDAR PLANTILLA:", e)

        return JsonResponse({
            "ok": False,
            "error": str(e)
        }, status=500)


# ============================================================
# CONFIGURACIÓN DE CARTAS DESDE INFORMESLICITACIONES
# ============================================================

def configurar_cartas(request):

    carta_id = (
        request.POST.get("carta_id")
        or request.GET.get("id")
    )

    carta = None

    if carta_id:
        carta = get_object_or_404(
            CartaDefinicion,
            pk=carta_id
        )

    # ========================================================
    # GUARDAR CARTA Y CONDICIONES
    # ========================================================

    if request.method == "POST":

        nombre = (
            request.POST.get("nombre") or ""
        ).strip()

        codigo = (
            request.POST.get("codigo") or ""
        ).strip() or None

        if not nombre:
            messages.error(
                request,
                "El nombre de la carta es obligatorio."
            )

        else:

            fecha_desde_texto = (
                request.POST.get("fecha_desde") or ""
            )

            fecha_hasta_texto = (
                request.POST.get("fecha_hasta") or ""
            )

            fecha_desde = (
                parse_date(fecha_desde_texto)
                if fecha_desde_texto else None
            )

            fecha_hasta = (
                parse_date(fecha_hasta_texto)
                if fecha_hasta_texto else None
            )

            if (
                fecha_desde_texto and not fecha_desde
            ) or (
                fecha_hasta_texto and not fecha_hasta
            ):
                messages.error(
                    request,
                    "Ingresá fechas válidas."
                )

            elif (
                fecha_desde
                and fecha_hasta
                and fecha_desde > fecha_hasta
            ):
                messages.error(
                    request,
                    "La fecha Desde no puede ser posterior a Hasta."
                )

            else:

                try:

                    with transaction.atomic():

                        if carta is None:
                            carta = CartaDefinicion()

                        carta.codigo = codigo
                        carta.nombre = nombre

                        carta.tipo_destinatario = (
                            request.POST.get(
                                "tipo_destinatario",
                                "empresa"
                            )
                        )

                        carta.genero = (
                            request.POST.get("genero") or None
                        )

                        carta.incluir_movimientos = (
                            request.POST.get(
                                "incluir_movimientos"
                            ) == "on"
                        )

                        carta.incluir_cotizacion = (
                            request.POST.get(
                                "incluir_cotizacion"
                            ) == "on"
                        )

                        carta.requiere_email = (
                            request.POST.get(
                                "requiere_email"
                            ) == "on"
                        )

                        carta.es_renovacion = (
                            request.POST.get(
                                "es_renovacion"
                            ) == "on"
                        )

                        carta.fecha_desde = fecha_desde
                        carta.fecha_hasta = fecha_hasta

                        carta.activa = (
                            request.POST.get("activa") == "on"
                        )

                        carta.save()

                        # ------------------------------------
                        # CONDICIONES DE INCLUSION Y EXCLUSION
                        # ------------------------------------

                        codigos_incluir = (
                            request.POST.getlist(
                                "condicion_incluir"
                            )
                        )

                        codigos_excluir = (
                            request.POST.getlist(
                                "condicion_excluir"
                            )
                        )

                        # Reemplazamos las condiciones anteriores
                        # por las seleccionadas en los combos.
                        carta.condiciones.all().delete()

                        condiciones_guardadas = set()

                        for tipo, codigos in (
                            ("incluir", codigos_incluir),
                            ("excluir", codigos_excluir),
                        ):

                            for codigo_evento in codigos:

                                codigo_evento = (
                                    codigo_evento or ""
                                ).strip()

                                if not codigo_evento:
                                    continue

                                clave = (
                                    tipo,
                                    codigo_evento
                                )

                                # Evitar condiciones duplicadas.
                                if clave in condiciones_guardadas:
                                    continue

                                CartaCondicion.objects.create(
                                    carta=carta,
                                    tipo=tipo,
                                    codigo_evento=codigo_evento
                                )

                                condiciones_guardadas.add(clave)

                    messages.success(
                        request,
                        "La carta y sus condiciones "
                        "se guardaron correctamente."
                    )

                    return redirect(
                        "configurar_cartas"
                    )

                except Exception as error:

                    messages.error(
                        request,
                        f"No se pudo guardar la carta: {error}"
                    )

    # ========================================================
    # LISTADO Y FORMULARIO
    # ========================================================

    cartas = CartaDefinicion.objects.all()

    condiciones = (
        carta.condiciones.all()
        if carta else []
    )

    # Códigos seleccionados para mostrar las casillas marcadas.
    incluir_seleccionados = set()
    excluir_seleccionados = set()

    for condicion in condiciones:
        if condicion.tipo == "incluir":
            incluir_seleccionados.add(
                condicion.codigo_evento
            )
        elif condicion.tipo == "excluir":
            excluir_seleccionados.add(
                condicion.codigo_evento
            )

    return render(
        request,
        "InfEje/configurar_cartas.html",
        {
            "cartas": cartas,
            "carta": carta,
            "condiciones": condiciones,
            "incluir_seleccionados": incluir_seleccionados,
            "excluir_seleccionados": excluir_seleccionados,
        }
    )


    
from django.http import JsonResponse

def api_cartas_activas(request):
    cartas = (
        CartaDefinicion.objects
        .filter(activa=True)
        .prefetch_related("condiciones")
        .order_by("nombre")
    )
    for carta in cartas:
        print(
            "ID:", carta.id,
            "| Código:", carta.codigo,
            "| Nombre:", carta.nombre
        )
    return JsonResponse({
        "cartas": [
            {
                "valor": str(carta.id),
                "nombre": carta.nombre,
                "todos_proveedores": carta.todos_proveedores,
                "condiciones": [
                    {
                        "tipo": condicion.tipo,
                        "codigo_evento": condicion.codigo_evento,
                    }
                    for condicion in carta.condiciones.all()
                ],
            }
            for carta in cartas
        ]
    })

# ============================================================
# ACTUALIZAR FECHAS DE CONTRATO POR ORDEN DE COMPRA
# ============================================================
# ============================================================
# ACTUALIZAR FECHAS DE CONTRATO POR ORDEN DE COMPRA
# ============================================================

@require_POST
def actualizar_fechas_oc(request):

    numero_oc = request.POST.get("numero_oc", "").strip()

    fecha_inicio = parse_date(
        request.POST.get("fecha_inicio", "")
    )

    fecha_fin = parse_date(
        request.POST.get("fecha_fin", "")
    )

    # --------------------------------------------------------
    # VALIDACIONES
    # --------------------------------------------------------

    if not numero_oc:
        return JsonResponse({
            "success": False,
            "mensaje": "No se recibió el número de Orden de Compra."
        })

    if not fecha_inicio or not fecha_fin:
        return JsonResponse({
            "success": False,
            "mensaje": "Debés ingresar ambas fechas."
        })

    if fecha_fin < fecha_inicio:
        return JsonResponse({
            "success": False,
            "mensaje": "La fecha de finalización no puede ser anterior a la de inicio."
        })

    # --------------------------------------------------------
    # BUSCAR Y ACTUALIZAR TODOS LOS REGISTROS DE ESA OC
    # --------------------------------------------------------

    registros = RegistroLicitacion.objects.filter(
        numero_oc=numero_oc
    )

    cantidad = registros.update(
        fecha_inicio_contrato=fecha_inicio,
        fecha_fin_contrato=fecha_fin
    )

    if cantidad == 0:
        return JsonResponse({
            "success": False,
            "mensaje": "No se encontraron registros para esa Orden de Compra."
        })

    return JsonResponse({
        "success": True,
        "mensaje": f"Se actualizaron las fechas de {cantidad} registros.",
        "cantidad": cantidad
    })



def calcular_totales_oc_por_empresa(registros_queryset):

    hoy = datetime.now().date()

    def fecha_del_nombre_lote(nombre):
        match = re.search(r"(\d{4}-\d{2}-\d{2})", nombre or "")
        if not match:
            return None
        try:
            return datetime.strptime(match.group(1), "%Y-%m-%d").date()
        except ValueError:
            return None

    registros_oc = (
        registros_queryset
        .exclude(Q(numero_oc__isnull=True) | Q(numero_oc=""))
        .exclude(fecha_apertura__isnull=True)
        .select_related(
            "lote",
            "empresa_oferente",
            "empresa_proveedor",
        )
    )

    seleccionados = {}

    for registro in registros_oc:

        empresa = (
            registro.empresa_proveedor
            or registro.empresa_oferente
        )

        if not empresa:
            continue

        clave = (
            empresa.cuit,
            registro.numero_proceso,
            registro.numero_renglon,
            registro.numero_oc,
        )

        fecha_archivo = fecha_del_nombre_lote(
            registro.lote.nombre_archivo
        )

        fecha_valida = (
            fecha_archivo
            if fecha_archivo and fecha_archivo <= hoy
            else None
        )

        candidato = (
            fecha_valida,
            registro.lote.fecha_carga,
            registro.id,
            registro,
        )

        anterior = seleccionados.get(clave)

        def peso(item):
            fecha, fecha_carga, registro_id, _ = item
            return (
                fecha is not None,
                fecha or datetime.min.date(),
                fecha_carga,
                registro_id,
            )

        if anterior is None or peso(candidato) > peso(anterior):
            seleccionados[clave] = candidato

    acumulados = {}

    for _, _, _, registro in seleccionados.values():

        empresa = (
            registro.empresa_proveedor
            or registro.empresa_oferente
        )

        anio = registro.fecha_apertura.year

        clave = empresa.cuit

        if clave not in acumulados:
            acumulados[clave] = {}

        if anio not in acumulados[clave]:
            acumulados[clave][anio] = Decimal("0")

        if registro.precio_total_compra is not None:
            acumulados[clave][anio] += registro.precio_total_compra

    return acumulados


