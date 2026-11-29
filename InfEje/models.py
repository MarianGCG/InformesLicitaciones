from django.db import models


class Lote(models.Model):
    nombre_archivo = models.CharField(max_length=255, unique=True)
    fecha_carga = models.DateTimeField(auto_now_add=True)
    rubro = models.CharField(max_length=100, default="Servicios de limpieza")

    def __str__(self):
        return self.nombre_archivo


class Empresa(models.Model):
    nombre = models.CharField(max_length=200)
    cuit = models.CharField(max_length=20, unique=True)

    provincia = models.CharField(
        max_length=100,
        blank=True,
        null=True
    )

    email = models.EmailField(
        blank=True,
        null=True
    )

    email_2 = models.EmailField(
        blank=True,
        null=True
    )

    email_3 = models.EmailField(
        blank=True,
        null=True
    )
    telefono = models.CharField(
        max_length=255 ,
        blank=True,
        null=True
    )


    datos_web = models.IntegerField(
        choices=[
            (1, "Teléfono de WEB"),
            (2, "Mail de WEB"),
            (3, "Teléfono y MAIL de WEB"),
        ],
        blank=True,
        null=True,
        verbose_name="Datos de WEB",
    )

    comentarios = models.TextField(
        blank=True,
        null=True
    )
    novedades = models.TextField(
        blank=True,
        null=True
    )


    archivo_inicial = models.CharField(
        max_length=255,
        blank=True,
        null=True
    )

    tipo_destinatario = models.CharField(
        max_length=20,
        choices=[
            ("persona", "Persona"),
            ("empresa", "Empresa"),
        ],
        default="empresa",
    )
    nombre_pila = models.CharField(
        max_length=255,
        blank=True,
        null=True
    )
    
    genero = models.CharField(
        max_length=10,
        choices=[
            ("mujer", "Mujer"),
            ("hombre", "Hombre"),
        ],
        blank=True,
        null=True,
    )

    def __str__(self):
        return self.nombre

class RegistroLicitacion(models.Model):
    lote = models.ForeignKey(
        Lote,
        on_delete=models.CASCADE,
        related_name="registros"
    )
    # Empresa asociada
    empresa_oferente = models.ForeignKey(
        Empresa,
        on_delete=models.SET_NULL,
        blank=True,
        null=True,
        related_name="registros_como_oferente"
    )

    empresa_proveedor = models.ForeignKey(
        Empresa,
        on_delete=models.SET_NULL,
        blank=True,
        null=True,
        related_name="registros_como_proveedor"
    )
    # Identificación del proceso
    unidad_negocios = models.CharField(
        max_length=200,
        blank=True,
        null=True
    )

    segmento = models.CharField(
        max_length=200,
        blank=True,
        null=True
    )

    numero_proceso = models.CharField(
        max_length=100,
        blank=True,
        null=True
    )

    portal_compra = models.CharField(
        max_length=100,
        blank=True,
        null=True
    )

    comprador = models.CharField(
        max_length=300,
        blank=True,
        null=True
    )

    estado = models.CharField(
        max_length=100,
        blank=True,
        null=True
    )

    # Renglón
    numero_renglon = models.CharField(
        max_length=50,
        blank=True,
        null=True
    )

    descripcion_renglon = models.TextField(
        blank=True,
        null=True
    )

    cantidad = models.DecimalField(
        max_digits=18,
        decimal_places=4,
        blank=True,
        null=True
    )

    fecha_apertura = models.DateField(
        blank=True,
        null=True
    )

    # Oferente
    oferente = models.CharField(
        max_length=300,
        blank=True,
        null=True
    )

    cuit_oferente = models.CharField(
        max_length=20,
        blank=True,
        null=True
    )

    alternativa = models.CharField(
        max_length=100,
        blank=True,
        null=True
    )

    especificacion_tecnica = models.TextField(
        blank=True,
        null=True
    )

    cantidad_ofertada = models.DecimalField(
        max_digits=18,
        decimal_places=4,
        blank=True,
        null=True
    )

    precio_unitario_oferta = models.DecimalField(
        max_digits=20,
        decimal_places=4,
        blank=True,
        null=True
    )

    precio_total_oferta = models.DecimalField(
        max_digits=20,
        decimal_places=4,
        blank=True,
        null=True
    )

    moneda_oferta = models.CharField(
        max_length=20,
        blank=True,
        null=True
    )

    # Contratación
    numero_oc = models.CharField(
        max_length=100,
        blank=True,
        null=True
    )

    fecha_inicio_contrato = models.DateField(
        blank=True,
        null=True
    )

    fecha_fin_contrato = models.DateField(
        blank=True,
        null=True
    )

    duracion_contrato = models.IntegerField(
        blank=True,
        null=True
    )

    tipo_contrato = models.CharField(
        max_length=100,
        blank=True,
        null=True
    )

    # Proveedor
    proveedor = models.CharField(
        max_length=300,
        blank=True,
        null=True
    )

    cuit_proveedor = models.CharField(
        max_length=20,
        blank=True,
        null=True
    )

    descripcion_contrato = models.TextField(
        blank=True,
        null=True
    )

    cantidad_comprada = models.DecimalField(
        max_digits=18,
        decimal_places=4,
        blank=True,
        null=True
    )

    precio_unitario_compra = models.DecimalField(
        max_digits=20,
        decimal_places=4,
        blank=True,
        null=True
    )

    precio_total_compra = models.DecimalField(
        max_digits=20,
        decimal_places=4,
        blank=True,
        null=True
    )

    moneda_compra = models.CharField(
        max_length=20,
        blank=True,
        null=True
    )

    # Fuente
    url = models.URLField(
        max_length=1000,
        blank=True,
        null=True
    )


    class Meta:
        indexes = [
            models.Index(
                fields=["fecha_fin_contrato"],
                name="idx_reg_fecha_fin"
            ),
            models.Index(
                fields=[
                    "numero_proceso",
                    "numero_renglon",
                    "fecha_fin_contrato",
                ],
                name="idx_reg_proc_reng_fecha"
            ),
        ]

        
    def __str__(self):
        return (
            f"{self.numero_proceso or 'Sin proceso'} - "
            f"{self.oferente or self.proveedor or 'Sin empresa'}"
        )

# ============================================================
# SEGUIMIENTO DE CARTAS
# ============================================================

# ============================================================
# SEGUIMIENTO DE CARTAS
# ============================================================
# ============================================================
# SEGUIMIENTO DE CARTAS
# ============================================================

class SeguimientoCartasFlow(models.Model):


    empresa = models.ForeignKey(
        Empresa,
        on_delete=models.CASCADE,
        related_name="seguimiento_cartas"
    )


    evento = models.CharField(
        max_length=100,
        db_index=True
    )



    fecha_envio = models.DateField(
        blank=True,
        null=True
    )

    fecha_apertura = models.DateTimeField(
        blank=True,
        null=True
    )

    fecha_respuesta = models.DateField(
        blank=True,
        null=True
    )

    acciones = models.TextField(
        blank=True,
        null=True
    )


    carta = models.ForeignKey(
        "CartaDefinicion",
        on_delete=models.PROTECT,
        related_name="seguimientos",
        blank=True,
        null=True
    )



    def __str__(self):
        nombre_evento = (
            self.carta.nombre
            if self.carta
            else self.evento
        )

        return f"{nombre_evento} - {self.empresa.nombre}"
# ============================================================
# PLANTILLAS DE CARTAS
# ============================================================

class CartaPlantilla(models.Model):

    CARTA_CHOICES = [
        ("1", "Carta 1"),
        ("2", "Carta 2"),
        ("3", "Carta 3"),
        ("4", "Carta al Vencimiento"),
    ]

    TIPO_DESTINATARIO_CHOICES = [
        ("persona", "Persona"),
        ("empresa", "Empresa"),
    ]


    carta = models.CharField(
        max_length=50,
        db_index=True
    )
    tipo_destinatario = models.CharField(
        max_length=20,
        choices=TIPO_DESTINATARIO_CHOICES,
        default="persona"
    )

    genero = models.CharField(
        max_length=10,
        choices=[
            ("mujer", "Mujer"),
            ("hombre", "Hombre"),
        ],
        blank=True,
        null=True
    )

    asunto = models.CharField(
        max_length=500,
        blank=True,
        null=True
    )

    contenido_html = models.TextField(
        blank=True,
        null=True
    )

    fecha_modificacion = models.DateTimeField(
        auto_now=True
    )

    class Meta:


        constraints = [
            models.UniqueConstraint(
                fields=[
                    "carta",
                    "tipo_destinatario",
                    "genero",
                ],
                name="unique_carta_tipo_genero"
            )
        ]


    def __str__(self):

        return (
            f"{self.get_carta_display()} - "
            f"{self.get_tipo_destinatario_display()}"
        )


# ============================================================
# CONFIGURACIÓN DINÁMICA DE CARTAS
# ============================================================

class CartaDefinicion(models.Model):

    codigo = models.CharField(
        max_length=50,
        unique=True,
        null=True,
        blank=True,
        db_index=True
    )
    nombre = models.CharField(
        max_length=150,
        unique=True
    )

    tipo_destinatario = models.CharField(
        max_length=20,
        choices=[
            ("persona", "Persona"),
            ("empresa", "Empresa"),
        ],
        default="empresa"
    )

    genero = models.CharField(
        max_length=10,
        choices=[
            ("mujer", "Mujer"),
            ("hombre", "Hombre"),
        ],
        blank=True,
        null=True
    )

    incluir_movimientos = models.BooleanField(default=False)
    incluir_cotizacion = models.BooleanField(default=False)
    requiere_email = models.BooleanField(default=True)

    es_renovacion = models.BooleanField(default=False)

    agrupacion_destino = models.CharField(
        max_length=50,
        default="demas",
        blank=True,
    )
    todos_proveedores = models.BooleanField(default=False)
    fecha_desde = models.DateField(
        blank=True,
        null=True
    )

    fecha_hasta = models.DateField(
        blank=True,
        null=True
    )

    activa = models.BooleanField(default=True)

    fecha_creacion = models.DateTimeField(auto_now_add=True)
    fecha_modificacion = models.DateTimeField(auto_now=True)

    class Meta:
        ordering = ["id"]

    def __str__(self):
        return self.nombre


class CartaCondicion(models.Model):

    TIPO_CHOICES = [
        ("incluir", "Incluir"),
        ("excluir", "Excluir"),
    ]

    carta = models.ForeignKey(
        CartaDefinicion,
        on_delete=models.CASCADE,
        related_name="condiciones"
    )

    tipo = models.CharField(
        max_length=10,
        choices=TIPO_CHOICES
    )

    # Identificador del evento que se evalúa.
    # Ejemplos: carta1, carta2, respuesta1_fin.
    codigo_evento = models.CharField(
        max_length=100
    )

    class Meta:
        ordering = ["id"]
        constraints = [
            models.UniqueConstraint(
                fields=["carta", "tipo", "codigo_evento"],
                name="unique_carta_condicion_evento"
            )
        ]

    def __str__(self):
        return (
            f"{self.carta.nombre} - "
            f"{self.tipo} - "
            f"{self.codigo_evento}"
        )



