import csv
import html
import io
import os
import re
import time
import hashlib
import unicodedata

from datetime import datetime
from decimal import Decimal, InvalidOperation

import requests
import streamlit as st


# ============================================================
# 1. CONFIGURACIÓN GENERAL
# ============================================================

BASE = "https://docs.google.com/forms/d/e/{}/"

DIRECTORIO = os.path.dirname(os.path.abspath(__file__))
HISTORIAL = os.path.join(DIRECTORIO, "historial_envios.csv")

PAUSA = 1.5
TIMEOUT = 30

COLUMNAS = [
    "Nombre completo",
    "Correo electrónico",
    "DNI",
    "Teléfono",
    "No. de Guía",
    "Motivo del reclamo",
    "Descripción del paquete",
    "Monto declarado",
    "Nombre de cuenta bancaria",
    "Número de cuenta bancaria",
    "Tipo de cuenta",
    "Banco"
]

FECHA = [
    "Fecha envío (Año)",
    "Fecha envío (Mes)",
    "Fecha envío (Día)"
]

COLUMNAS_REPORTE = [
    "Fila Excel",
    "No. de Guía",
    "Cliente",
    "Cuenta",
    "Estado",
    "Detalle"
]

NUMERICAS = [
    "DNI",
    "Teléfono",
    "Número de cuenta bancaria"
]

IDS_HN_GT = [
    1795024098,
    2132812489,
    1582269393,
    1084695366,
    2076083198,
    1895266699,
    1158582455,
    884048224,
    447929614,
    1173440495,
    1079989573,
    1414560125
]

IDS_SV = [
    1399273141,
    687155749,
    235076374,
    1823562213,
    895227210,
    119673314,
    286869344,
    554869213,
    1415818991,
    105195270,
    540675394,
    670815748
]

PAISES = {
    "Honduras": {
        "form": "1FAIpQLSfdnz9Fp29YzQrGCQ-bxEolX5w_QuVkiMWGAWzF-1fDoYxcgA",
        "ids": IDS_HN_GT
    },
    "Guatemala": {
        "form": "1FAIpQLSe1Hj-nR2Oa4z3I6DlLV8K2xLUONxGSIgh5uyQwmWfzCVwbng",
        "ids": IDS_HN_GT
    },
    "El Salvador": {
        "form": "1FAIpQLSfZYn-uuAlW9IkhA71QecCfiKRrmN_qnZotwHIlXKXSI_1_3A",
        "ids": IDS_SV
    }
}


# ============================================================
# 2. NORMALIZACIÓN DE ENCABEZADOS
# ============================================================

def normalizar_texto(texto):

    texto = html.unescape(str(texto or ""))

    texto = texto.replace("\ufeff", "")
    texto = texto.replace("\u200b", "")
    texto = texto.replace("\xa0", " ")

    texto = texto.strip()

    texto = unicodedata.normalize("NFD", texto)

    texto = "".join(
        caracter
        for caracter in texto
        if unicodedata.category(caracter) != "Mn"
    )

    texto = texto.casefold()

    texto = re.sub(r"[\t\r\n]+", " ", texto)
    texto = re.sub(r"\s+", " ", texto)

    return texto.strip()


ALIAS_COLUMNAS = {

    "nombre completo": "Nombre completo",
    "nombre": "Nombre completo",
    "cliente": "Cliente",

    "correo electronico": "Correo electrónico",
    "correo": "Correo electrónico",
    "email": "Correo electrónico",
    "e mail": "Correo electrónico",

    "dni": "DNI",
    "dpi": "DNI",
    "dui": "DNI",

    "telefono": "Teléfono",
    "numero de telefono": "Teléfono",
    "tel": "Teléfono",

    "no de guia": "No. de Guía",
    "no. de guia": "No. de Guía",
    "no guia": "No. de Guía",
    "numero de guia": "No. de Guía",
    "n de guia": "No. de Guía",
    "guia": "No. de Guía",

    "motivo del reclamo": "Motivo del reclamo",
    "motivo": "Motivo del reclamo",

    "descripcion del paquete": "Descripción del paquete",
    "descripcion": "Descripción del paquete",

    "monto declarado": "Monto declarado",
    "monto": "Monto declarado",

    "nombre de cuenta bancaria": "Nombre de cuenta bancaria",
    "titular de cuenta": "Nombre de cuenta bancaria",

    "numero de cuenta bancaria": "Número de cuenta bancaria",
    "numero de cuenta": "Número de cuenta bancaria",

    "tipo de cuenta": "Tipo de cuenta",
    "banco": "Banco",

    "fecha envio (ano)": "Fecha envío (Año)",
    "fecha de envio (ano)": "Fecha envío (Año)",
    "ano": "Fecha envío (Año)",

    "fecha envio (mes)": "Fecha envío (Mes)",
    "fecha de envio (mes)": "Fecha envío (Mes)",
    "mes": "Fecha envío (Mes)",

    "fecha envio (dia)": "Fecha envío (Día)",
    "fecha de envio (dia)": "Fecha envío (Día)",
    "dia": "Fecha envío (Día)",

    "fecha de envio": "Fecha de envio",
    "fecha envio": "Fecha envío",

    "fila excel": "Fila Excel",
    "cuenta": "Cuenta",
    "estado": "Estado",
    "detalle": "Detalle"
}


def identificar_columna(nombre):

    clave = normalizar_texto(nombre)

    return ALIAS_COLUMNAS.get(clave)


# ============================================================
# 3. CONFIGURACIÓN DE BANCOS
# ============================================================

BANCOS_GT = [
    "Crédito Hipotecario Nacional de Guatemala",
    "Banco Agromercantil de Guatemala",
    "Banco Azteca de Guatemala",
    "Banco Ficohsa Guatemala",
    "Banco G&T Continental",
    "Banco INV",
    "Banco Industrial",
    "Banco Inmobiliario",
    "Banco Internacional",
    "Banco Promerica",
    "Banco de América Central",
    "Banco de Antigua",
    "Banco de Desarrollo Rural",
    "Banco de los Trabajadores",
    "Vivibanco"
]

BANCOS_SV = {
    "bac": "Banco Credomatic, S.A.",
    "credomatic": "Banco Credomatic, S.A.",
    "cuscatlan": "Banco Cuscatlán, S.A.",
    "davivienda": "Banco Davivienda, S.A.",
    "promerica": "Banco Promerica, S.A.",
    "agricola": "Banco Agrícola, S.A."
}


def banco(pais, valor):

    valor = str(valor or "").strip()

    if not valor:
        return ""

    if pais == "Honduras":
        return valor

    if pais == "El Salvador":

        valor_lower = normalizar_texto(valor)

        for clave, nombre in BANCOS_SV.items():

            if clave in valor_lower:
                return nombre

        return valor

    for nombre in BANCOS_GT:

        if valor.lower() == nombre.lower():

            if nombre.startswith("Crédito"):
                return nombre

            return "\u200c" + nombre

    nombre = next(
        (
            n for n in BANCOS_GT
            if valor.lower() in n.lower()
        ),
        valor
    )

    if nombre.startswith(("Crédito", "\u200c")):
        return nombre

    return "\u200c" + nombre


# ============================================================
# 4. LIMPIEZA DE NÚMEROS
# ============================================================

def numero(valor, columna, errores):

    valor = str(valor or "").strip()

    if not valor:
        return ""

    if re.fullmatch(r"\d+", valor):
        return valor

    if re.fullmatch(r"\d+\.0+", valor):
        return valor.split(".")[0]

    if re.fullmatch(r"\d+(?:[.,]\d+)?[eE][+-]?\d+", valor):

        try:

            decimal = Decimal(valor.replace(",", "."))

            if len(decimal.as_tuple().digits) > 15:

                errores.append(
                    f"{columna}: revisar precisión; Excel pudo modificar dígitos"
                )

            return f"{decimal:.0f}"

        except InvalidOperation:

            errores.append(
                f"{columna}: número inválido ({valor})"
            )

            return valor

    return valor


def limpiar_monto(valor):

    valor = str(valor or "").strip()

    valor = valor.replace(",", ".")

    valor = re.sub(r"\.0+$", "", valor)

    return valor


# ============================================================
# 5. VALIDACIÓN Y CONVERSIÓN DE FECHAS
# ============================================================

def convertir_entero_fecha(valor, componente=None):

    valor = str(valor or "").strip()

    if not valor:
        raise ValueError("Fecha vacía")

    # --------------------------------------------------------
    # NUEVA CORRECCIÓN:
    # Aceptar fechas completas en la columna del día.
    #
    # Ejemplos:
    # 1/01/1900  -> 1
    # 4/01/1900  -> 4
    # 7/01/1900  -> 7
    #
    # También acepta:
    # 2026-12-04
    # 04-12-2026
    # --------------------------------------------------------

    if "/" in valor or "-" in valor:

        formatos = [
            "%d/%m/%Y",
            "%d-%m-%Y",
            "%Y-%m-%d",
            "%Y/%m/%d",
            "%m/%d/%Y"
        ]

        for formato in formatos:

            try:

                fecha_detectada = datetime.strptime(
                    valor,
                    formato
                )

                if componente == "dia":
                    return fecha_detectada.day

                elif componente == "mes":
                    return fecha_detectada.month

                elif componente == "anio":
                    return fecha_detectada.year

            except ValueError:
                continue

    # --------------------------------------------------------
    # VALORES NUMÉRICOS NORMALES
    # --------------------------------------------------------

    try:

        numero_fecha = Decimal(
            valor.replace(",", ".")
        )

        if numero_fecha != numero_fecha.to_integral_value():

            raise ValueError(
                "La fecha contiene valores decimales"
            )

        return int(numero_fecha)

    except InvalidOperation:

        raise ValueError(
            f"Fecha inválida: {valor}"
        )


def obtener_fecha(fila):

    try:

        anio = convertir_entero_fecha(
            fila.get("Fecha envío (Año)", ""),
            "anio"
        )

        mes = convertir_entero_fecha(
            fila.get("Fecha envío (Mes)", ""),
            "mes"
        )

        dia = convertir_entero_fecha(
            fila.get("Fecha envío (Día)", ""),
            "dia"
        )

        fecha = datetime(
            anio,
            mes,
            dia
        )

        return fecha, ""

    except (
        ValueError,
        TypeError,
        OverflowError,
        InvalidOperation
    ):

        return None, (
            "Fecha de envío vacía o inválida. "
            "Revisa Año, Mes y Día."
        )


def obtener_fecha_salvador(fila):

    fecha, error = obtener_fecha(fila)

    if fecha:
        return fecha.strftime("%Y-%m-%d"), ""

    texto = (
        fila.get("Fecha de envio", "").strip()
        or fila.get("Fecha envío", "").strip()
    )

    if texto:

        formatos = [
            "%Y-%m-%d",
            "%d/%m/%Y",
            "%d-%m-%Y",
            "%m/%d/%Y"
        ]

        for formato in formatos:

            try:

                fecha = datetime.strptime(
                    texto,
                    formato
                )

                return fecha.strftime("%Y-%m-%d"), ""

            except ValueError:
                continue

    return "", "Fecha de envío vacía o inválida"


# ============================================================
# 6. PREPARAR DATOS PARA GOOGLE FORMS
# ============================================================

def preparar(pais, fila):

    errores = []

    valores = {
        columna: str(
            fila.get(columna, "") or ""
        ).strip()
        for columna in COLUMNAS
    }

    obligatorios = [
        "Nombre completo",
        "No. de Guía",
        "DNI"
    ]

    for campo in obligatorios:

        if not valores[campo]:

            errores.append(
                f"Falta {campo}"
            )

    correo = valores["Correo electrónico"]

    if correo:

        patron_correo = r"^[^@\s]+@[^@\s]+\.[^@\s]+$"

        if not re.fullmatch(patron_correo, correo):

            errores.append(
                "Correo electrónico: formato inválido"
            )

    for campo in NUMERICAS:

        valores[campo] = numero(
            valores[campo],
            campo,
            errores
        )

    valores["Monto declarado"] = limpiar_monto(
        valores["Monto declarado"]
    )

    valores["Banco"] = banco(
        pais,
        valores["Banco"]
    )

    ids = PAISES[pais]["ids"]

    datos = {
        f"entry.{identificador}": valores[columna]
        for identificador, columna in zip(ids, COLUMNAS)
    }

    if pais == "El Salvador":

        fecha_texto, error_fecha = obtener_fecha_salvador(
            fila
        )

        if not fecha_texto:
            errores.append(error_fecha)

        datos["entry.1300530428"] = fecha_texto

    else:

        fecha, error_fecha = obtener_fecha(fila)

        if fecha:

            datos.update({
                "entry.427859383_year": str(fecha.year),
                "entry.427859383_month": str(fecha.month),
                "entry.427859383_day": str(fecha.day)
            })

        else:

            errores.append(error_fecha)

        datos["entry.1079989573_sentinel"] = ""
        datos["pageHistory"] = "0,1"

    return datos, errores


# ============================================================
# 7. LECTURA FLEXIBLE DEL CSV
# ============================================================

def leer_csv(contenido):

    try:

        texto = contenido.decode("utf-8-sig")

    except UnicodeDecodeError:

        try:

            texto = contenido.decode("cp1252")

        except UnicodeDecodeError:

            raise ValueError(
                "No se pudo leer la codificación del archivo."
            )

    if not texto.strip():
        return [], []

    try:

        dialecto = csv.Sniffer().sniff(
            texto[:8192],
            delimiters=",;\t"
        )

        separador = dialecto.delimiter

    except csv.Error:

        primera = texto.splitlines()[0]

        separador = max(
            [",", ";", "\t"],
            key=lambda x: primera.count(x)
        )

    lector = csv.DictReader(
        io.StringIO(texto, newline=""),
        delimiter=separador
    )

    if not lector.fieldnames:
        return [], []

    columnas = []
    mapa = {}

    for encabezado in lector.fieldnames:

        if encabezado is None:
            continue

        canonica = identificar_columna(encabezado)

        if canonica:

            if canonica not in columnas:
                columnas.append(canonica)

            mapa[normalizar_texto(encabezado)] = canonica

    filas = []

    for fila_original in lector:

        fila = {}

        for clave, valor in fila_original.items():

            if clave is None:
                continue

            canonica = mapa.get(
                normalizar_texto(clave)
            )

            if not canonica:
                continue

            fila[canonica] = str(
                valor or ""
            ).strip()

        if any(
            str(valor).strip()
            for valor in fila.values()
        ):

            filas.append(fila)

    return columnas, filas


# ============================================================
# 8. DETECTAR TIPO DE ARCHIVO
# ============================================================

def es_reporte(columnas):

    necesarias = {
        "Fila Excel",
        "No. de Guía",
        "Cliente",
        "Cuenta",
        "Estado",
        "Detalle"
    }

    return necesarias.issubset(set(columnas))


# ============================================================
# 9. HISTORIAL DE ENVÍOS
# ============================================================

def ya_enviadas(pais):

    if not os.path.exists(HISTORIAL):
        return set()

    resultado = set()

    try:

        with open(
            HISTORIAL,
            mode="r",
            encoding="utf-8-sig",
            newline=""
        ) as archivo:

            lector = csv.reader(archivo)

            for fila in lector:

                if len(fila) < 4:
                    continue

                fecha, pais_registrado, guia, estado = fila[:4]

                if (
                    pais_registrado == pais
                    and estado in ("Enviado", "Por verificar")
                ):

                    resultado.add(guia.strip())

    except (OSError, csv.Error):

        return set()

    return resultado


def guardar_historial(pais, guia, estado):

    existe = os.path.exists(HISTORIAL)

    with open(
        HISTORIAL,
        mode="a",
        newline="",
        encoding="utf-8-sig"
    ) as archivo:

        escritor = csv.writer(archivo)

        if not existe:

            escritor.writerow([
                "Fecha",
                "País",
                "No. de Guía",
                "Estado"
            ])

        escritor.writerow([
            datetime.now().isoformat(" ", "seconds"),
            pais,
            guia,
            estado
        ])


# ============================================================
# 10. ENVÍO A GOOGLE FORMS
# ============================================================

def enviar(sesion, pais, datos):

    url = BASE.format(
        PAISES[pais]["form"]
    )

    try:

        if pais == "El Salvador":

            respuesta_form = sesion.get(
                url + "viewform",
                timeout=TIMEOUT
            )

            respuesta_form.raise_for_status()

            token = re.search(
                r'name="fbzx"\s+value="(-?\d+)"',
                respuesta_form.text
            )

            if not token:

                return (
                    "Error",
                    "No se pudo obtener el token fbzx de Google Forms"
                )

            datos["fbzx"] = token.group(1)

        respuesta = sesion.post(
            url + "formResponse",
            data=datos,
            timeout=TIMEOUT
        )

    except requests.Timeout:

        return (
            "Por verificar",
            "Google tardó demasiado. Comprueba el formulario antes de repetir."
        )

    except requests.RequestException as error:

        return (
            "Error",
            f"Problema de conexión: {error}"
        )

    if respuesta.status_code != 200:

        return (
            "Error",
            f"Google respondió con código HTTP {respuesta.status_code}"
        )

    contenido = respuesta.text.lower()

    if "accounts.google.com" in respuesta.url:

        return (
            "Por verificar",
            "Google redirigió a una página de autenticación"
        )

    confirmaciones = [
        "your response has been recorded",
        "se ha registrado tu respuesta",
        "tu respuesta se ha registrado",
        "respuesta registrada",
        "response has been recorded"
    ]

    if any(
        frase in contenido
        for frase in confirmaciones
    ):

        return (
            "Enviado",
            "Google mostró la confirmación de recepción"
        )

    return (
        "Por verificar",
        "Google respondió, pero no se encontró una confirmación verificable"
    )


# ============================================================
# 11. CREAR PLANTILLA CSV
# ============================================================

def crear_plantilla():

    salida = io.StringIO()

    escritor = csv.writer(salida)

    escritor.writerow(
        COLUMNAS + FECHA
    )

    return salida.getvalue().encode("utf-8-sig")


# ============================================================
# 12. CONFIGURACIÓN DE STREAMLIT
# ============================================================

st.set_page_config(
    page_title="Envío de reclamos Forza",
    page_icon="📦",
    layout="wide"
)

st.title("📦 Envío de reclamos Forza")

st.caption(
    "Sistema de validación, seguimiento y envío de reclamos "
    "a Google Forms."
)

st.divider()


# ============================================================
# 13. DESCARGAR PLANTILLA
# ============================================================

st.subheader("1. Plantilla de reclamos")

st.download_button(
    "📥 Descargar plantilla CSV",
    data=crear_plantilla(),
    file_name="plantilla_reclamos_forza.csv",
    mime="text/csv"
)

st.info(
    "Utiliza esta plantilla para enviar reclamos nuevos. "
    "Los reportes de seis columnas solo sirven para seguimiento."
)

st.divider()


# ============================================================
# 14. SELECCIÓN DEL PAÍS
# ============================================================

st.subheader("2. Seleccionar país")

pais = st.radio(
    "¿A qué país pertenecen los reclamos?",
    list(PAISES.keys()),
    horizontal=True,
    index=None
)

if not pais:

    st.info(
        "Selecciona un país para continuar."
    )

    st.stop()


# ============================================================
# 15. CARGAR ARCHIVO
# ============================================================

st.subheader("3. Cargar archivo CSV")

archivo = st.file_uploader(
    "Selecciona tu archivo CSV",
    type=["csv"]
)

if not archivo:

    st.info(
        "Carga un archivo CSV para continuar."
    )

    st.stop()

contenido = archivo.getvalue()

try:

    columnas, filas = leer_csv(contenido)

except (UnicodeDecodeError, ValueError) as error:

    st.error(
        f"No se pudo leer el archivo: {error}"
    )

    st.stop()


if not columnas:

    st.error(
        "No se reconocieron encabezados válidos."
    )

    st.stop()


if not filas:

    st.error(
        "El archivo contiene encabezados, pero no tiene registros."
    )

    st.stop()


# ============================================================
# 16. MOSTRAR COLUMNAS RECONOCIDAS
# ============================================================

with st.expander(
    "Ver columnas reconocidas por el sistema"
):

    st.write(columnas)

    st.write(
        "Cantidad de columnas reconocidas:",
        len(columnas)
    )

    st.write(
        "Cantidad de registros encontrados:",
        len(filas)
    )


# ============================================================
# 17. MODO REPORTE
# ============================================================

if es_reporte(columnas):

    st.success(
        "Se detectó un reporte de resultados de seis columnas."
    )

    st.info(
        "Este archivo es un reporte de seguimiento. "
        "No se utilizará para enviar nuevos reclamos."
    )

    resultados = []

    for fila in filas:

        resultados.append({
            "Fila Excel": fila.get("Fila Excel", ""),
            "Guía": fila.get("No. de Guía", ""),
            "Cliente": fila.get("Cliente", ""),
            "Cuenta": fila.get("Cuenta", ""),
            "Estado": fila.get("Estado", ""),
            "Detalle": fila.get("Detalle", "")
        })

    st.subheader(
        "4. Resultados del reporte"
    )

    estados = [
        "Enviado",
        "Simulado",
        "Error",
        "Por verificar",
        "No se enviará"
    ]

    metricas = st.columns(5)

    for columna, estado in zip(metricas, estados):

        cantidad = sum(
            normalizar_texto(fila["Estado"])
            == normalizar_texto(estado)
            for fila in resultados
        )

        columna.metric(
            estado,
            cantidad
        )

    st.metric(
        "Total de registros",
        len(resultados)
    )

    st.dataframe(
        resultados,
        use_container_width=True,
        hide_index=True
    )

    salida = io.StringIO()

    escritor = csv.writer(salida)

    escritor.writerow(
        COLUMNAS_REPORTE
    )

    for fila in resultados:

        escritor.writerow([
            fila["Fila Excel"],
            fila["Guía"],
            fila["Cliente"],
            fila["Cuenta"],
            fila["Estado"],
            fila["Detalle"]
        ])

    st.download_button(
        "📥 Descargar reporte nuevamente",
        data=salida.getvalue().encode("utf-8-sig"),
        file_name="reporte_reclamos_forza.csv",
        mime="text/csv",
        use_container_width=True
    )

    st.stop()


# ============================================================
# 18. VALIDAR ENCABEZADOS DE LA PLANTILLA
# ============================================================

columnas_requeridas = COLUMNAS.copy()

if pais != "El Salvador":

    columnas_requeridas += FECHA

else:

    tiene_fecha_componentes = all(
        columna in columnas
        for columna in FECHA
    )

    tiene_fecha_individual = (
        "Fecha de envio" in columnas
        or "Fecha envío" in columnas
    )

    if (
        not tiene_fecha_componentes
        and not tiene_fecha_individual
    ):

        st.error(
            "Falta la fecha de envío. Se necesitan las columnas "
            "de año, mes y día, o una columna de fecha individual."
        )

        st.stop()


faltan = [
    columna
    for columna in columnas_requeridas
    if columna not in columnas
]

if faltan:

    st.error(
        "Faltan las siguientes columnas necesarias: "
        + ", ".join(faltan)
    )

    st.info(
        "Descarga la plantilla de esta aplicación "
        "para utilizar los encabezados correctos."
    )

    st.stop()


st.success(
    f"Se reconocieron {len(columnas)} columnas compatibles."
)


# ============================================================
# 19. MOSTRAR VISTA PREVIA DE LOS DATOS
# ============================================================

with st.expander(
    "Vista previa de los datos importados"
):

    st.dataframe(
        filas,
        use_container_width=True,
        hide_index=True
    )


# ============================================================
# 20. MODALIDAD
# ============================================================

st.divider()

st.subheader(
    "4. Modalidad de trabajo"
)

modo = st.radio(
    "Selecciona una modalidad:",
    [
        "Simulación (no envía datos)",
        "Envío real a Google Forms"
    ],
    horizontal=True,
    index=0
)

es_simulacion = modo.startswith(
    "Simulación"
)

if es_simulacion:

    st.info(
        "MODO SIMULACIÓN: puedes comprobar los registros "
        "sin enviar información a Google Forms."
    )

else:

    st.warning(
        "MODO ENVÍO REAL: los reclamos válidos se enviarán "
        "al formulario del país seleccionado."
    )


# ============================================================
# 21. VALIDAR REGISTROS
# ============================================================

previas = ya_enviadas(pais)

vistas = set()

plan = []

for numero_fila, fila in enumerate(
    filas,
    start=2
):

    datos, errores = preparar(
        pais,
        fila
    )

    guia = str(
        fila.get("No. de Guía", "") or ""
    ).strip()

    if not guia:

        if "Falta No. de Guía" not in errores:
            errores.append("Falta No. de Guía")

    elif guia in previas:

        errores.append(
            "Guía ya enviada o pendiente de verificación"
        )

    elif guia in vistas:

        errores.append(
            "Guía repetida dentro del archivo"
        )

    if guia:
        vistas.add(guia)

    info = {
        "Fila Excel": numero_fila,
        "Guía": guia,
        "Cliente": fila.get("Nombre completo", ""),
        "Cuenta": fila.get("Número de cuenta bancaria", ""),
        "Estado": "No se enviará" if errores else "Listo",
        "Detalle": "; ".join(errores)
    }

    plan.append(
        (info, datos)
    )


listos = [
    registro
    for registro in plan
    if registro[0]["Estado"] == "Listo"
]

problemas = len(plan) - len(listos)


# ============================================================
# 22. RESUMEN DE REGISTROS
# ============================================================

st.divider()

st.subheader(
    "5. Resumen de registros"
)

col1, col2, col3 = st.columns(3)

col1.metric(
    "Total de registros",
    len(plan)
)

col2.metric(
    "Listos para procesar",
    len(listos)
)

col3.metric(
    "Con problemas",
    problemas
)

st.dataframe(
    [registro[0] for registro in plan],
    use_container_width=True,
    hide_index=True
)


# ============================================================
# 23. DETALLES DE LOS ERRORES
# ============================================================

if problemas:

    with st.expander(
        f"🔎 Ver detalle de los {problemas} registros con problemas",
        expanded=True
    ):

        registros_error = [
            registro[0]
            for registro in plan
            if registro[0]["Estado"] != "Listo"
        ]

        for registro in registros_error:

            st.warning(
                f"Fila {registro['Fila Excel']} | "
                f"Guía: {registro['Guía'] or 'Sin guía'}"
            )

            st.write(
                registro["Detalle"]
            )


if not listos:

    st.error(
        "No existen registros válidos para procesar. "
        "Revisa el detalle de cada fila."
    )

    st.stop()


# ============================================================
# 24. CONFIRMACIÓN
# ============================================================

st.divider()

st.subheader(
    "6. Procesar reclamos"
)

if es_simulacion:

    confirmar = st.checkbox(
        f"Confirmo que deseo simular la revisión de {len(listos)} reclamos."
    )

else:

    confirmar = st.checkbox(
        f"Confirmo que deseo enviar {len(listos)} reclamos reales "
        f"a Google Forms de {pais}."
    )


# ============================================================
# 25. EJECUTAR PROCESO
# ============================================================

if st.button(
    "▶️ Ejecutar simulación"
    if es_simulacion
    else "🚀 Enviar reclamos reales",
    type="primary",
    disabled=not confirmar,
    use_container_width=True
):

    resultados_por_guia = {}

    # --------------------------------------------------------
    # SIMULACIÓN
    # --------------------------------------------------------

    if es_simulacion:

        barra = st.progress(
            0.0,
            text="Preparando simulación..."
        )

        for indice, (info, datos) in enumerate(
            listos,
            start=1
        ):

            resultado = info.copy()

            resultado["Estado"] = "Simulado"

            resultado["Detalle"] = (
                "Datos validados. No se envió información a Google Forms."
            )

            resultados_por_guia[info["Guía"]] = resultado

            barra.progress(
                indice / len(listos),
                text=f"Simulando {indice} de {len(listos)}"
            )

            time.sleep(0.1)

    # --------------------------------------------------------
    # ENVÍO REAL
    # --------------------------------------------------------

    else:

        barra = st.progress(
            0.0,
            text="Conectando con Google Forms..."
        )

        sesion = requests.Session()

        sesion.headers.update({
            "User-Agent": (
                "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                "AppleWebKit/537.36 Chrome/120.0.0.0 Safari/537.36"
            )
        })

        for indice, (info, datos) in enumerate(
            listos,
            start=1
        ):

            estado, detalle = enviar(
                sesion,
                pais,
                datos.copy()
            )

            resultado = info.copy()

            resultado["Estado"] = estado
            resultado["Detalle"] = detalle

            resultados_por_guia[info["Guía"]] = resultado

            if estado in ("Enviado", "Por verificar"):

                guardar_historial(
                    pais,
                    info["Guía"],
                    estado
                )

            barra.progress(
                indice / len(listos),
                text=f"Procesando {indice} de {len(listos)}"
            )

            time.sleep(PAUSA)

    # --------------------------------------------------------
    # RESULTADOS COMPLETOS
    # --------------------------------------------------------

    resultados_completos = []

    for info, datos in plan:

        if info["Estado"] == "Listo":

            resultados_completos.append(
                resultados_por_guia.get(
                    info["Guía"],
                    info.copy()
                )
            )

        else:

            resultados_completos.append(
                info.copy()
            )

    st.session_state.huella = (
        pais
        + modo
        + hashlib.md5(contenido).hexdigest()
    )

    st.session_state.resultado = resultados_completos

    st.rerun()


# ============================================================
# 26. RESULTADOS Y DESCARGA
# ============================================================

huella_actual = (
    pais
    + modo
    + hashlib.md5(contenido).hexdigest()
)

if st.session_state.get("huella") == huella_actual:

    st.divider()

    st.subheader(
        "7. Resultado del proceso"
    )

    resultados = st.session_state.resultado

    estados = [
        "Enviado",
        "Simulado",
        "Error",
        "Por verificar",
        "No se enviará"
    ]

    totales = {
        estado: sum(
            registro["Estado"] == estado
            for registro in resultados
        )
        for estado in estados
    }

    columnas_resultado = st.columns(5)

    for columna, estado in zip(
        columnas_resultado,
        estados
    ):

        columna.metric(
            estado,
            totales[estado]
        )

    st.dataframe(
        resultados,
        use_container_width=True,
        hide_index=True
    )

    salida = io.StringIO()

    escritor = csv.writer(salida)

    escritor.writerow(
        COLUMNAS_REPORTE
    )

    for registro in resultados:

        escritor.writerow([
            registro["Fila Excel"],
            registro["Guía"],
            registro["Cliente"],
            registro["Cuenta"],
            registro["Estado"],
            registro["Detalle"]
        ])

    st.download_button(
        "📥 Descargar reporte de resultados",
        data=salida.getvalue().encode("utf-8-sig"),
        file_name=(
            f"reporte_{pais}_"
            f"{datetime.now():%Y%m%d_%H%M}.csv"
        ),
        mime="text/csv",
        use_container_width=True
    )

    st.caption(
        "Los registros Por verificar deben comprobarse "
        "en Google Forms antes de intentar enviarlos nuevamente."
    )

    if st.button(
        "↩️ Volver a la vista previa"
    ):

        st.session_state.pop(
            "huella",
            None
        )

        st.session_state.pop(
            "resultado",
            None
        )

        st.rerun()
