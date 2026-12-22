import csv
import io
import os
import re
import time
import hashlib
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
# 2. CONFIGURACIÓN DE BANCOS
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
    "cuscatlán": "Banco Cuscatlán, S.A.",
    "davivienda": "Banco Davivienda, S.A.",
    "promerica": "Banco Promerica, S.A.",
    "agricola": "Banco Agrícola, S.A.",
    "agrícola": "Banco Agrícola, S.A."
}


def banco(pais, valor):

    valor = str(valor or "").strip()

    if not valor:
        return ""

    if pais == "Honduras":
        return valor

    if pais == "El Salvador":

        valor_lower = valor.lower()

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
        (n for n in BANCOS_GT if valor.lower() in n.lower()),
        valor
    )

    if nombre.startswith(("Crédito", "\u200c")):
        return nombre

    return "\u200c" + nombre


# ============================================================
# 3. LIMPIEZA DE NÚMEROS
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

    return re.sub(r"\.0+$", "", valor)


# ============================================================
# 4. VALIDACIÓN DE FECHAS
# ============================================================

def obtener_fecha(fila):

    try:

        anio = int(float(fila.get("Fecha envío (Año)", "")))
        mes = int(float(fila.get("Fecha envío (Mes)", "")))
        dia = int(float(fila.get("Fecha envío (Día)", "")))

        fecha = datetime(anio, mes, dia)

        return fecha, ""

    except (ValueError, TypeError, OverflowError):

        return None, "Fecha de envío vacía o inválida"


# ============================================================
# 5. PREPARAR DATOS PARA GOOGLE FORMS
# ============================================================

def preparar(pais, fila):

    errores = []

    for campo in (
        "Nombre completo",
        "No. de Guía",
        "DNI"
    ):

        if not fila.get(campo, "").strip():

            errores.append(f"Falta {campo}")

    valores = {
        columna: str(fila.get(columna, "") or "").strip()
        for columna in COLUMNAS
    }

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

    fecha, error_fecha = obtener_fecha(fila)

    if pais == "El Salvador":

        if fecha:

            fecha_texto = fecha.strftime("%Y-%m-%d")

        else:

            fecha_texto = (
                fila.get("Fecha de envio", "").strip()
                or fila.get("Fecha envío", "").strip()
            )

        if not fecha_texto:

            errores.append("Falta la fecha de envío")

        datos["entry.1300530428"] = fecha_texto

    else:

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
# 6. LECTURA DEL ARCHIVO CSV
# ============================================================

def leer_csv(contenido):

    texto = contenido.decode("utf-8-sig")

    if not texto.strip():
        return [], []

    try:

        dialecto = csv.Sniffer().sniff(
            texto[:4096],
            delimiters=",;"
        )

        separador = dialecto.delimiter

    except csv.Error:

        primera = texto.splitlines()[0]

        separador = ";" if ";" in primera else ","

    lector = csv.DictReader(
        io.StringIO(texto, newline=""),
        delimiter=separador
    )

    if not lector.fieldnames:
        return [], []

    columnas = [
        str(nombre or "").strip()
        for nombre in lector.fieldnames
    ]

    filas = []

    for fila_original in lector:

        fila = {}

        for clave, valor in fila_original.items():

            if clave is None:
                continue

            clave = clave.strip()

            if clave.upper() in ("DPI", "DUI"):
                clave = "DNI"

            fila[clave] = str(valor or "").strip()

        if any(fila.values()):
            filas.append(fila)

    columnas = [
        "DNI" if nombre.upper() in ("DPI", "DUI") else nombre
        for nombre in columnas
    ]

    return columnas, filas


# ============================================================
# 7. HISTORIAL DE ENVÍOS
# ============================================================

def ya_enviadas(pais):

    if not os.path.exists(HISTORIAL):
        return set()

    resultado = set()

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

                resultado.add(guia)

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
# 8. ENVÍO A GOOGLE FORMS
# ============================================================

def enviar(sesion, pais, datos):

    url = BASE.format(PAISES[pais]["form"])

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
            "Google tardó demasiado. Compruebe el formulario antes de repetir."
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

    if any(frase in contenido for frase in confirmaciones):

        return (
            "Enviado",
            "Google mostró la confirmación de recepción"
        )

    return (
        "Por verificar",
        "Google respondió, pero no se encontró una confirmación verificable"
    )


# ============================================================
# 9. CREAR PLANTILLA CSV
# ============================================================

def crear_plantilla():

    salida = io.StringIO()

    escritor = csv.writer(salida)

    escritor.writerow(COLUMNAS + FECHA)

    return salida.getvalue().encode("utf-8-sig")


# ============================================================
# 10. INTERFAZ PRINCIPAL
# ============================================================

st.set_page_config(
    page_title="Envío de reclamos Forza",
    page_icon="📦",
    layout="wide"
)

st.title("📦 Envío de reclamos Forza")

st.caption(
    "Sistema de validación y envío masivo de reclamos "
    "a Google Forms."
)

st.divider()


# ============================================================
# 11. DESCARGAR PLANTILLA
# ============================================================

st.subheader("1. Plantilla de reclamos")

st.download_button(
    "📥 Descargar plantilla CSV",
    data=crear_plantilla(),
    file_name="plantilla_reclamos_forza.csv",
    mime="text/csv"
)

st.info(
    "Abre la plantilla en Excel. Ingresa un reclamo por fila. "
    "No cambies los nombres de las columnas."
)

st.divider()


# ============================================================
# 12. MODALIDAD
# ============================================================

st.subheader("2. Modalidad de trabajo")

modo = st.radio(
    "Selecciona una modalidad:",
    [
        "Simulación (no envía datos)",
        "Envío real a Google Forms"
    ],
    horizontal=True,
    index=0
)

es_simulacion = modo.startswith("Simulación")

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

st.divider()


# ============================================================
# 13. SELECCIÓN DEL PAÍS
# ============================================================

st.subheader("3. Seleccionar país")

pais = st.radio(
    "¿A qué país pertenecen los reclamos?",
    list(PAISES.keys()),
    horizontal=True,
    index=None
)

if not pais:

    st.info("Selecciona un país para continuar.")

    st.stop()


# ============================================================
# 14. CARGAR CSV
# ============================================================

st.subheader("4. Cargar archivo CSV")

archivo = st.file_uploader(
    "Selecciona tu archivo CSV UTF-8",
    type=["csv"]
)

if not archivo:

    st.info("Carga un archivo CSV para continuar.")

    st.stop()

contenido = archivo.getvalue()

try:

    columnas, filas = leer_csv(contenido)

except UnicodeDecodeError:

    st.error(
        "El archivo no está guardado en UTF-8. "
        "En Excel selecciona Guardar como → CSV UTF-8."
    )

    st.stop()


if not columnas:

    st.error("El archivo no contiene encabezados.")

    st.stop()


if not filas:

    st.error(
        "El archivo contiene los encabezados, pero no tiene registros. "
        "Agrega los datos desde la fila 2 de Excel."
    )

    st.stop()


# ============================================================
# 15. VALIDAR COLUMNAS
# ============================================================

columnas_requeridas = COLUMNAS.copy()

if pais != "El Salvador":
    columnas_requeridas += FECHA

faltan = [
    columna
    for columna in columnas_requeridas
    if columna not in columnas
]

if faltan:

    st.error(
        "Faltan las siguientes columnas: "
        + ", ".join(faltan)
    )

    st.info(
        "Descarga la plantilla de esta aplicación "
        "para utilizar los encabezados correctos."
    )

    st.stop()


# ============================================================
# 16. VALIDAR REGISTROS
# ============================================================

previas = ya_enviadas(pais)

vistas = set()

plan = []

for numero_fila, fila in enumerate(filas, start=2):

    datos, errores = preparar(pais, fila)

    guia = fila.get("No. de Guía", "").strip()

    if not guia:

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

    plan.append((info, datos))


listos = [
    registro
    for registro in plan
    if registro[0]["Estado"] == "Listo"
]

problemas = len(plan) - len(listos)


# ============================================================
# 17. VISTA PREVIA
# ============================================================

st.divider()

st.subheader("5. Resumen de registros")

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


if not listos:

    st.error(
        "No existen registros válidos para procesar. "
        "Revisa los detalles de la tabla."
    )

    st.stop()


# ============================================================
# 18. CONFIRMACIÓN
# ============================================================

st.divider()

st.subheader("6. Procesar reclamos")

if es_simulacion:

    confirmar = st.checkbox(
        f"Confirmo que deseo simular la revisión de {len(listos)} reclamos."
    )

else:

    confirmar = st.checkbox(
        f"Confirmo que deseo enviar {len(listos)} reclamos reales "
        f"a Google Forms de {pais}."
    )


if st.button(
    "▶️ Ejecutar simulación"
    if es_simulacion
    else "🚀 Enviar reclamos reales",
    type="primary",
    disabled=not confirmar,
    use_container_width=True
):

    resultados = []

    # --------------------------------------------------------
    # SIMULACIÓN
    # --------------------------------------------------------

    if es_simulacion:

        barra = st.progress(
            0.0,
            text="Preparando simulación..."
        )

        for indice, (info, datos) in enumerate(listos, start=1):

            info["Estado"] = "Simulado"

            info["Detalle"] = (
                "Datos validados. No se envió información a Google Forms."
            )

            resultados.append(info.copy())

            barra.progress(
                indice / len(listos),
                text=f"Simulando {indice} de {len(listos)}"
            )

            time.sleep(0.1)

        # Incorporar también los registros con problemas.
        resultados_completos = []

        simulados = {
            registro["Guía"]: registro
            for registro in resultados
        }

        for info, datos in plan:

            if info["Estado"] == "Listo":

                resultados_completos.append(
                    simulados.get(info["Guía"], info.copy())
                )

            else:

                resultados_completos.append(info.copy())

        st.session_state.huella = (
            pais + modo + hashlib.md5(contenido).hexdigest()
        )

        st.session_state.resultado = resultados_completos

        st.rerun()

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

        resultados_por_guia = {}

        for indice, (info, datos) in enumerate(listos, start=1):

            estado, detalle = enviar(
                sesion,
                pais,
                datos.copy()
            )

            info["Estado"] = estado
            info["Detalle"] = detalle

            resultados_por_guia[info["Guía"]] = info.copy()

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

                resultados_completos.append(info.copy())

        st.session_state.huella = (
            pais + modo + hashlib.md5(contenido).hexdigest()
        )

        st.session_state.resultado = resultados_completos

        st.rerun()


# ============================================================
# 19. RESULTADOS Y DESCARGA
# ============================================================

huella_actual = (
    pais + modo + hashlib.md5(contenido).hexdigest()
)

if st.session_state.get("huella") == huella_actual:

    st.divider()

    st.subheader("7. Resultado del proceso")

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

    for columna, estado in zip(columnas_resultado, estados):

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

    escritor = csv.DictWriter(
        salida,
        fieldnames=resultados[0].keys()
    )

    escritor.writeheader()

    escritor.writerows(resultados)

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

    if st.button("↩️ Volver a la vista previa"):

        st.session_state.pop("huella", None)

        st.session_state.pop("resultado", None)

        st.rerun()
