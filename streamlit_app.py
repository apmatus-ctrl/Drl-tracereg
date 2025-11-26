"""Streamlit app para consultar registros sanitarios del ISP por número de registro.

La aplicación realiza webscraping sobre https://registrosanitario.ispch.gob.cl/ y
arma una tabla con los resultados de varias consultas. También permite descargar
los datos en Excel.
"""

from __future__ import annotations

import re
from io import BytesIO
from typing import Dict, List, Tuple

import pandas as pd
import requests
import streamlit as st
from bs4 import BeautifulSoup

# ----------------- CONFIGURACIÓN -----------------
st.set_page_config(
    page_title="Registros sanitarios ISP", page_icon="📑", layout="wide"
)

DEFAULT_SEARCH_URL = (
    "https://registrosanitario.ispch.gob.cl/RegistroSanitario/Resultado"
)
DEFAULT_QUERY_PARAM = "numeroRegistro"
REGEX_REGISTRO = re.compile(r"^F-\d{5}/\d{2}$", re.IGNORECASE)
HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (X11; Linux x86_64) AppleWebKit/537.36 "
        "(KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36"
    )
}

# ----------------- UTILIDADES -----------------

def parse_registro_list(raw_input: str) -> Tuple[List[str], List[str]]:
    """Separa la entrada libre en registros válidos e inválidos.

    Devuelve una tupla (validos, invalidos) en el mismo orden de aparición.
    """

    registros: List[str] = []
    invalidos: List[str] = []
    for linea in raw_input.replace(",", "\n").splitlines():
        numero = linea.strip().upper()
        if not numero:
            continue
        if REGEX_REGISTRO.match(numero):
            registros.append(numero)
        else:
            invalidos.append(numero)
    # eliminar duplicados preservando orden
    vistos = set()
    dedup: List[str] = []
    for num in registros:
        if num not in vistos:
            dedup.append(num)
            vistos.add(num)
    return dedup, invalidos


def extraer_datos(html: str) -> Dict[str, str]:
    """Intenta extraer pares clave/valor desde tablas o listas de definición.

    La estructura del sitio del ISP puede cambiar, por lo que se usa un
    recolector flexible que busca filas con dos celdas (clave y valor) o
    elementos <dt>/<dd>.
    """

    soup = BeautifulSoup(html, "html.parser")
    data: Dict[str, str] = {}

    for table in soup.find_all("table"):
        for row in table.find_all("tr"):
            cells = row.find_all(["th", "td"])
            if len(cells) < 2:
                continue
            key = cells[0].get_text(" ", strip=True)
            value = " ".join(c.get_text(" ", strip=True) for c in cells[1:])
            if key and value:
                data[key] = value

    # Buscar en listas de definición
    for dl in soup.find_all("dl"):
        for dt, dd in zip(dl.find_all("dt"), dl.find_all("dd")):
            key = dt.get_text(" ", strip=True)
            value = dd.get_text(" ", strip=True)
            if key and value:
                data[key] = value

    return data


@st.cache_data(show_spinner=False)
def consultar_registro(
    numero: str, search_url: str, query_param: str, timeout: int
) -> Dict[str, str]:
    """Consulta un número de registro y devuelve un diccionario con datos.

    Lanza una excepción con detalle si la página no se puede obtener o no
    contiene pares clave/valor.
    """

    try:
        respuesta = requests.get(
            search_url,
            params={query_param: numero},
            headers=HEADERS,
            timeout=timeout,
        )
        respuesta.raise_for_status()
    except requests.RequestException as exc:  # pragma: no cover - manejo de red
        raise RuntimeError(f"No se pudo obtener el registro {numero}: {exc}") from exc

    datos = extraer_datos(respuesta.text)
    if not datos:
        raise RuntimeError(
            "La página se descargó correctamente pero no se encontraron datos "
            "estructurados. Verifica que la URL y el nombre del parámetro "
            "coincidan con el buscador del ISP."
        )

    datos_ordenados = {"Número de registro": numero}
    datos_ordenados.update(datos)
    return datos_ordenados


def generar_excel(df: pd.DataFrame) -> bytes:
    buffer = BytesIO()
    with pd.ExcelWriter(buffer, engine="xlsxwriter") as writer:
        df.to_excel(writer, index=False, sheet_name="registros")
    return buffer.getvalue()


# ----------------- UI -----------------
st.title("📑 Buscador de registros sanitarios (ISP)")
st.write(
    "Ingresa números con formato **F-12345/67** para extraer los datos del "
    "buscador de registros sanitarios del ISP y descargarlos en Excel."
)

with st.sidebar:
    st.header("Ajustes de scraping")
    search_url = st.text_input("URL de búsqueda", value=DEFAULT_SEARCH_URL)
    query_param = st.text_input("Nombre del parámetro", value=DEFAULT_QUERY_PARAM)
    timeout = st.slider("Tiempo de espera (segundos)", 5, 60, value=20)
    st.caption(
        "Si el sitio cambia, ajusta la URL o el nombre del parámetro que recibe "
        "el número de registro (por ejemplo `NumeroRegistro` o `nroRegistro`)."
    )

texto_predeterminado = "\n".join(
    ["F-12345/23", "F-67890/24", "F-11111/21"]
)
texto_registros = st.text_area(
    "Números de registro (uno por línea o separados por coma)",
    height=150,
    value=texto_predeterminado,
)

registros, invalidos = parse_registro_list(texto_registros)
if invalidos:
    st.warning(
        "Se ignoraron los siguientes valores por no cumplir el formato F-12345/67: "
        + ", ".join(invalidos)
    )

col1, col2 = st.columns([2, 1])
with col1:
    st.write(f"Registros a consultar: **{len(registros)}**")
with col2:
    iniciar = st.button("🔎 Consultar", use_container_width=True)

resultados: List[Dict[str, str]] = []
errores: List[Tuple[str, str]] = []

if iniciar and registros:
    with st.spinner("Consultando registros en el ISP..."):
        for numero in registros:
            try:
                datos = consultar_registro(numero, search_url, query_param, timeout)
                resultados.append(datos)
            except Exception as exc:  # pragma: no cover - manejo de ejecución
                errores.append((numero, str(exc)))

if resultados:
    df_resultados = pd.DataFrame(resultados)
    columnas = ["Número de registro"] + [
        c for c in df_resultados.columns if c != "Número de registro"
    ]
    df_resultados = df_resultados[columnas]

    st.subheader("Resultados")
    st.dataframe(df_resultados, use_container_width=True, height=420)

    excel_bytes = generar_excel(df_resultados)
    st.download_button(
        "⬇️ Descargar Excel",
        data=excel_bytes,
        file_name="registros_isp.xlsx",
        mime=(
            "application/vnd.openxmlformats-officedocument."
            "spreadsheetml.sheet"
        ),
        use_container_width=True,
    )

if errores:
    st.subheader("Registros con error")
    for numero, msg in errores:
        st.error(f"{numero}: {msg}")

if not iniciar:
    st.info(
        "Escribe uno o más números de registro y presiona **Consultar**. "
        "La aplicación descargará la información pública del ISP."
    )
