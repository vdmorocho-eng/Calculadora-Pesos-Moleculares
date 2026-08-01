# Proyecto: Modelización de Sistemas Complejos-UCE
# Tarea: Mes 3 - Micro-Apps Interactivas
# Estudiante: Morocho Betancourt Valeria Dayana
# Fecha de entrega: 31 de Julio del 2026


import io
import time
from datetime import datetime
from pathlib import Path

import pandas as pd
import plotly.express as px
import streamlit as st
from openpyxl.styles import Alignment, Font, PatternFill
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.lib.units import cm
from reportlab.platypus import (
    Paragraph,
    SimpleDocTemplate,
    Spacer,
    Table,
    TableStyle,
)

from utils.calculos import calcular_formula
from utils.datos import cargar_compuestos


# ---------------------------------------------------------
# Configuración general
# ---------------------------------------------------------
st.set_page_config(
    page_title="Calculadora de Pesos Moleculares",
    page_icon="🧪",
    layout="wide",
    initial_sidebar_state="expanded",
)


# ---------------------------------------------------------
# Rutas
# ---------------------------------------------------------
RUTA_HISTORIAL = Path("data/historial.csv")


# ---------------------------------------------------------
# Estilos
# ---------------------------------------------------------
st.markdown(
    """
    <style>
    .main {
        background: #f5f7fa;
    }

    h1 {
        color: #0d47a1;
    }

    div[data-testid="metric-container"] {
        background: white;
        padding: 15px;
        border-radius: 15px;
        box-shadow: 2px 2px 8px #dddddd;
    }

    .stButton > button {
        width: 100%;
        border-radius: 10px;
        font-weight: bold;
    }

    .formula-box {
        background: white;
        border-left: 6px solid #0d47a1;
        padding: 16px;
        border-radius: 10px;
        box-shadow: 1px 1px 6px #dddddd;
        margin-bottom: 14px;
    }
    </style>
    """,
    unsafe_allow_html=True,
)


# ---------------------------------------------------------
# Funciones auxiliares
# ---------------------------------------------------------
def preparar_dataframe(composicion: list[dict]) -> pd.DataFrame:
    """Normaliza los nombres de columnas devueltos por molmass."""
    df = pd.DataFrame(composicion)

    columna_porcentaje = next(
        (col for col in df.columns if "Porcentaje" in col),
        None,
    )
    columna_masa = next(
        (col for col in df.columns if "Masa" in col),
        None,
    )

    if columna_porcentaje is None:
        raise ValueError("No se encontró la columna de porcentaje.")

    if columna_masa is None:
        raise ValueError("No se encontró la columna de masa.")

    return df.rename(
        columns={
            columna_porcentaje: "Porcentaje (%)",
            columna_masa: "Masa aportada (g/mol)",
        }
    )


def guardar_historial(
    formula: str,
    compuesto: str,
    moles: float,
    masa_molar: float,
    masa_calculada: float,
) -> None:
    """Agrega el cálculo actual al archivo CSV de historial."""
    RUTA_HISTORIAL.parent.mkdir(parents=True, exist_ok=True)

    nuevo = pd.DataFrame(
        [
            {
                "Fecha": datetime.now().strftime("%d/%m/%Y %H:%M:%S"),
                "Compuesto": compuesto,
                "Formula": formula,
                "Moles": round(moles, 4),
                "Masa molar (g/mol)": round(masa_molar, 4),
                "Masa calculada (g)": round(masa_calculada, 4),
            }
        ]
    )

    if RUTA_HISTORIAL.exists():
        nuevo.to_csv(
            RUTA_HISTORIAL,
            mode="a",
            header=False,
            index=False,
            encoding="utf-8-sig",
        )
    else:
        nuevo.to_csv(
            RUTA_HISTORIAL,
            index=False,
            encoding="utf-8-sig",
        )


def cargar_historial() -> pd.DataFrame:
    """Carga el historial; devuelve una tabla vacía si todavía no existe."""
    if not RUTA_HISTORIAL.exists():
        return pd.DataFrame(
            columns=[
                "Fecha",
                "Compuesto",
                "Formula",
                "Moles",
                "Masa molar (g/mol)",
                "Masa calculada (g)",
            ]
        )

    try:
        return pd.read_csv(RUTA_HISTORIAL, encoding="utf-8-sig")
    except Exception:
        return pd.DataFrame()


def crear_csv(
    formula: str,
    masa_molar: float,
    moles: float,
    masa_calculada: float,
    df: pd.DataFrame,
) -> bytes:
    """Crea un CSV que incluye resumen y composición elemental."""
    resumen = pd.DataFrame(
        [
            {"Dato": "Formula quimica", "Valor": formula},
            {"Dato": "Masa molar (g/mol)", "Valor": masa_molar},
            {"Dato": "Cantidad de sustancia (mol)", "Valor": moles},
            {"Dato": "Masa calculada (g)", "Valor": masa_calculada},
        ]
    )

    contenido = io.StringIO()
    contenido.write("RESUMEN DEL CALCULO\n")
    resumen.to_csv(contenido, index=False)
    contenido.write("\nCOMPOSICION ELEMENTAL\n")
    df.to_csv(contenido, index=False)

    return contenido.getvalue().encode("utf-8-sig")


def crear_excel(
    formula: str,
    compuesto: str,
    masa_molar: float,
    moles: float,
    masa_calculada: float,
    df: pd.DataFrame,
) -> bytes:
    """Genera un libro de Excel con resumen y composición."""
    salida = io.BytesIO()

    resumen = pd.DataFrame(
        [
            ["Compuesto", compuesto],
            ["Formula quimica", formula],
            ["Masa molar (g/mol)", masa_molar],
            ["Cantidad de sustancia (mol)", moles],
            ["Masa calculada (g)", masa_calculada],
            ["Fecha", datetime.now().strftime("%d/%m/%Y %H:%M")],
        ],
        columns=["Dato", "Valor"],
    )

    with pd.ExcelWriter(salida, engine="openpyxl") as escritor:
        resumen.to_excel(
            escritor,
            sheet_name="Resumen",
            index=False,
        )
        df.to_excel(
            escritor,
            sheet_name="Composicion",
            index=False,
        )

        libro = escritor.book

        for nombre_hoja in ["Resumen", "Composicion"]:
            hoja = libro[nombre_hoja]

            for celda in hoja[1]:
                celda.font = Font(bold=True, color="FFFFFF")
                celda.fill = PatternFill(
                    fill_type="solid",
                    fgColor="0D47A1",
                )
                celda.alignment = Alignment(horizontal="center")

            for columna in hoja.columns:
                ancho = max(
                    len(str(celda.value)) if celda.value is not None else 0
                    for celda in columna
                )
                letra = columna[0].column_letter
                hoja.column_dimensions[letra].width = min(ancho + 3, 35)

    salida.seek(0)
    return salida.getvalue()


def crear_pdf(
    formula: str,
    compuesto: str,
    masa_molar: float,
    moles: float,
    masa_calculada: float,
    df: pd.DataFrame,
) -> bytes:
    """Genera un reporte PDF sencillo y profesional."""
    salida = io.BytesIO()

    documento = SimpleDocTemplate(
        salida,
        pagesize=A4,
        rightMargin=1.7 * cm,
        leftMargin=1.7 * cm,
        topMargin=1.5 * cm,
        bottomMargin=1.5 * cm,
    )

    estilos = getSampleStyleSheet()
    elementos = []

    titulo = estilos["Title"]
    titulo.textColor = colors.HexColor("#0D47A1")

    elementos.append(
        Paragraph("Calculadora de Pesos Moleculares", titulo)
    )
    elementos.append(Spacer(1, 0.4 * cm))
    elementos.append(
        Paragraph(
            "Versión 1.0",
            estilos["Heading3"],
        )
    )
    elementos.append(
        Paragraph(
            "Desarrollado con Python • Streamlit",
            estilos["BodyText"],
        )
    )
    elementos.append(Spacer(1, 0.5 * cm))

    resumen_datos = [
        ["Dato", "Resultado"],
        ["Compuesto", compuesto],
        ["Formula quimica", formula],
        ["Masa molar", f"{masa_molar:.4f} g/mol"],
        ["Cantidad de sustancia", f"{moles:.4f} mol"],
        ["Masa calculada", f"{masa_calculada:.4f} g"],
        ["Fecha", datetime.now().strftime("%d/%m/%Y %H:%M")],
    ]

    tabla_resumen = Table(
        resumen_datos,
        colWidths=[6 * cm, 10 * cm],
    )
    tabla_resumen.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#0D47A1")),
                ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
                ("GRID", (0, 0), (-1, -1), 0.5, colors.grey),
                ("BACKGROUND", (0, 1), (-1, -1), colors.whitesmoke),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("LEFTPADDING", (0, 0), (-1, -1), 7),
                ("RIGHTPADDING", (0, 0), (-1, -1), 7),
                ("TOPPADDING", (0, 0), (-1, -1), 6),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
            ]
        )
    )

    elementos.append(tabla_resumen)
    elementos.append(Spacer(1, 0.7 * cm))
    elementos.append(
        Paragraph("Composicion elemental", estilos["Heading2"])
    )
    elementos.append(Spacer(1, 0.3 * cm))

    datos_tabla = [list(df.columns)]
    for fila in df.itertuples(index=False):
        datos_tabla.append([str(valor) for valor in fila])

    anchos = [3.2 * cm, 3.2 * cm, 5.2 * cm, 4.2 * cm]

    tabla_composicion = Table(
        datos_tabla,
        colWidths=anchos[: len(df.columns)],
        repeatRows=1,
    )
    tabla_composicion.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1565C0")),
                ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
                ("GRID", (0, 0), (-1, -1), 0.5, colors.grey),
                ("ALIGN", (1, 1), (-1, -1), "CENTER"),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("ROWBACKGROUNDS", (0, 1), (-1, -1), [
                    colors.white,
                    colors.HexColor("#E3F2FD"),
                ]),
                ("FONTSIZE", (0, 0), (-1, -1), 8),
                ("TOPPADDING", (0, 0), (-1, -1), 5),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
            ]
        )
    )

    elementos.append(tabla_composicion)
    elementos.append(Spacer(1, 0.6 * cm))
    elementos.append(
        Paragraph(
            "Ecuacion utilizada: masa = numero de moles x masa molar.",
            estilos["BodyText"],
        )
    )

    documento.build(elementos)
    salida.seek(0)
    return salida.getvalue()


# ---------------------------------------------------------
# Cargar base de compuestos
# ---------------------------------------------------------
try:
    compuestos = cargar_compuestos()
except FileNotFoundError:
    st.error(
        "No se encontro data/compuestos.json. "
        "Comprueba que el archivo exista dentro de la carpeta data."
    )
    st.stop()
except Exception as error:
    st.error(f"No fue posible cargar la base de compuestos: {error}")
    st.stop()


# ---------------------------------------------------------
# Encabezado y navegación
# ---------------------------------------------------------
st.title("👩🏻‍🔬 Calculadora de Pesos Moleculares")
st.subheader("Masa molar, masa de sustancia y análisis elemental")

seccion = st.sidebar.radio(
    "Navegación",
    ["🧮 Calculadora", "📚 Historial"],
)

st.sidebar.markdown("---")
st.sidebar.markdown("""
### Calculadora de Pesos Moleculares

**Versión 1.0**

Desarrollado con Python • Streamlit
""")


# =========================================================
# SECCIÓN CALCULADORA
# =========================================================
if seccion == "🧮 Calculadora":
    st.write(
        "Selecciona un compuesto frecuente o escribe una fórmula química. "
        "Después ajusta los moles y analiza su composición."
    )

    st.sidebar.header("🧫 Compuestos frecuentes")

    nombre = st.sidebar.selectbox(
        "Selecciona un compuesto",
        ["Escribir manualmente"] + list(compuestos.keys()),
    )

    if nombre == "Escribir manualmente":
        formula = st.text_input(
            "Escribe la fórmula química",
            placeholder="Ejemplo: H2SO4",
        )
        nombre_reporte = "Compuesto ingresado manualmente"
    else:
        formula = st.text_input(
            "Fórmula química",
            value=compuestos[nombre],
        )
        nombre_reporte = nombre
        st.sidebar.success(f"Fórmula seleccionada: {compuestos[nombre]}")

    st.markdown("### ⚖️ Cantidad de sustancia")

    moles = st.slider(
        "Selecciona el número de moles",
        min_value=0.01,
        max_value=10.00,
        value=1.00,
        step=0.01,
        help="La masa se obtiene multiplicando los moles por la masa molar.",
    )

    st.caption(f"Valor seleccionado: **{moles:.2f} mol**")

    if st.button("🧮 Calcular", type="primary"):
        if not formula.strip():
            st.warning("Debes ingresar una fórmula química.")
        else:
            with st.spinner("Analizando fórmula..."):
                time.sleep(0.5)
                resultado = calcular_formula(formula)

            if resultado["valido"]:
                masa_molar = float(resultado["masa"])
                masa_calculada = moles * masa_molar

                try:
                    df = preparar_dataframe(resultado["composicion"])
                except ValueError as error:
                    st.error(f"No fue posible preparar los resultados: {error}")
                    st.stop()

                guardar_historial(
                    formula=formula,
                    compuesto=nombre_reporte,
                    moles=moles,
                    masa_molar=masa_molar,
                    masa_calculada=masa_calculada,
                )

                st.success(
                    "✅ Cálculo realizado y guardado en el historial."
                )

                st.markdown(
                    f"""
                    <div class="formula-box">
                        <strong>Fórmula analizada:</strong> {formula}<br>
                        <strong>Compuesto:</strong> {nombre_reporte}
                    </div>
                    """,
                    unsafe_allow_html=True,
                )

                c1, c2, c3, c4 = st.columns(4)

                c1.metric("🧪 Masa molar", f"{masa_molar:.4f} g/mol")
                c2.metric("⚛️ Elementos", resultado["elementos"])
                c3.metric("🔬 Átomos totales", resultado["atomos"])
                c4.metric("⚖️ Masa calculada", f"{masa_calculada:.4f} g")

                st.info(
                    f"Para **{moles:.2f} mol** de **{formula}**, "
                    f"la masa es **{masa_calculada:.4f} g**."
                )

                st.latex(
                    rf"m = n \times M = {moles:.2f}\ mol \times "
                    rf"{masa_molar:.4f}\ \frac{{g}}{{mol}} = "
                    rf"{masa_calculada:.4f}\ g"
                )

                st.divider()
                st.markdown("## 📋 Composición elemental")

                st.dataframe(
                    df,
                    use_container_width=True,
                    hide_index=True,
                )

                st.divider()
                st.markdown("## 📊 Análisis gráfico")

                tab1, tab2, tab3 = st.tabs(
                    [
                        "🥧 Porcentaje en masa",
                        "📊 Cantidad de átomos",
                        "🌳 Aporte de masa",
                    ]
                )

                with tab1:
                    figura_pastel = px.pie(
                        df,
                        names="Elemento",
                        values="Porcentaje (%)",
                        title=f"Porcentaje en masa de {formula}",
                        hole=0.38,
                    )
                    figura_pastel.update_traces(
                        textposition="inside",
                        textinfo="percent+label",
                    )
                    st.plotly_chart(
                        figura_pastel,
                        use_container_width=True,
                    )

                with tab2:
                    figura_barras = px.bar(
                        df,
                        x="Elemento",
                        y="Cantidad",
                        title=f"Número de átomos en {formula}",
                        text="Cantidad",
                    )
                    figura_barras.update_traces(textposition="outside")
                    st.plotly_chart(
                        figura_barras,
                        use_container_width=True,
                    )

                with tab3:
                    figura_treemap = px.treemap(
                        df,
                        path=["Elemento"],
                        values="Masa aportada (g/mol)",
                        title=f"Aporte a la masa molar de {formula}",
                    )
                    st.plotly_chart(
                        figura_treemap,
                        use_container_width=True,
                    )

                st.divider()
                st.markdown("## 🔎 Interpretación automática")

                elemento_mayor_masa = df.loc[
                    df["Porcentaje (%)"].idxmax(),
                    "Elemento",
                ]
                porcentaje_mayor = df["Porcentaje (%)"].max()

                elemento_mas_abundante = df.loc[
                    df["Cantidad"].idxmax(),
                    "Elemento",
                ]
                cantidad_mayor = df["Cantidad"].max()

                st.write(
                    f"El elemento con mayor aporte a la masa es "
                    f"**{elemento_mayor_masa}**, con "
                    f"**{porcentaje_mayor:.2f} %**."
                )
                st.write(
                    f"El elemento con mayor número de átomos es "
                    f"**{elemento_mas_abundante}**, con "
                    f"**{cantidad_mayor}** átomo(s)."
                )

                st.divider()
                st.markdown("## ⬇️ Descargar resultados")

                csv_bytes = crear_csv(
                    formula,
                    masa_molar,
                    moles,
                    masa_calculada,
                    df,
                )
                excel_bytes = crear_excel(
                    formula,
                    nombre_reporte,
                    masa_molar,
                    moles,
                    masa_calculada,
                    df,
                )
                pdf_bytes = crear_pdf(
                    formula,
                    nombre_reporte,
                    masa_molar,
                    moles,
                    masa_calculada,
                    df,
                )

                d1, d2, d3 = st.columns(3)

                with d1:
                    st.download_button(
                        "📊 Descargar CSV",
                        data=csv_bytes,
                        file_name=f"resultado_{formula}.csv",
                        mime="text/csv",
                        use_container_width=True,
                    )

                with d2:
                    st.download_button(
                        "📗 Descargar Excel",
                        data=excel_bytes,
                        file_name=f"resultado_{formula}.xlsx",
                        mime=(
                            "application/vnd.openxmlformats-officedocument."
                            "spreadsheetml.sheet"
                        ),
                        use_container_width=True,
                    )

                with d3:
                    st.download_button(
                        "📄 Descargar PDF",
                        data=pdf_bytes,
                        file_name=f"reporte_{formula}.pdf",
                        mime="application/pdf",
                        use_container_width=True,
                    )

            else:
                st.error(resultado["error"])


# =========================================================
# SECCIÓN HISTORIAL
# =========================================================
else:
    st.markdown("## 📚 Historial de cálculos")

    historial = cargar_historial()

    if historial.empty:
        st.info(
            "Todavía no existen cálculos guardados. "
            "Realiza un cálculo para crear el historial."
        )
    else:
        h1, h2, h3 = st.columns(3)

        h1.metric("Cálculos realizados", len(historial))

        promedio = historial["Masa molar (g/mol)"].mean()
        h2.metric("Masa molar promedio", f"{promedio:.4f} g/mol")

        ultimo = historial.iloc[-1]["Formula"]
        h3.metric("Última fórmula", ultimo)

        st.dataframe(
            historial.iloc[::-1],
            use_container_width=True,
            hide_index=True,
        )

        st.download_button(
            "⬇️ Descargar historial completo",
            data=historial.to_csv(
                index=False,
            ).encode("utf-8-sig"),
            file_name="historial_calculos.csv",
            mime="text/csv",
            use_container_width=True,
        )

        if st.button("🗑️ Borrar historial"):
            try:
                RUTA_HISTORIAL.unlink(missing_ok=True)
                st.success("Historial eliminado.")
                st.rerun()
            except Exception as error:
                st.error(f"No fue posible borrar el historial: {error}")

