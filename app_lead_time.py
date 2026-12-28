import io
import os

import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
import streamlit as st

from reportlab.lib import colors
from reportlab.lib.pagesizes import landscape, letter
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.platypus import (
    Image as RLImage,
    Paragraph,
    SimpleDocTemplate,
    Spacer,
    Table,
    TableStyle,
)

# ============================================================
# CONFIGURACIÓN GENERAL DE LA PÁGINA Y ESTILO GRÁFICO
# ============================================================

st.set_page_config(
    page_title="Dashboard COMEX",
    page_icon="📊",
    layout="wide",
)

# Ajuste global de tipografía y estética en Matplotlib
plt.rcParams.update({
    "font.sans-serif": "DejaVu Sans",
    "font.family": "sans-serif",
    "axes.edgecolor": "#E0E0E0",
    "axes.linewidth": 0.8,
})

st.title("Control de Flujo de Comercio Exterior - AGCO Parts")
st.caption("Dashboard de Lead Time y operaciones logísticas (Deduplicación Estricta 1 a 1 + Promedio por Proceso)")
st.markdown("---")


# ============================================================
# CONFIGURACIÓN DE ARCHIVOS Y CONSTANTES
# ============================================================

NOMBRES_POSIBLES_EXCEL = [
    "datos_lead_time_3.xlsx",
    "datos_lead_time.xlsx",
    "Datos_lead_time.xlsx",
    "datos_lead_time.xls",
    "Datos_lead_time.xls",
    "datos_lead_time.xlsx.xlsx",
]

MAPA_MESES = {
    1: "Ene", 2: "Feb", 3: "Mar", 4: "Abr",
    5: "May", 6: "Jun", 7: "Jul", 8: "Ago",
    9: "Sep", 10: "Oct", 11: "Nov", 12: "Dic",
}

ETAPAS = ["PICK UP", "BOOKING", "TRANSIT", "ADUANA"]

COLORES_ETAPAS = ["#2C3E50", "#E67E22", "#95A5A6", "#C0392B"]  # Azul oscuro, Naranja, Gris, Rojo

COLORES_PIE = [
    "#E67E22", "#2C3E50", "#C0392B", "#7F8C8D",
    "#F39C12", "#900C3F", "#BDC3C7", "#34495E"
]

OBJETIVOS = {
    "LEAD TIME": 40,
    "PICK UP": 3,
    "BOOKING": 4,
    "TRANSIT": 25,
    "ADUANA": 5,
}


# ============================================================
# FUNCIONES AUXILIARES
# ============================================================

def buscar_archivo(lista_archivos):
    for archivo in lista_archivos:
        if os.path.exists(archivo):
            return archivo
    return None


def buscar_col(columnas, nombres_posibles):
    columnas_map = {str(col).strip().upper(): col for col in columnas}
    for nombre in nombres_posibles:
        nombre = str(nombre).strip().upper()
        if nombre in columnas_map:
            return columnas_map[nombre]

    for nombre in nombres_posibles:
        nombre = str(nombre).strip().upper()
        coincidencia = next(
            (columnas_map[col] for col in columnas_map if nombre in col),
            None
        )
        if coincidencia:
            return coincidencia
    return None


def limpiar_texto(serie, valor_default="DESCONOCIDO"):
    resultado = serie.astype("string").str.strip().str.upper()
    valores_invalidos = {"NAN", "NONE", "NULL", "<NA>", ""}
    resultado = resultado.replace(list(valores_invalidos), pd.NA)
    return resultado.fillna(valor_default)


# ============================================================
# CARGAR Y PROCESAR DATOS
# ============================================================

@st.cache_data(show_spinner="Cargando información del Excel...", ttl=3600)
def cargar_datos():
    nombre_excel = buscar_archivo(NOMBRES_POSIBLES_EXCEL)

    if nombre_excel is None:
        st.error(
            "No se encontró el archivo Excel.\n\n"
            "Verifica que el archivo exista en la misma carpeta del programa:\n\n"
            + "\n".join(f"- {x}" for x in NOMBRES_POSIBLES_EXCEL)
        )
        return None

    try:
        if nombre_excel.lower().endswith(".xls"):
            df = pd.read_excel(nombre_excel, engine="xlrd")
        else:
            df = pd.read_excel(nombre_excel, engine="openpyxl")

        if df.empty:
            st.error("El archivo Excel está vacío.")
            return None

        df.columns = [str(c).strip() for c in df.columns]

        # 1. IDENTIFICAR Y LIMPIAR LA COLUMNA DE PROCESO
        col_proceso = buscar_col(df.columns, ["PROCESO", "PROCESOS", "NRO_PROCESO"])
        if not col_proceso:
            st.error("No se encontró la columna 'PROCESO' en el Excel.")
            return None

        df["PROCESO_CLEAN"] = df[col_proceso].astype(str).str.strip().str.upper()

        # 2. EXTRAER COLUMNAS DE ETAPAS
        col_pickup = buscar_col(df.columns, ["PICK UP", "PICKUP", "PICK_UP", "Pick up"])
        col_booking = buscar_col(df.columns, ["BOOKING", "Booking"])
        col_transito = buscar_col(df.columns, ["TRANSITO", "TRANSIT", "Transito"])
        col_aduana = buscar_col(df.columns, ["ADUANA", "Aduana"])
        col_leadtime = buscar_col(df.columns, ["LEAD TIME TOTAL", "LEAD_TIME_TOTAL", "LEAD TIME", "Lead time total"])

        df["_PICK_UP"] = pd.to_numeric(df[col_pickup], errors="coerce").fillna(0).clip(lower=0) if col_pickup else 0.0
        df["_BOOKING"] = pd.to_numeric(df[col_booking], errors="coerce").fillna(0).clip(lower=0) if col_booking else 0.0
        df["_TRANSIT"] = pd.to_numeric(df[col_transito], errors="coerce").fillna(0).clip(lower=0) if col_transito else 0.0
        df["_ADUANA"] = pd.to_numeric(df[col_aduana], errors="coerce").fillna(0).clip(lower=0) if col_aduana else 0.0

        if col_leadtime:
            df["_LEAD_TIME_TOTAL"] = pd.to_numeric(df[col_leadtime], errors="coerce").fillna(0).clip(lower=0)
        else:
            df["_LEAD_TIME_TOTAL"] = df["_PICK_UP"] + df["_BOOKING"] + df["_TRANSIT"] + df["_ADUANA"]

        # 3. FECHAS
        col_cerrado = buscar_col(df.columns, ["FECHA_DE_RECEPCION", "FECHA_RECEPCION", "FECHA_PROCESO_CERRADO", "FECHA_LIBERACION_DI"])
        col_reg_di = buscar_col(df.columns, ["FECHA_REGISTRO_DI", "FECHA_OFICIALIZACION"])
        col_eta = buscar_col(df.columns, ["ETA", "FECHA_ETA"])
        col_pickup_f = buscar_col(df.columns, ["FECHA_PICK_UP", "PICKUP_DATE"])
        col_factura = buscar_col(df.columns, ["FECHA_FACTURA", "FECHA_PROCESO"])

        columnas_fechas = [c for c in [col_cerrado, col_reg_di, col_eta, col_pickup_f, col_factura] if c is not None]
        for c in columnas_fechas:
            df[c] = pd.to_datetime(df[c], errors="coerce")

        df["FECHA_REFERENCIA"] = df[col_cerrado] if col_cerrado is not None else pd.NaT

        for fallback in [col_reg_di, col_eta, col_pickup_f, col_factura]:
            if fallback is not None:
                df["FECHA_REFERENCIA"] = df["FECHA_REFERENCIA"].fillna(df[fallback])

        # 4. ATRIBUTOS
        col_pais = buscar_col(df.columns, ["PAIS_PROCEDENCIA", "PAIS_DE_PROCEDENCIA", "PAIS_ORIGEN", "PAIS"])
        df["PAIS_FINAL"] = limpiar_texto(df[col_pais]) if col_pais is not None else "DESCONOCIDO"

        col_exp = buscar_col(df.columns, ["EXPORTADOR", "PROVEEDOR", "SUPPLIER"])
        df["PROVEEDOR_BASE"] = limpiar_texto(df[col_exp], "GENERAL") if col_exp is not None else "GENERAL"
        df["PROVEEDOR_PAIS"] = df["PROVEEDOR_BASE"] + " (" + df["PAIS_FINAL"] + ")"

        col_modal = buscar_col(df.columns, ["VIA_DE_TRANSPORTE", "MODAL", "VIA"])
        df["MODAL_FINAL"] = limpiar_texto(df[col_modal]) if col_modal is not None else "DESCONOCIDO"

        # 5. AGREGACIÓN CORRECTA POR PROCESO
        agg_dict = {
            "_PICK_UP": "mean",
            "_BOOKING": "mean",
            "_TRANSIT": "mean",
            "_ADUANA": "mean",
            "_LEAD_TIME_TOTAL": "mean",
            "FECHA_REFERENCIA": "first",
            "PAIS_FINAL": "first",
            "PROVEEDOR_BASE": "first",
            "PROVEEDOR_PAIS": "first",
            "MODAL_FINAL": "first",
        }

        df = df.groupby("PROCESO_CLEAN", as_index=False).agg(agg_dict).reset_index(drop=True)

        df = df.rename(columns={
            "_PICK_UP": "PICK UP",
            "_BOOKING": "BOOKING",
            "_TRANSIT": "TRANSIT",
            "_ADUANA": "ADUANA",
            "_LEAD_TIME_TOTAL": "LEAD_TIME_TOTAL",
        })

        df["LEAD_TIME_TOTAL"] = df["PICK UP"] + df["BOOKING"] + df["TRANSIT"] + df["ADUANA"]
        df["ANIO"] = df["FECHA_REFERENCIA"].dt.year
        df["MES_NUM"] = df["FECHA_REFERENCIA"].dt.month
        df["MES_TXT"] = df["MES_NUM"].map(MAPA_MESES).fillna("S/D")

        return df

    except Exception as error:
        st.error(f"Error al leer/procesar el Excel:\n\n{error}")
        return None


# ============================================================
# GENERAR REPORTES PDF
# ============================================================

def generar_pdf(df_filtrado, fig_grafico, etapas, total_operaciones, lead_time_promedio):
    buffer = io.BytesIO()
    doc = SimpleDocTemplate(
        buffer,
        pagesize=landscape(letter),
        rightMargin=25,
        leftMargin=25,
        topMargin=25,
        bottomMargin=25,
    )

    styles = getSampleStyleSheet()
    titulo_style = ParagraphStyle(
        "TituloPDF",
        parent=styles["Heading1"],
        fontSize=17,
        textColor=colors.HexColor("#E67E22"),
        spaceAfter=12,
    )

    story = [
        Paragraph("Reporte de Lead Time - AGCO Parts", titulo_style),
        Spacer(1, 10),
        Paragraph(
            f"<b>Operaciones Únicas:</b> {total_operaciones}<br/><b>Lead Time Promedio:</b> {lead_time_promedio:.1f} días",
            styles["BodyText"]
        ),
        Spacer(1, 10)
    ]

    if fig_grafico is not None:
        img_buffer = io.BytesIO()
        fig_grafico.savefig(img_buffer, format="png", bbox_inches="tight", dpi=130)
        img_buffer.seek(0)
        story.append(RLImage(img_buffer, width=740, height=330))
        story.append(Spacer(1, 15))

    if not df_filtrado.empty and "PROVEEDOR_PAIS" in df_filtrado.columns:
        story.append(Paragraph("<b>Resumen Promedio de Días por Proveedor / País / Modal</b>", styles["Heading3"]))
        story.append(Spacer(1, 5))

        df_resumen = (
            df_filtrado
            .groupby(["MODAL_FINAL", "PAIS_FINAL", "PROVEEDOR_PAIS"])[etapas]
            .mean()
            .round(1)
            .reset_index()
        )

        encabezado = ["Modal", "País", "Proveedor", "Pick Up", "Booking", "Transit", "Aduana"]
        data_tabla = [encabezado]

        for _, row in df_resumen.iterrows():
            data_tabla.append([
                str(row["MODAL_FINAL"]),
                str(row["PAIS_FINAL"]),
                str(row["PROVEEDOR_PAIS"]),
                f'{row["PICK UP"]:.1f} d',
                f'{row["BOOKING"]:.1f} d',
                f'{row["TRANSIT"]:.1f} d',
                f'{row["ADUANA"]:.1f} d',
            ])

        tabla = Table(data_tabla, repeatRows=1, colWidths=[70, 95, 267, 70, 70, 70, 70])
        tabla.setStyle(
            TableStyle([
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#2C3E50")),
                ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
                ("ALIGN", (0, 0), (-1, -1), "CENTER"),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("FONTSIZE", (0, 0), (-1, -1), 7),
                ("BOTTOMPADDING", (0, 0), (-1, 0), 6),
                ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#CCCCCC")),
                ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F5F5F5")]),
            ])
        )
        story.append(tabla)

    doc.build(story)
    buffer.seek(0)
    return buffer.getvalue()


# ============================================================
# EJECUCIÓN PRINCIPAL DEL DASHBOARD
# ============================================================

df_raw = cargar_datos()

if df_raw is not None and not df_raw.empty:
    df = df_raw.copy()

    # ========================================================
    # SIDEBAR / FILTROS
    # ========================================================
    st.sidebar.header("Filtros del Tablero")

    anios_disponibles = sorted([int(a) for a in df["ANIO"].dropna().unique()], reverse=True)
    if anios_disponibles:
        anio_sel = st.sidebar.selectbox("Año:", options=anios_disponibles, index=0)
        df = df[df["ANIO"] == anio_sel]

    st.sidebar.subheader("Rango de Meses")
    mes_inicio, mes_fin = st.sidebar.select_slider(
        "Desde / Hasta:",
        options=list(MAPA_MESES.keys()),
        value=(min(MAPA_MESES.keys()), max(MAPA_MESES.keys())),
        format_func=lambda x: MAPA_MESES[x],
    )

    if mes_inicio <= mes_fin:
        df = df[df["MES_NUM"].between(mes_inicio, mes_fin)]

    paises_disponibles = (
        df.groupby("PAIS_FINAL")["PROCESO_CLEAN"]
        .nunique()
        .sort_values(ascending=False)
        .index
        .tolist()
    )
    paises_disponibles = [p for p in paises_disponibles if p not in ["NAN", "NONE", "DESCONOCIDO"]]

    pais_sel = st.sidebar.multiselect("PAÍS DE PROCEDENCIA:", options=paises_disponibles, default=paises_disponibles)
    if pais_sel:
        df = df[df["PAIS_FINAL"].isin(pais_sel)]

    opciones_proveedores = sorted(df["PROVEEDOR_PAIS"].dropna().unique())
    exps = st.sidebar.multiselect("PROVEEDOR:", options=opciones_proveedores, default=opciones_proveedores)
    if exps:
        df = df[df["PROVEEDOR_PAIS"].isin(exps)]

    modales_disponibles = sorted([m for m in df["MODAL_FINAL"].dropna().unique() if m not in ["NAN", "NONE"]])
    modal_sel = st.sidebar.selectbox("MODAL:", options=["Todos los Modales"] + modales_disponibles)

    if modal_sel != "Todos los Modales":
        df_filtrado_grafico = df[df["MODAL_FINAL"] == modal_sel].copy()
    else:
        df_filtrado_grafico = df.copy()

    if df_filtrado_grafico.empty:
        st.warning("No existen operaciones para los filtros seleccionados.")
        st.stop()

    st.sidebar.markdown("---")
    st.sidebar.markdown("### Control de Verificación")
    st.sidebar.write(df_filtrado_grafico["PROCESO_CLEAN"].value_counts())

    # ========================================================
    # KPIs PRINCIPALES
    # ========================================================
    st.markdown("### Indicadores Principales")

    total_operaciones = len(df_filtrado_grafico)
    lead_time_promedio = df_filtrado_grafico["LEAD_TIME_TOTAL"].mean()
    pickup_promedio = df_filtrado_grafico["PICK UP"].mean()
    booking_promedio = df_filtrado_grafico["BOOKING"].mean()
    transit_promedio = df_filtrado_grafico["TRANSIT"].mean()
    aduana_promedio = df_filtrado_grafico["ADUANA"].mean()

    col1, col2, col3, col4, col5, col6 = st.columns(6)

    col1.metric("Operaciones Únicas", f"{total_operaciones:,}")
    col2.metric("Lead Time Total", f"{lead_time_promedio:.1f} d", f"{lead_time_promedio - OBJETIVOS['LEAD TIME']:+.1f}")
    col3.metric("Pick Up", f"{pickup_promedio:.1f} d", f"{pickup_promedio - OBJETIVOS['PICK UP']:+.1f}")
    col4.metric("Booking", f"{booking_promedio:.1f} d", f"{booking_promedio - OBJETIVOS['BOOKING']:+.1f}")
    col5.metric("Transit", f"{transit_promedio:.1f} d", f"{transit_promedio - OBJETIVOS['TRANSIT']:+.1f}")
    col6.metric("Aduana", f"{aduana_promedio:.1f} d", f"{aduana_promedio - OBJETIVOS['ADUANA']:+.1f}")

    # ========================================================
    # EVOLUCIÓN ACUMULADA DE PROCESOS
    # ========================================================
    st.markdown("---")
    st.markdown("### Evolución Acumulada de Procesos")

    df_evolucion = (
        df_filtrado_grafico
        .groupby("MES_NUM")["PROCESO_CLEAN"]
        .nunique()
        .reset_index(name="Procesos")
    )
    meses = pd.DataFrame({"MES_NUM": range(mes_inicio, mes_fin + 1)})
    df_evolucion = meses.merge(df_evolucion, on="MES_NUM", how="left").fillna(0)
    df_evolucion["Procesos"] = df_evolucion["Procesos"].astype(int)
    df_evolucion["Acumulado"] = df_evolucion["Procesos"].cumsum()
    df_evolucion["Mes"] = df_evolucion["MES_NUM"].map(MAPA_MESES)

    fig_linea, ax = plt.subplots(figsize=(12, 4))
    ax.plot(
        df_evolucion["Mes"], df_evolucion["Acumulado"],
        marker="o", linewidth=2.5, color="#0F3B73", markersize=6
    )

    for i, valor in enumerate(df_evolucion["Acumulado"]):
        ax.annotate(
            str(valor), (i, valor),
            textcoords="offset points", xytext=(0, 8),
            ha="center", fontsize=9, fontweight="bold", color="#0F3B73"
        )

    ax.set_title("Evolución Acumulada de Procesos Cerrados", fontsize=11, fontweight="bold", pad=12)
    ax.set_ylabel("Procesos Acumulados", fontsize=9)
    ax.spines['top'].set_visible(False)
    ax.spines['right'].set_visible(False)
    ax.grid(axis="y", linestyle="--", alpha=0.3)

    st.pyplot(fig_linea)
    plt.close(fig_linea)

    # ========================================================
    # GRÁFICO: LEAD TIME POR MODAL – MES A MES
    # ========================================================
    st.markdown("---")
    st.markdown("### Lead Time por Modal – Evolución Mes a Mes")

    volumen_modales = df_filtrado_grafico.groupby("MODAL_FINAL")["PROCESO_CLEAN"].nunique().sort_values(ascending=False)
    modales_ordenados = volumen_modales.index.tolist()

    if modales_ordenados:
        n_modales = len(modales_ordenados)
        fig_modal_mes, axes = plt.subplots(
            n_modales, 1,
            figsize=(12, 4.2 * n_modales),
            squeeze=False
        )
        axes = axes.flatten()

        for idx, nom_modal in enumerate(modales_ordenados):
            ax = axes[idx]
            df_m = df_filtrado_grafico[df_filtrado_grafico["MODAL_FINAL"] == nom_modal]

            df_mes = df_m.groupby("MES_NUM")[ETAPAS].mean().fillna(0)
            todos_meses = pd.DataFrame({"MES_NUM": range(mes_inicio, mes_fin + 1)})
            df_mes = todos_meses.merge(df_mes, left_on="MES_NUM", right_index=True, how="left").fillna(0)
            df_mes = df_mes.set_index("MES_NUM").round(0).astype(int)

            if df_mes.empty or df_mes[ETAPAS].sum().sum() == 0:
                ax.set_visible(False)
                continue

            x_pos = np.arange(len(df_mes))
            labels_meses = [MAPA_MESES.get(m, str(m)) for m in df_mes.index]
            bottom = np.zeros(len(df_mes))

            for i_etapa, etapa in enumerate(ETAPAS):
                valores = df_mes[etapa].values
                color = COLORES_ETAPAS[i_etapa]

                bars = ax.bar(
                    x_pos, valores, bottom=bottom, label=etapa,
                    color=color, width=0.55, edgecolor="white", linewidth=0.5
                )

                for j, (bar, val) in enumerate(zip(bars, valores)):
                    if val >= 1:
                        color_texto = "white" if color in ["#2C3E50", "#C0392B"] else "#222222"
                        ax.text(
                            bar.get_x() + bar.get_width() / 2, bottom[j] + val / 2,
                            f"{int(val)}", ha="center", va="center",
                            color=color_texto, fontweight="bold", fontsize=8
                        )

                bottom += valores

            for j, total in enumerate(bottom):
                if total > 0:
                    ax.text(
                        x_pos[j], total + max(bottom) * 0.03,
                        f"{int(total)}d", ha="center", va="bottom",
                        fontweight="bold", fontsize=9, color="#2C3E50"
                    )

            ax.set_xticks(x_pos)
            ax.set_xticklabels(labels_meses, fontsize=9)
            ax.set_ylabel("Días promedio", fontsize=9)
            ax.set_title(
                f"MODAL: {nom_modal} | Lead Time Total por Mes",
                fontsize=11, fontweight="bold", color="#E67E22", loc="left", pad=10
            )
            ax.spines['top'].set_visible(False)
            ax.spines['right'].set_visible(False)
            ax.grid(axis="y", linestyle="--", alpha=0.3)
            ax.set_ylim(0, max(bottom) * 1.2 if max(bottom) > 0 else 10)

            if idx == 0:
                ax.legend(loc="upper right", fontsize=8, framealpha=0.9, edgecolor="none")

        plt.tight_layout()
        st.pyplot(fig_modal_mes)
        plt.close(fig_modal_mes)

    # ========================================================
    # GRÁFICOS DE PROVEEDORES: ACUMULADO GENERAL Y EVOLUCIÓN MENSUAL
    # ========================================================
    st.markdown("---")
    st.markdown("### Lead Time Promedio por Proveedor")
    st.caption("Visualización dual por proveedor: Acumulado General del período y Evolución Mes a Mes.")

    proveedores_unicos = sorted(df_filtrado_grafico["PROVEEDOR_PAIS"].dropna().unique())
    fig_para_pdf = None

    if proveedores_unicos:
        opcion_vista_prov = st.radio(
            "Modo de visualización de proveedores:",
            ["Mostrar Todos en Secuencia", "Seleccionar Proveedor Específico"],
            horizontal=True
        )

        if opcion_vista_prov == "Seleccionar Proveedor Específico":
            prov_seleccionado = st.selectbox("Elige un Proveedor:", proveedores_unicos)
            lista_prov_a_mostrar = [prov_seleccionado]
        else:
            lista_prov_a_mostrar = proveedores_unicos

        for nom_prov in lista_prov_a_mostrar:
            df_prov = df_filtrado_grafico[df_filtrado_grafico["PROVEEDOR_PAIS"] == nom_prov]

            # ------------------------------------------------
            # 1. GRÁFICO ACUMULADO GENERAL POR PROVEEDOR
            # ------------------------------------------------
            df_grouped = df_prov[ETAPAS].mean().round(0).astype(int)

            fig_prov, ax_p = plt.subplots(figsize=(10, 4.2))
            fig_prov.subplots_adjust(top=0.80)

            x_pos = np.arange(len(ETAPAS))
            valores_etapas = df_grouped.values

            for i_etapa, (etapa, val) in enumerate(zip(ETAPAS, valores_etapas)):
                color_etapa = COLORES_ETAPAS[i_etapa]
                ax_p.bar(
                    x_pos[i_etapa], val,
                    color=color_etapa, width=0.5,
                    edgecolor="white", linewidth=0.7,
                    label=etapa
                )

                if val > 0:
                    ax_p.text(
                        x_pos[i_etapa], val + 0.4,
                        f"{int(val)} d", ha="center", va="bottom",
                        fontweight="bold", fontsize=9, color="#2C3E50"
                    )

            total_lt_prov = int(valores_etapas.sum())

            ax_p.set_xticks(x_pos)
            ax_p.set_xticklabels(ETAPAS, fontsize=9, fontweight="bold")
            ax_p.set_ylabel("Días Promedio (Acumulado)", fontsize=9)
            
            ax_p.set_title(
                f"PROVEEDOR: {nom_prov}\nLead Time Total Acumulado: {total_lt_prov} días",
                fontsize=11, fontweight="bold", color="#2C3E50", loc="left", pad=15
            )

            ax_p.spines['top'].set_visible(False)
            ax_p.spines['right'].set_visible(False)
            ax_p.grid(axis="y", linestyle="--", alpha=0.3)
            ax_p.set_ylim(0, max(valores_etapas) * 1.35 if max(valores_etapas) > 0 else 10)

            ax_p.legend(
                title="Etapas",
                loc="upper left",
                bbox_to_anchor=(1.02, 1),
                fontsize=8,
                title_fontsize=9,
                framealpha=0.9,
                edgecolor="#E0E0E0"
            )

            st.pyplot(fig_prov)

            if fig_para_pdf is None:
                fig_para_pdf = fig_prov

            plt.close(fig_prov)

            # ------------------------------------------------
            # 2. GRÁFICO DE EVOLUCIÓN MENSUAL POR PROVEEDOR
            # ------------------------------------------------
            df_mes_prov = df_prov.groupby("MES_NUM")[ETAPAS].mean().fillna(0)
            todos_meses = pd.DataFrame({"MES_NUM": range(mes_inicio, mes_fin + 1)})
            df_mes_prov = todos_meses.merge(df_mes_prov, left_on="MES_NUM", right_index=True, how="left").fillna(0)
            df_mes_prov = df_mes_prov.set_index("MES_NUM").round(0).astype(int)

            if not df_mes_prov.empty and df_mes_prov[ETAPAS].sum().sum() > 0:
                fig_mensual, ax_m = plt.subplots(figsize=(10, 4.2))
                fig_mensual.subplots_adjust(top=0.80)

                x_pos_m = np.arange(len(df_mes_prov))
                labels_meses_m = [MAPA_MESES.get(m, str(m)) for m in df_mes_prov.index]
                bottom_m = np.zeros(len(df_mes_prov))

                for i_etapa, etapa in enumerate(ETAPAS):
                    valores_m = df_mes_prov[etapa].values
                    color_m = COLORES_ETAPAS[i_etapa]

                    bars_m = ax_m.bar(
                        x_pos_m, valores_m, bottom=bottom_m, label=etapa,
                        color=color_m, width=0.55, edgecolor="white", linewidth=0.5
                    )

                    for j, (bar_item, val_item) in enumerate(zip(bars_m, valores_m)):
                        if val_item >= 1:
                            color_texto_m = "white" if color_m in ["#2C3E50", "#C0392B"] else "#222222"
                            ax_m.text(
                                bar_item.get_x() + bar_item.get_width() / 2, bottom_m[j] + val_item / 2,
                                f"{int(val_item)}", ha="center", va="center",
                                color=color_texto_m, fontweight="bold", fontsize=8
                            )

                    bottom_m += valores_m

                for j, total_val in enumerate(bottom_m):
                    if total_val > 0:
                        ax_m.text(
                            x_pos_m[j], total_val + max(bottom_m) * 0.03,
                            f"{int(total_val)}d", ha="center", va="bottom",
                            fontweight="bold", fontsize=9, color="#2C3E50"
                        )

                ax_m.set_xticks(x_pos_m)
                ax_m.set_xticklabels(labels_meses_m, fontsize=9)
                ax_m.set_ylabel("Días Promedio (Mes a Mes)", fontsize=9)
                ax_m.set_title(
                    f"PROVEEDOR: {nom_prov}\nEvolución Mensual del Lead Time",
                    fontsize=11, fontweight="bold", color="#E67E22", loc="left", pad=15
                )
                ax_m.spines['top'].set_visible(False)
                ax_m.spines['right'].set_visible(False)
                ax_m.grid(axis="y", linestyle="--", alpha=0.3)
                ax_m.set_ylim(0, max(bottom_m) * 1.35 if max(bottom_m) > 0 else 10)

                ax_m.legend(
                    title="Etapas",
                    loc="upper left",
                    bbox_to_anchor=(1.02, 1),
                    fontsize=8,
                    title_fontsize=9,
                    framealpha=0.9,
                    edgecolor="#E0E0E0"
                )

                st.pyplot(fig_mensual)
                plt.close(fig_mensual)

    # ========================================================
    # GRÁFICO DE TORTA Y DISTRIBUCIÓN POR PAÍS
    # ========================================================
    st.markdown("---")
    st.markdown("### Distribución de Operaciones por País de Origen")

    col_pie, col_pie_info = st.columns([1.2, 1])

    df_pais_dist = (
        df_filtrado_grafico
        .groupby("PAIS_FINAL")
        .size()
        .reset_index(name="Cant")
        .sort_values(by="Cant", ascending=False)
    )

    if not df_pais_dist.empty:
        with col_pie:
            fig_pie, ax_pie = plt.subplots(figsize=(5.5, 4.5))

            if len(df_pais_dist) > 6:
                df_top = df_pais_dist.iloc[:5].copy()
                otros_val = df_pais_dist.iloc[5:]["Cant"].sum()
                df_top = pd.concat([df_top, pd.DataFrame([{"PAIS_FINAL": "OTROS", "Cant": otros_val}])], ignore_index=True)
            else:
                df_top = df_pais_dist.copy()

            wedges, texts, autotexts = ax_pie.pie(
                df_top["Cant"],
                labels=df_top["PAIS_FINAL"],
                autopct="%1.1f%%",
                startangle=140,
                colors=COLORES_PIE[:len(df_top)],
                wedgeprops=dict(width=0.5, edgecolor="white", linewidth=2),
                textprops=dict(fontsize=8, fontweight="bold")
            )

            for autotext in autotexts:
                autotext.set_color("white")

            ax_pie.set_title("Participación por País (% de Procesos Únicos)", fontsize=10, fontweight="bold", color="#2C3E50", pad=12)
            plt.tight_layout()
            st.pyplot(fig_pie)
            plt.close(fig_pie)

        with col_pie_info:
            st.markdown("#### Resumen Porcentual")
            total_ops = df_pais_dist["Cant"].sum()
            df_pais_dist["Porcentaje"] = (df_pais_dist["Cant"] / total_ops * 100).round(1)

            for _, r in df_pais_dist.iterrows():
                st.write(f"**{r['PAIS_FINAL']}**: {r['Cant']} proceso(s) ({r['Porcentaje']}%)")

    # ========================================================
    # TABLAS DE CANTIDAD DE PROCESOS NO REPETIDOS
    # ========================================================
    st.markdown("---")
    st.markdown("### Procesos No Repetidos por Proveedor y País")

    col_tab1, col_tab2 = st.columns(2)

    with col_tab1:
        st.markdown("#### Cantidad por Proveedor")
        df_prov_count = (
            df_filtrado_grafico
            .groupby("PROVEEDOR_PAIS")
            .size()
            .reset_index(name="Cant. Procesos")
            .sort_values(by="Cant. Procesos", ascending=False)
        )
        total_p = df_prov_count["Cant. Procesos"].sum()
        df_prov_count["% del Total"] = (df_prov_count["Cant. Procesos"] / total_p * 100).round(2) if total_p > 0 else 0.0
        df_prov_count["Progreso"] = df_prov_count["% del Total"] / 100.0

        st.dataframe(
            df_prov_count[["PROVEEDOR_PAIS", "Cant. Procesos", "% del Total", "Progreso"]],
            column_config={
                "PROVEEDOR_PAIS": st.column_config.TextColumn("Proveedor (País)"),
                "Cant. Procesos": st.column_config.NumberColumn("Cant. Procesos", format="%d"),
                "% del Total": st.column_config.NumberColumn("% del Total", format="%.2f %%"),
                "Progreso": st.column_config.ProgressColumn("Participación", min_value=0, max_value=1.0, format=" "),
            },
            hide_index=True,
            use_container_width=True,
        )

    with col_tab2:
        st.markdown("#### Cantidad por País de Procedencia")
        df_pais_count = (
            df_filtrado_grafico
            .groupby("PAIS_FINAL")
            .size()
            .reset_index(name="Cant. Procesos")
            .sort_values(by="Cant. Procesos", ascending=False)
        )
        total_pais = df_pais_count["Cant. Procesos"].sum()
        df_pais_count["% del Total"] = (df_pais_count["Cant. Procesos"] / total_pais * 100).round(2) if total_pais > 0 else 0.0
        df_pais_count["Progreso"] = df_pais_count["% del Total"] / 100.0

        st.dataframe(
            df_pais_count[["PAIS_FINAL", "Cant. Procesos", "% del Total", "Progreso"]],
            column_config={
                "PAIS_FINAL": st.column_config.TextColumn("País de Origen"),
                "Cant. Procesos": st.column_config.NumberColumn("Cant. Procesos", format="%d"),
                "% del Total": st.column_config.NumberColumn("% del Total", format="%.2f %%"),
                "Progreso": st.column_config.ProgressColumn("Participación", min_value=0, max_value=1.0, format=" "),
            },
            hide_index=True,
            use_container_width=True,
        )

    # ========================================================
    # TABLA POR MODAL
    # ========================================================
    st.markdown("---")
    st.markdown("### Operaciones Únicas por Modal")

    df_modal_count = (
        df_filtrado_grafico
        .groupby("MODAL_FINAL")
        .size()
        .reset_index(name="Procesos")
        .sort_values(by="Procesos", ascending=False)
    )
    total_modal = df_modal_count["Procesos"].sum()
    df_modal_count["%"] = (df_modal_count["Procesos"] / total_modal * 100).round(2) if total_modal > 0 else 0.0

    st.dataframe(
        df_modal_count,
        hide_index=True,
        use_container_width=True,
    )

    # ========================================================
    # DESCARGAS (EXCEL Y PDF)
    # ========================================================
    st.markdown("---")

    excel_buffer = io.BytesIO()
    with pd.ExcelWriter(excel_buffer, engine="openpyxl") as writer:
        df_filtrado_grafico.to_excel(
            writer,
            sheet_name="Detalle",
            index=False
        )

    st.download_button(
        label="📊 Descargar Excel Depurado",
        data=excel_buffer.getvalue(),
        file_name="Lead_Time_AGCO_Depurado.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True,
    )

    pdf_bytes = generar_pdf(
        df_filtrado_grafico,
        fig_para_pdf,
        ETAPAS,
        total_operaciones,
        lead_time_promedio
    )

    st.download_button(
        label="📄 Descargar Reporte en PDF",
        data=pdf_bytes,
        file_name="Reporte_Lead_Time_AGCO.pdf",
        mime="application/pdf",
        use_container_width=True,
    )