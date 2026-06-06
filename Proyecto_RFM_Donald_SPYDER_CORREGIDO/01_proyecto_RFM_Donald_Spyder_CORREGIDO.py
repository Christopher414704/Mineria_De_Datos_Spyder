# -*- coding: utf-8 -*-
"""
Proyecto RFM Donald - Versión corregida para Spyder IDE
======================================================

Este script ejecuta el proyecto completo de minería de datos:
1) Conecta a SQL Server.
2) Valida tablas y columnas de la base DonaldV2.
3) Ejecuta la consulta SQL RFM por cliente.
4) Limpia y prepara los datos.
5) Aplica K-Means con scikit-learn.
6) Asigna segmentos comerciales.
7) Genera Excel final con dashboard, resumen, clientes, top clientes y estrategias.

Uso en Spyder:
- Puedes ejecutar todo con F5.
- También puedes ejecutar por bloques con Ctrl + Enter porque el archivo usa secciones # %%.
"""

# %% 0. CONFIGURACIÓN DEL PROYECTO
# -----------------------------------------------------------------------------
# Ajusta estas dos líneas si tu instancia o base tienen otro nombre.
# Ejemplos válidos:
# SERVER = r"KAZ\SQLEXPRESS,1433"
# SERVER = r"localhost\SQL2026"
# SERVER = r"localhost"

SERVER = r"localhost\SQL2026"
DATABASE = "DonaldV2"

# Nombre del Excel final.
NOMBRE_EXCEL_SALIDA = "Proyecto_RFM_Donald_EXCEL_FINAL_SIN_PORTADA.xlsx"

# Cantidad de clusters del entregable.
N_CLUSTERS = 4

# Si tienes millones de filas y quieres probar rápido, puedes limitar la salida RFM.
# Déjalo en None para usar todos los clientes con actividad.
LIMITE_CLIENTES_PRUEBA = None  # Ejemplo: 5000

# Guardar gráficas PNG además de mostrarlas en Spyder.
GUARDAR_GRAFICAS = True
CARPETA_GRAFICAS = "graficas_rfm"


# %% 1. IMPORTAR LIBRERÍAS Y MENSAJES DE CONSOLA
# -----------------------------------------------------------------------------
import sys
import warnings
from pathlib import Path

warnings.filterwarnings("ignore")

try:
    import numpy as np
    import pandas as pd
    import matplotlib.pyplot as plt
    import pyodbc
    from sklearn.preprocessing import StandardScaler
    from sklearn.cluster import KMeans
    from sklearn.metrics import silhouette_score
    from openpyxl import load_workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.chart import BarChart, Reference
    from openpyxl.worksheet.table import Table, TableStyleInfo
    from openpyxl.utils import get_column_letter
except Exception as exc:
    print("❌ ERROR: Falta una librería necesaria para ejecutar el proyecto.")
    print("Instala dependencias con este comando en Anaconda Prompt o CMD:")
    print("pip install pandas numpy matplotlib scikit-learn pyodbc openpyxl")
    print(f"Detalle técnico: {exc}")
    raise

pd.set_option("display.max_columns", None)
pd.set_option("display.float_format", lambda x: f"{x:,.2f}")

try:
    from IPython.display import display
except Exception:
    def display(obj):
        print(obj)


def titulo(texto: str) -> None:
    print("\n" + "=" * 85)
    print(texto)
    print("=" * 85)


def paso(numero: int, total: int, texto: str) -> None:
    print(f"\n▶ PASO {numero}/{total}: {texto}")


def ok(texto: str) -> None:
    print(f"✅ {texto}")


def aviso(texto: str) -> None:
    print(f"⚠️  {texto}")


def error(texto: str) -> None:
    print(f"❌ {texto}")


# %% 2. SQL DEL PROYECTO RFM
# -----------------------------------------------------------------------------
SQL_CONTEOS = """
SELECT 'Cliente' AS Tabla, COUNT_BIG(*) AS Filas FROM dbo.Cliente
UNION ALL SELECT 'SocioNegocio', COUNT_BIG(*) FROM dbo.SocioNegocio
UNION ALL SELECT 'Cita', COUNT_BIG(*) FROM dbo.Cita
UNION ALL SELECT 'OrdeDeTrabajo', COUNT_BIG(*) FROM dbo.OrdeDeTrabajo
UNION ALL SELECT 'DetalleManoDeObra', COUNT_BIG(*) FROM dbo.DetalleManoDeObra
UNION ALL SELECT 'DocumentoFiscal', COUNT_BIG(*) FROM dbo.DocumentoFiscal
UNION ALL SELECT 'DetallePago', COUNT_BIG(*) FROM dbo.DetallePago;
"""

SQL_VALIDACION_COLUMNAS = """
WITH requeridas AS (
    SELECT 'Cliente' AS Tabla, 'CodigoCliente' AS Columna UNION ALL
    SELECT 'Cliente', 'CodigoSocio' UNION ALL
    SELECT 'SocioNegocio', 'CodigoSocio' UNION ALL
    SELECT 'SocioNegocio', 'PrimerNombre' UNION ALL
    SELECT 'SocioNegocio', 'PrimerApellido' UNION ALL
    SELECT 'SocioNegocio', 'RazonSocial' UNION ALL
    SELECT 'SocioNegocio', 'NIT' UNION ALL
    SELECT 'SocioNegocio', 'CUI' UNION ALL
    SELECT 'SocioNegocio', 'Genero' UNION ALL
    SELECT 'Cita', 'NumeroCita' UNION ALL
    SELECT 'Cita', 'CodigoCliente' UNION ALL
    SELECT 'Cita', 'FechaRecepcion' UNION ALL
    SELECT 'Cita', 'FechaCita' UNION ALL
    SELECT 'OrdeDeTrabajo', 'NumeroOrden' UNION ALL
    SELECT 'OrdeDeTrabajo', 'NumeroCita' UNION ALL
    SELECT 'OrdeDeTrabajo', 'FechaOrden' UNION ALL
    SELECT 'DetalleManoDeObra', 'NumeroOrden' UNION ALL
    SELECT 'DetalleManoDeObra', 'Serie' UNION ALL
    SELECT 'DetalleManoDeObra', 'Numero' UNION ALL
    SELECT 'DetalleManoDeObra', 'CodigoTipoDocumentoFiscal' UNION ALL
    SELECT 'DocumentoFiscal', 'CodigoTipoDocumentoFiscal' UNION ALL
    SELECT 'DocumentoFiscal', 'Serie' UNION ALL
    SELECT 'DocumentoFiscal', 'Numero' UNION ALL
    SELECT 'DocumentoFiscal', 'FechaEmision' UNION ALL
    SELECT 'DocumentoFiscal', 'ValorTotal' UNION ALL
    SELECT 'DocumentoFiscal', 'Estado'
)
SELECT r.Tabla, r.Columna
FROM requeridas r
LEFT JOIN INFORMATION_SCHEMA.COLUMNS c
    ON c.TABLE_SCHEMA = 'dbo'
   AND c.TABLE_NAME = r.Tabla
   AND c.COLUMN_NAME = r.Columna
WHERE c.COLUMN_NAME IS NULL
ORDER BY r.Tabla, r.Columna;
"""

SQL_RFM_BASE = """
WITH Clientes AS (
    SELECT
        c.CodigoCliente,
        c.CodigoSocio,
        NombreCliente = COALESCE(
            NULLIF(LTRIM(RTRIM(CONCAT(
                sn.PrimerNombre, ' ',
                sn.SegundoNombre, ' ',
                sn.PrimerApellido, ' ',
                sn.SegundoApellido
            ))), ''),
            NULLIF(LTRIM(RTRIM(sn.RazonSocial)), ''),
            CONCAT('Cliente ', c.CodigoCliente)
        ),
        sn.NIT,
        sn.CUI,
        sn.Genero
    FROM dbo.Cliente c
    INNER JOIN dbo.SocioNegocio sn
        ON sn.CodigoSocio = c.CodigoSocio
),
Visitas AS (
    SELECT
        c.CodigoCliente,
        COUNT(DISTINCT ci.NumeroCita) AS FrecuenciaVisitas,
        COUNT(DISTINCT ot.NumeroOrden) AS FrecuenciaOrdenes,
        MAX(CAST(COALESCE(ot.FechaOrden, ci.FechaRecepcion, ci.FechaCita) AS date)) AS UltimaVisitaOperativa
    FROM dbo.Cliente c
    LEFT JOIN dbo.Cita ci
        ON ci.CodigoCliente = c.CodigoCliente
    LEFT JOIN dbo.OrdeDeTrabajo ot
        ON ot.NumeroCita = ci.NumeroCita
    GROUP BY c.CodigoCliente
),
FacturasUnicas AS (
    SELECT DISTINCT
        c.CodigoCliente,
        df.CodigoTipoDocumentoFiscal,
        df.Serie,
        df.Numero,
        CAST(df.FechaEmision AS date) AS FechaEmision,
        CAST(df.ValorTotal AS decimal(18,2)) AS ValorTotal,
        df.Estado
    FROM dbo.Cliente c
    INNER JOIN dbo.Cita ci
        ON ci.CodigoCliente = c.CodigoCliente
    INNER JOIN dbo.OrdeDeTrabajo ot
        ON ot.NumeroCita = ci.NumeroCita
    INNER JOIN dbo.DetalleManoDeObra dmo
        ON dmo.NumeroOrden = ot.NumeroOrden
    INNER JOIN dbo.DocumentoFiscal df
        ON df.Serie = dmo.Serie
       AND df.Numero = dmo.Numero
       AND df.CodigoTipoDocumentoFiscal = dmo.CodigoTipoDocumentoFiscal
    WHERE df.ValorTotal IS NOT NULL
),
Facturacion AS (
    SELECT
        CodigoCliente,
        COUNT(*) AS CantidadFacturas,
        SUM(ValorTotal) AS ValorMonetario,
        AVG(ValorTotal) AS TicketPromedio,
        MAX(FechaEmision) AS UltimaFactura
    FROM FacturasUnicas
    GROUP BY CodigoCliente
),
UltimoEvento AS (
    SELECT
        CodigoCliente,
        MAX(FechaEvento) AS UltimoEvento
    FROM (
        SELECT CodigoCliente, UltimaVisitaOperativa AS FechaEvento
        FROM Visitas
        WHERE UltimaVisitaOperativa IS NOT NULL
        UNION ALL
        SELECT CodigoCliente, UltimaFactura AS FechaEvento
        FROM Facturacion
        WHERE UltimaFactura IS NOT NULL
    ) e
    GROUP BY CodigoCliente
),
RFM AS (
    SELECT
        cl.CodigoCliente,
        cl.CodigoSocio,
        cl.NombreCliente,
        cl.NIT,
        cl.CUI,
        cl.Genero,
        ISNULL(v.FrecuenciaVisitas, 0) AS FrecuenciaVisitas,
        ISNULL(v.FrecuenciaOrdenes, 0) AS FrecuenciaOrdenes,
        ISNULL(f.CantidadFacturas, 0) AS CantidadFacturas,
        CAST(ISNULL(f.ValorMonetario, 0) AS decimal(18,2)) AS ValorMonetario,
        CAST(ISNULL(f.TicketPromedio, 0) AS decimal(18,2)) AS TicketPromedio,
        ue.UltimoEvento,
        DATEDIFF(DAY, ue.UltimoEvento, CAST(GETDATE() AS date)) AS RecenciaDias
    FROM Clientes cl
    LEFT JOIN Visitas v
        ON v.CodigoCliente = cl.CodigoCliente
    LEFT JOIN Facturacion f
        ON f.CodigoCliente = cl.CodigoCliente
    LEFT JOIN UltimoEvento ue
        ON ue.CodigoCliente = cl.CodigoCliente
    WHERE ISNULL(v.FrecuenciaVisitas, 0) > 0
       OR ISNULL(v.FrecuenciaOrdenes, 0) > 0
       OR ISNULL(f.ValorMonetario, 0) > 0
)
SELECT {top_clause}
    CodigoCliente,
    CodigoSocio,
    NombreCliente,
    NIT,
    CUI,
    Genero,
    FrecuenciaVisitas,
    FrecuenciaOrdenes,
    CantidadFacturas,
    ValorMonetario,
    TicketPromedio,
    UltimoEvento,
    RecenciaDias
FROM RFM
ORDER BY ValorMonetario DESC, FrecuenciaVisitas DESC;
"""


def construir_sql_rfm() -> str:
    if LIMITE_CLIENTES_PRUEBA is None:
        top_clause = ""
    else:
        top_clause = f"TOP ({int(LIMITE_CLIENTES_PRUEBA)})"
    return SQL_RFM_BASE.format(top_clause=top_clause)


# %% 3. FUNCIONES DE BASE DE DATOS
# -----------------------------------------------------------------------------
def seleccionar_driver_odbc() -> str:
    drivers = list(pyodbc.drivers())
    preferidos = [
        "ODBC Driver 18 for SQL Server",
        "ODBC Driver 17 for SQL Server",
        "SQL Server Native Client 11.0",
        "SQL Server",
    ]
    for driver in preferidos:
        if driver in drivers:
            return driver

    error("No se encontró un driver ODBC compatible con SQL Server.")
    print("Drivers detectados:", drivers)
    print("Instala Microsoft ODBC Driver 18 for SQL Server y vuelve a ejecutar.")
    raise RuntimeError("Driver ODBC de SQL Server no encontrado.")


def conectar_sql_server():
    driver = seleccionar_driver_odbc()
    ok(f"Driver ODBC detectado: {driver}")

    partes = [
        f"DRIVER={{{driver}}}",
        f"SERVER={SERVER}",
        f"DATABASE={DATABASE}",
        "Trusted_Connection=yes",
    ]

    # ODBC 18 usa cifrado por defecto; estas opciones evitan errores comunes de certificado local.
    if "18" in driver:
        partes.extend(["Encrypt=yes", "TrustServerCertificate=yes"])
    else:
        partes.extend(["Encrypt=no", "TrustServerCertificate=yes"])

    connection_string = ";".join(partes) + ";"

    try:
        conn = pyodbc.connect(connection_string, timeout=15)
        ok(f"Conexión exitosa a SQL Server: {SERVER} | Base: {DATABASE}")
    except Exception as exc:
        error("No se pudo conectar a SQL Server.")
        print("Revisa estas variables al inicio del script:")
        print(f"SERVER = {SERVER!r}")
        print(f"DATABASE = {DATABASE!r}")
        print("También verifica que SQL Server esté encendido, TCP/IP habilitado y que la base exista.")
        print(f"Detalle técnico: {exc}")
        raise

    prueba = pd.read_sql_query("SELECT @@SERVERNAME AS Servidor, DB_NAME() AS BaseDatos;", conn)
    display(prueba)
    ok("Prueba de conexión ejecutada correctamente.")
    return conn


def validar_estructura(conn) -> None:
    faltantes = pd.read_sql_query(SQL_VALIDACION_COLUMNAS, conn)
    if len(faltantes) > 0:
        error("La base de datos no tiene todas las tablas/columnas necesarias para este proyecto.")
        display(faltantes)
        raise ValueError("Estructura incompleta. Revisa las tablas y columnas faltantes mostradas arriba.")
    ok("Estructura validada: tablas y columnas necesarias existen correctamente.")


def obtener_conteos(conn) -> pd.DataFrame:
    conteos = pd.read_sql_query(SQL_CONTEOS, conn)
    ok("Conteos de tablas ejecutados correctamente.")
    display(conteos)
    return conteos


def obtener_rfm(conn) -> pd.DataFrame:
    sql = construir_sql_rfm()
    df = pd.read_sql_query(sql, conn)

    if df.empty:
        error("La consulta RFM no devolvió clientes con actividad.")
        raise ValueError("Dataset RFM vacío. Revisa si hay citas, órdenes o facturas relacionadas con clientes.")

    ok(f"Consulta RFM ejecutada correctamente. Clientes obtenidos: {len(df):,}")
    display(df.head())
    return df


# %% 4. LIMPIEZA Y PREPARACIÓN DE DATOS
# -----------------------------------------------------------------------------
def limpiar_datos_rfm(df_rfm: pd.DataFrame) -> pd.DataFrame:
    df = df_rfm.copy()

    columnas_requeridas = [
        "CodigoCliente", "NombreCliente", "FrecuenciaVisitas", "FrecuenciaOrdenes",
        "CantidadFacturas", "ValorMonetario", "TicketPromedio", "UltimoEvento", "RecenciaDias"
    ]
    faltantes = [c for c in columnas_requeridas if c not in df.columns]
    if faltantes:
        raise ValueError(f"Faltan columnas en el dataset RFM: {faltantes}")

    df["UltimoEvento"] = pd.to_datetime(df["UltimoEvento"], errors="coerce")

    numeric_cols = [
        "FrecuenciaVisitas", "FrecuenciaOrdenes", "CantidadFacturas",
        "ValorMonetario", "TicketPromedio", "RecenciaDias"
    ]
    for col in numeric_cols:
        df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0)

    recencias_negativas = int((df["RecenciaDias"] < 0).sum())
    if recencias_negativas > 0:
        aviso(f"Se detectaron {recencias_negativas:,} recencias negativas por fechas futuras. Se ajustaron a 0.")
        df.loc[df["RecenciaDias"] < 0, "RecenciaDias"] = 0

    # Frecuencia total ayuda para lectura gerencial, aunque el modelo conserva variables separadas.
    df["FrecuenciaTotal"] = (
        df["FrecuenciaVisitas"] + df["FrecuenciaOrdenes"] + df["CantidadFacturas"]
    )

    # Mantener clientes con actividad real.
    df = df[
        (df["FrecuenciaVisitas"] > 0) |
        (df["FrecuenciaOrdenes"] > 0) |
        (df["CantidadFacturas"] > 0) |
        (df["ValorMonetario"] > 0)
    ].copy()

    if df.empty:
        raise ValueError("Después de limpiar, no quedaron clientes con actividad para K-Means.")

    ok(f"Limpieza completada. Clientes listos para modelado: {len(df):,}")
    print("Resumen rápido RFM:")
    display(df[["RecenciaDias", "FrecuenciaVisitas", "FrecuenciaOrdenes", "CantidadFacturas", "ValorMonetario", "TicketPromedio"]].describe())
    return df


def preparar_matriz_modelo(df_modelo: pd.DataFrame):
    features = [
        "RecenciaDias",
        "FrecuenciaVisitas",
        "FrecuenciaOrdenes",
        "CantidadFacturas",
        "ValorMonetario",
        "TicketPromedio",
    ]

    X = df_modelo[features].copy()
    X = X.replace([np.inf, -np.inf], np.nan).fillna(0)

    if len(X) < N_CLUSTERS:
        raise ValueError(
            f"No hay suficientes clientes para {N_CLUSTERS} clusters. "
            f"Clientes disponibles: {len(X)}."
        )

    scaler = StandardScaler()
    X_scaled = scaler.fit_transform(X)
    ok("Variables RFM escaladas correctamente con StandardScaler.")
    display(X.describe())
    return X, X_scaled, features, scaler


# %% 5. MÉTODO DEL CODO, SILHOUETTE Y K-MEANS
# -----------------------------------------------------------------------------
def evaluar_kmeans(X_scaled, salida_graficas: Path):
    n = len(X_scaled)
    max_k = min(8, n - 1)
    if max_k < 2:
        aviso("No hay suficientes datos para evaluar método del codo y silhouette.")
        return pd.DataFrame()

    k_values = range(2, max_k + 1)
    inertias = []
    silhouettes = []

    for k in k_values:
        km = KMeans(n_clusters=k, random_state=42, n_init=10)
        labels = km.fit_predict(X_scaled)
        inertias.append(km.inertia_)
        try:
            silhouettes.append(silhouette_score(X_scaled, labels))
        except Exception:
            silhouettes.append(np.nan)

    resultados_k = pd.DataFrame({
        "k": list(k_values),
        "Inercia": inertias,
        "Silhouette": silhouettes,
    })

    plt.figure(figsize=(9, 5))
    plt.plot(list(k_values), inertias, marker="o")
    plt.title("Método del codo para K-Means")
    plt.xlabel("Cantidad de clusters (k)")
    plt.ylabel("Inercia")
    plt.grid(True)
    plt.tight_layout()
    if GUARDAR_GRAFICAS:
        plt.savefig(salida_graficas / "01_metodo_codo.png", dpi=160, bbox_inches="tight")
    plt.show()

    plt.figure(figsize=(9, 5))
    plt.plot(list(k_values), silhouettes, marker="o")
    plt.title("Silhouette Score por cantidad de clusters")
    plt.xlabel("Cantidad de clusters (k)")
    plt.ylabel("Silhouette Score")
    plt.grid(True)
    plt.tight_layout()
    if GUARDAR_GRAFICAS:
        plt.savefig(salida_graficas / "02_silhouette_score.png", dpi=160, bbox_inches="tight")
    plt.show()

    ok("Evaluación de K-Means ejecutada correctamente.")
    display(resultados_k)
    return resultados_k


def entrenar_kmeans(df_modelo: pd.DataFrame, X_scaled):
    if len(df_modelo) < N_CLUSTERS:
        raise ValueError(f"Se requieren al menos {N_CLUSTERS} clientes para entrenar K-Means.")

    kmeans = KMeans(n_clusters=N_CLUSTERS, random_state=42, n_init=10)
    df_resultado = df_modelo.copy()
    df_resultado["Cluster"] = kmeans.fit_predict(X_scaled)

    ok(f"Modelo K-Means entrenado correctamente con {N_CLUSTERS} clusters.")
    print("Distribución por cluster:")
    display(df_resultado["Cluster"].value_counts().sort_index().rename("Clientes"))
    return df_resultado, kmeans


# %% 6. SEGMENTOS DE NEGOCIO
# -----------------------------------------------------------------------------
def asignar_segmentos(df_resultado: pd.DataFrame):
    perfil_cluster = (
        df_resultado
        .groupby("Cluster")
        .agg(
            Clientes=("CodigoCliente", "count"),
            RecenciaPromedio=("RecenciaDias", "mean"),
            FrecuenciaPromedio=("FrecuenciaVisitas", "mean"),
            FrecuenciaOrdenesPromedio=("FrecuenciaOrdenes", "mean"),
            FacturasPromedio=("CantidadFacturas", "mean"),
            ValorMonetarioPromedio=("ValorMonetario", "mean"),
            TicketPromedio=("TicketPromedio", "mean"),
            ValorTotal=("ValorMonetario", "sum"),
        )
        .round(2)
    )

    clusters = list(perfil_cluster.index)
    etiquetas = {}

    # VIP: mayor valor monetario promedio.
    cluster_vip = perfil_cluster["ValorMonetarioPromedio"].idxmax()
    etiquetas[cluster_vip] = "Clientes VIP"

    restantes = [c for c in clusters if c not in etiquetas]

    # Riesgo: recencia alta y valor relevante.
    if restantes:
        score_riesgo = (
            perfil_cluster.loc[restantes, "RecenciaPromedio"].rank(pct=True) +
            perfil_cluster.loc[restantes, "ValorMonetarioPromedio"].rank(pct=True)
        )
        cluster_riesgo = score_riesgo.idxmax()
        etiquetas[cluster_riesgo] = "Clientes en riesgo de abandono"

    restantes = [c for c in clusters if c not in etiquetas]

    # Esporádico bajo ticket: menor frecuencia y menor valor.
    if restantes:
        score_bajo = (
            perfil_cluster.loc[restantes, "FrecuenciaPromedio"].rank(pct=True, ascending=False) +
            perfil_cluster.loc[restantes, "ValorMonetarioPromedio"].rank(pct=True, ascending=False)
        )
        cluster_bajo = score_bajo.idxmax()
        etiquetas[cluster_bajo] = "Clientes esporádicos de bajo ticket"

    # Restantes: regulares.
    for c in clusters:
        if c not in etiquetas:
            etiquetas[c] = "Clientes regulares"

    df_segmentado = df_resultado.copy()
    df_segmentado["Segmento"] = df_segmentado["Cluster"].map(etiquetas)

    perfil_segmentos = (
        df_segmentado
        .groupby("Segmento")
        .agg(
            Clientes=("CodigoCliente", "count"),
            RecenciaPromedio=("RecenciaDias", "mean"),
            FrecuenciaPromedio=("FrecuenciaVisitas", "mean"),
            FrecuenciaOrdenesPromedio=("FrecuenciaOrdenes", "mean"),
            FacturasPromedio=("CantidadFacturas", "mean"),
            ValorMonetarioPromedio=("ValorMonetario", "mean"),
            ValorMonetarioTotal=("ValorMonetario", "sum"),
            TicketPromedio=("TicketPromedio", "mean"),
        )
        .round(2)
        .sort_values("ValorMonetarioTotal", ascending=False)
    )

    total_valor = perfil_segmentos["ValorMonetarioTotal"].sum()
    if total_valor > 0:
        perfil_segmentos["ParticipacionValor_%"] = (
            perfil_segmentos["ValorMonetarioTotal"] / total_valor * 100
        ).round(2)
    else:
        perfil_segmentos["ParticipacionValor_%"] = 0

    ok("Segmentos comerciales asignados correctamente.")
    print("Equivalencia Cluster -> Segmento:")
    for cluster, segmento in sorted(etiquetas.items()):
        print(f"  Cluster {cluster}: {segmento}")

    display(perfil_cluster)
    display(perfil_segmentos)
    return df_segmentado, perfil_cluster, perfil_segmentos, etiquetas


# %% 7. VISUALIZACIONES
# -----------------------------------------------------------------------------
def generar_visualizaciones(df_resultado: pd.DataFrame, salida_graficas: Path) -> None:
    conteo_segmentos = df_resultado["Segmento"].value_counts()

    plt.figure(figsize=(10, 5))
    ax = conteo_segmentos.plot(kind="bar")
    plt.title("Cantidad de clientes por segmento")
    plt.xlabel("Segmento")
    plt.ylabel("Cantidad de clientes")
    plt.xticks(rotation=35, ha="right")
    plt.grid(True, axis="y")
    for i, valor in enumerate(conteo_segmentos.values):
        ax.text(i, valor, f"{valor:,}", ha="center", va="bottom")
    plt.tight_layout()
    if GUARDAR_GRAFICAS:
        plt.savefig(salida_graficas / "03_clientes_por_segmento.png", dpi=160, bbox_inches="tight")
    plt.show()

    valor_segmento = df_resultado.groupby("Segmento")["ValorMonetario"].sum().sort_values(ascending=False)
    plt.figure(figsize=(10, 5))
    ax = valor_segmento.plot(kind="bar")
    plt.title("Valor monetario total por segmento")
    plt.xlabel("Segmento")
    plt.ylabel("Valor monetario total")
    plt.xticks(rotation=35, ha="right")
    plt.grid(True, axis="y")
    for i, valor in enumerate(valor_segmento.values):
        ax.text(i, valor, f"Q {valor:,.0f}", ha="center", va="bottom", fontsize=9)
    plt.tight_layout()
    if GUARDAR_GRAFICAS:
        plt.savefig(salida_graficas / "04_valor_por_segmento.png", dpi=160, bbox_inches="tight")
    plt.show()

    plt.figure(figsize=(10, 6))
    for segmento in df_resultado["Segmento"].unique():
        temp = df_resultado[df_resultado["Segmento"] == segmento]
        plt.scatter(temp["RecenciaDias"], temp["ValorMonetario"], alpha=0.55, label=segmento)
    plt.title("Segmentación: Recencia vs Valor Monetario")
    plt.xlabel("Recencia en días")
    plt.ylabel("Valor monetario total")
    plt.grid(True)
    plt.legend(title="Segmento", bbox_to_anchor=(1.02, 1), loc="upper left")
    plt.tight_layout()
    if GUARDAR_GRAFICAS:
        plt.savefig(salida_graficas / "05_recencia_vs_valor.png", dpi=160, bbox_inches="tight")
    plt.show()

    plt.figure(figsize=(10, 6))
    for segmento in df_resultado["Segmento"].unique():
        temp = df_resultado[df_resultado["Segmento"] == segmento]
        plt.scatter(temp["FrecuenciaVisitas"], temp["ValorMonetario"], alpha=0.55, label=segmento)
    plt.title("Segmentación: Frecuencia vs Valor Monetario")
    plt.xlabel("Frecuencia de visitas")
    plt.ylabel("Valor monetario total")
    plt.grid(True)
    plt.legend(title="Segmento", bbox_to_anchor=(1.02, 1), loc="upper left")
    plt.tight_layout()
    if GUARDAR_GRAFICAS:
        plt.savefig(salida_graficas / "06_frecuencia_vs_valor.png", dpi=160, bbox_inches="tight")
    plt.show()

    ok("Visualizaciones generadas correctamente.")


# %% 8. ESTRATEGIAS Y EXPORTACIÓN A EXCEL
# -----------------------------------------------------------------------------
def lectura_segmento(segmento):
    s = str(segmento).lower()
    if "vip" in s:
        return "Clientes recientes, frecuentes y de alto valor. Son el grupo más rentable y conviene fidelizarlos."
    if "riesgo" in s:
        return "Clientes con historial relevante, pero con señales de alejamiento. Requieren acciones de reactivación."
    if "regular" in s:
        return "Clientes con comportamiento intermedio. Pueden crecer mediante recordatorios y paquetes de mantenimiento."
    if "espor" in s or "bajo" in s:
        return "Clientes con baja frecuencia y bajo ticket. Conviene estimular nuevas visitas con promociones simples."
    return "Segmento identificado por comportamiento RFM. Requiere seguimiento con campañas específicas."


def estrategia_segmento(segmento):
    s = str(segmento).lower()
    if "vip" in s:
        return "Fidelización premium: beneficios exclusivos, recordatorios de mantenimiento, prioridad en atención y promociones por lealtad."
    if "riesgo" in s:
        return "Reactivación: contacto por WhatsApp o llamada, cupón de retorno, diagnóstico promocional y seguimiento personalizado."
    if "regular" in s:
        return "Mantener relación: recordatorios periódicos, combos de servicio, encuesta de satisfacción y ventas cruzadas."
    if "espor" in s or "bajo" in s:
        return "Promociones económicas, paquetes básicos, cupones por temporada y mensajes con ofertas de mantenimiento preventivo."
    return "Seguimiento segmentado con ofertas personalizadas según el historial del cliente."


def crear_dataframes_excel(clientes_excel: pd.DataFrame):
    resumen_excel = (
        clientes_excel
        .groupby("Segmento")
        .agg(
            Clientes=("CodigoCliente", "count"),
            ValorTotal=("ValorMonetario", "sum"),
            ValorPromedio=("ValorMonetario", "mean"),
            TicketPromedio=("TicketPromedio", "mean"),
            FrecuenciaPromedio=("FrecuenciaVisitas", "mean"),
            RecenciaPromedio=("RecenciaDias", "mean"),
            FacturasPromedio=("CantidadFacturas", "mean"),
        )
        .reset_index()
    )

    total_valor = resumen_excel["ValorTotal"].sum()
    resumen_excel["ParticipacionValor"] = resumen_excel["ValorTotal"] / total_valor if total_valor else 0

    orden_segmentos = [
        "Clientes VIP",
        "Clientes en riesgo de abandono",
        "Clientes regulares",
        "Clientes esporádicos de bajo ticket",
    ]
    resumen_excel["Orden"] = resumen_excel["Segmento"].apply(
        lambda x: orden_segmentos.index(x) if x in orden_segmentos else 99
    )
    resumen_excel = resumen_excel.sort_values(["Orden", "ValorTotal"], ascending=[True, False]).drop(columns="Orden")
    resumen_excel["LecturaGerencial"] = resumen_excel["Segmento"].apply(lectura_segmento)
    resumen_excel["EstrategiaMarketingGT"] = resumen_excel["Segmento"].apply(estrategia_segmento)

    estrategias_excel = pd.DataFrame({
        "Segmento": resumen_excel["Segmento"],
        "Hallazgo RFM": resumen_excel["LecturaGerencial"],
        "Objetivo comercial": resumen_excel["Segmento"].apply(lambda x:
            "Fidelizar y aumentar recompra" if "VIP" in str(x) else
            "Reactivar clientes y evitar abandono" if "riesgo" in str(x).lower() else
            "Convertir clientes regulares en frecuentes" if "regular" in str(x).lower() else
            "Incrementar frecuencia y ticket"
        ),
        "Acciones recomendadas": resumen_excel["EstrategiaMarketingGT"],
        "Canal sugerido": resumen_excel["Segmento"].apply(lambda x:
            "WhatsApp, llamada personalizada y correo" if "VIP" in str(x) else
            "WhatsApp y llamada" if "riesgo" in str(x).lower() else
            "WhatsApp, correo y seguimiento en recepción" if "regular" in str(x).lower() else
            "WhatsApp masivo segmentado"
        ),
        "Indicador de seguimiento": resumen_excel["Segmento"].apply(lambda x:
            "Tasa de recompra, ticket promedio y retención" if "VIP" in str(x) else
            "Clientes reactivados y días desde última visita" if "riesgo" in str(x).lower() else
            "Frecuencia promedio y valor monetario" if "regular" in str(x).lower() else
            "Nueva visita, frecuencia y ticket promedio"
        ),
    })

    listas_top = []
    if (clientes_excel["Segmento"] == "Clientes VIP").any():
        temp = clientes_excel[clientes_excel["Segmento"] == "Clientes VIP"].sort_values("ValorMonetario", ascending=False).head(10).copy()
        temp.insert(0, "TipoLista", "Top VIP por valor monetario")
        listas_top.append(temp)

    if clientes_excel["Segmento"].str.contains("riesgo", case=False, na=False).any():
        temp = clientes_excel[clientes_excel["Segmento"].str.contains("riesgo", case=False, na=False)].sort_values("RecenciaDias", ascending=False).head(10).copy()
        temp.insert(0, "TipoLista", "Top riesgo por recencia")
        listas_top.append(temp)

    temp = clientes_excel.sort_values("ValorMonetario", ascending=False).head(10).copy()
    temp.insert(0, "TipoLista", "Top general por valor monetario")
    listas_top.append(temp)

    temp = clientes_excel.sort_values("FrecuenciaVisitas", ascending=False).head(10).copy()
    temp.insert(0, "TipoLista", "Top general por frecuencia")
    listas_top.append(temp)

    top_clientes = pd.concat(listas_top, ignore_index=True)
    return resumen_excel, estrategias_excel, top_clientes


def formatear_hoja_tabla(ws, table_name, money_cols=None, percent_cols=None, int_cols=None, date_cols=None, widths=None):
    money_cols = [c for c in (money_cols or []) if c]
    percent_cols = [c for c in (percent_cols or []) if c]
    int_cols = [c for c in (int_cols or []) if c]
    date_cols = [c for c in (date_cols or []) if c]

    ws.freeze_panes = "A2"
    max_row = ws.max_row
    max_col = ws.max_column

    header_fill = PatternFill("solid", fgColor="0F766E")
    white_font = Font(color="FFFFFF", bold=True)
    thin = Side(style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = white_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border

    for row in ws.iter_rows(min_row=2, max_row=max_row, max_col=max_col):
        for cell in row:
            cell.border = border
            cell.alignment = Alignment(vertical="center", wrap_text=True)

    for col_idx in money_cols:
        for col_cells in ws.iter_cols(min_col=col_idx, max_col=col_idx, min_row=2, max_row=max_row):
            for c in col_cells:
                c.number_format = "Q #,##0.00"

    for col_idx in percent_cols:
        for col_cells in ws.iter_cols(min_col=col_idx, max_col=col_idx, min_row=2, max_row=max_row):
            for c in col_cells:
                c.number_format = "0.00%"

    for col_idx in int_cols:
        for col_cells in ws.iter_cols(min_col=col_idx, max_col=col_idx, min_row=2, max_row=max_row):
            for c in col_cells:
                c.number_format = "#,##0"

    for col_idx in date_cols:
        for col_cells in ws.iter_cols(min_col=col_idx, max_col=col_idx, min_row=2, max_row=max_row):
            for c in col_cells:
                c.number_format = "yyyy-mm-dd"

    if widths:
        for col_letter, width in widths.items():
            ws.column_dimensions[col_letter].width = width
    else:
        for col in range(1, max_col + 1):
            ws.column_dimensions[get_column_letter(col)].width = 16

    if max_row >= 2:
        ref = f"A1:{get_column_letter(max_col)}{max_row}"
        tab = Table(displayName=table_name, ref=ref)
        style = TableStyleInfo(
            name="TableStyleMedium2",
            showFirstColumn=False,
            showLastColumn=False,
            showRowStripes=True,
            showColumnStripes=False,
        )
        tab.tableStyleInfo = style
        ws.add_table(tab)


def exportar_excel(clientes_excel: pd.DataFrame, salida_excel: Path) -> Path:
    columnas_necesarias = [
        "CodigoCliente", "NombreCliente", "FrecuenciaVisitas", "FrecuenciaOrdenes",
        "CantidadFacturas", "ValorMonetario", "TicketPromedio", "UltimoEvento",
        "RecenciaDias", "Cluster", "Segmento"
    ]
    faltantes = [c for c in columnas_necesarias if c not in clientes_excel.columns]
    if faltantes:
        raise ValueError(f"Faltan columnas necesarias para exportar el Excel final: {faltantes}")

    resumen_excel, estrategias_excel, top_clientes = crear_dataframes_excel(clientes_excel)

    with pd.ExcelWriter(salida_excel, engine="openpyxl") as writer:
        resumen_excel.to_excel(writer, sheet_name="ResumenSegmentos", index=False)
        clientes_excel.to_excel(writer, sheet_name="Clientes_RFM", index=False)
        top_clientes.to_excel(writer, sheet_name="TopClientes", index=False)
        estrategias_excel.to_excel(writer, sheet_name="Estrategias_GT", index=False)

    wb = load_workbook(salida_excel)

    DARK = "0F172A"
    TEAL = "0F766E"
    BLUE = "1D4ED8"
    LIGHT_TEAL = "E6F4EF"
    LIGHT_BLUE = "EFF6FF"
    LIGHT_TABLE = "EAF2F8"
    WHITE = "FFFFFF"
    TEXT = "0F172A"
    BORDER_COLOR = "CBD5E1"

    dark_fill = PatternFill("solid", fgColor=DARK)
    blue_fill = PatternFill("solid", fgColor=BLUE)
    light_teal_fill = PatternFill("solid", fgColor=LIGHT_TEAL)
    light_blue_fill = PatternFill("solid", fgColor=LIGHT_BLUE)
    light_table_fill = PatternFill("solid", fgColor=LIGHT_TABLE)
    white_font = Font(color=WHITE, bold=True)
    title_font = Font(size=16, bold=True, color=WHITE)
    subtitle_font = Font(size=10, italic=True, color="334155")
    thin = Side(style="thin", color=BORDER_COLOR)
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    formatear_hoja_tabla(
        wb["ResumenSegmentos"],
        "TablaResumenSegmentos",
        money_cols=[3, 4, 5],
        percent_cols=[9],
        int_cols=[2],
        widths={
            "A": 36, "B": 12, "C": 18, "D": 18, "E": 18, "F": 18,
            "G": 18, "H": 18, "I": 16, "J": 46, "K": 58,
        },
    )

    ws_clientes = wb["Clientes_RFM"]
    headers_clientes = [cell.value for cell in ws_clientes[1]]
    idx = {h: i + 1 for i, h in enumerate(headers_clientes)}
    formatear_hoja_tabla(
        ws_clientes,
        "TablaClientesRFM",
        money_cols=[idx.get("ValorMonetario"), idx.get("TicketPromedio")],
        int_cols=[
            idx.get("FrecuenciaVisitas"), idx.get("FrecuenciaOrdenes"),
            idx.get("CantidadFacturas"), idx.get("RecenciaDias"), idx.get("Cluster"),
        ],
        date_cols=[idx.get("UltimoEvento")],
        widths={
            "A": 14, "B": 14, "C": 30, "D": 14, "E": 18, "F": 10,
            "G": 18, "H": 18, "I": 18, "J": 18, "K": 18, "L": 14,
            "M": 14, "N": 14, "O": 12, "P": 34,
        },
    )

    ws_top = wb["TopClientes"]
    headers_top = [cell.value for cell in ws_top[1]]
    idx_top = {h: i + 1 for i, h in enumerate(headers_top)}
    formatear_hoja_tabla(
        ws_top,
        "TablaTopClientes",
        money_cols=[idx_top.get("ValorMonetario"), idx_top.get("TicketPromedio")],
        int_cols=[
            idx_top.get("FrecuenciaVisitas"), idx_top.get("FrecuenciaOrdenes"),
            idx_top.get("CantidadFacturas"), idx_top.get("RecenciaDias"), idx_top.get("Cluster"),
        ],
        date_cols=[idx_top.get("UltimoEvento")],
        widths={
            "A": 30, "B": 14, "C": 14, "D": 30, "E": 14, "F": 18, "G": 10,
            "H": 18, "I": 18, "J": 18, "K": 18, "L": 18, "M": 14,
            "N": 14, "O": 14, "P": 12, "Q": 34,
        },
    )

    formatear_hoja_tabla(
        wb["Estrategias_GT"],
        "TablaEstrategiasGT",
        widths={"A": 34, "B": 48, "C": 32, "D": 60, "E": 34, "F": 36},
    )
    for row in wb["Estrategias_GT"].iter_rows(min_row=2):
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=True)

    ws = wb.create_sheet("Dashboard BI", 0)
    for col, width in {
        "A": 22, "B": 16, "C": 20, "D": 18, "E": 18, "F": 18,
        "G": 18, "H": 18, "I": 28, "J": 22, "K": 22, "L": 22,
    }.items():
        ws.column_dimensions[col].width = width

    ws.merge_cells("A1:L1")
    ws["A1"] = "Dashboard BI - Segmentación RFM con K-Means | Taller Donald"
    ws["A1"].font = title_font
    ws["A1"].fill = dark_fill
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 26

    ws.merge_cells("A2:L2")
    ws["A2"] = "Entregable: clasificación de clientes con RFM, Python, Spyder IDE y K-Means para estrategias de marketing en Guatemala."
    ws["A2"].font = subtitle_font
    ws["A2"].fill = PatternFill("solid", fgColor="F1F5F9")
    ws["A2"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[2].height = 22

    kpis = [
        ("Clientes analizados", len(clientes_excel), "#,##0"),
        ("Valor monetario total", clientes_excel["ValorMonetario"].sum(), "Q #,##0.00"),
        ("Ticket promedio", clientes_excel["TicketPromedio"].mean(), "Q #,##0.00"),
        ("Frecuencia promedio", clientes_excel["FrecuenciaVisitas"].mean(), "0.00"),
        ("Recencia promedio", clientes_excel["RecenciaDias"].mean(), "0.00"),
        ("Segmentos", resumen_excel["Segmento"].nunique(), "0"),
    ]
    kpi_ranges = [
        ("A4:B4", "A5:B6"), ("C4:D4", "C5:D6"), ("E4:F4", "E5:F6"),
        ("G4:H4", "G5:H6"), ("I4:J4", "I5:J6"), ("K4:L4", "K5:L6"),
    ]
    for (label, value, fmt), (header_rng, value_rng) in zip(kpis, kpi_ranges):
        ws.merge_cells(header_rng)
        ws.merge_cells(value_rng)
        header_cell = ws[header_rng.split(":")[0]]
        value_cell = ws[value_rng.split(":")[0]]
        header_cell.value = label
        header_cell.fill = PatternFill("solid", fgColor=TEAL)
        header_cell.font = white_font
        header_cell.alignment = Alignment(horizontal="center", vertical="center")
        value_cell.value = value
        value_cell.fill = light_teal_fill
        value_cell.font = Font(size=13, bold=True, color=TEXT)
        value_cell.number_format = fmt
        value_cell.alignment = Alignment(horizontal="center", vertical="center")

    ws.merge_cells("A8:L8")
    ws["A8"] = "Cumplimiento del proyecto"
    ws["A8"].fill = blue_fill
    ws["A8"].font = white_font
    ws["A8"].alignment = Alignment(horizontal="center")

    cumplimiento = [
        ["✓", "SQL RFM", "Frecuencia de visitas, recencia y valor monetario consolidados por cliente."],
        ["✓", "Spyder/Python", "Extracción y análisis en Spyder IDE con pandas."],
        ["✓", "K-Means", "Segmentación con scikit-learn y clasificación por patrones."],
        ["✓", "Excel final", "Dashboard, resumen, clientes, top clientes y estrategias para Guatemala."],
    ]
    for i, row in enumerate(cumplimiento, start=9):
        ws.cell(i, 1, row[0])
        ws.cell(i, 2, row[1])
        ws.cell(i, 3, row[2])
        ws.cell(i, 1).font = Font(color="16A34A", bold=True, size=14)
        ws.cell(i, 2).font = Font(bold=True, color=TEXT)
        ws.cell(i, 3).alignment = Alignment(wrap_text=True, vertical="center")
        for c in range(1, 4):
            ws.cell(i, c).border = border

    ws.merge_cells("A14:G14")
    ws["A14"] = "Resumen ejecutivo por segmento"
    ws["A14"].fill = dark_fill
    ws["A14"].font = white_font
    ws["A14"].alignment = Alignment(horizontal="center")

    resumen_dash = resumen_excel[[
        "Segmento", "Clientes", "ValorTotal", "TicketPromedio",
        "FrecuenciaPromedio", "RecenciaPromedio", "ParticipacionValor",
    ]].copy()
    resumen_dash.columns = ["Segmento", "Clientes", "Valor total", "Ticket promedio", "Frecuencia prom.", "Recencia prom.", "% Valor"]

    for c, col in enumerate(resumen_dash.columns, start=1):
        cell = ws.cell(15, c, col)
        cell.fill = blue_fill
        cell.font = white_font
        cell.alignment = Alignment(horizontal="center", wrap_text=True)
        cell.border = border

    for r_idx, row in enumerate(resumen_dash.itertuples(index=False), start=16):
        for c_idx, value in enumerate(row, start=1):
            cell = ws.cell(r_idx, c_idx, value)
            cell.fill = light_table_fill
            cell.border = border
            cell.alignment = Alignment(vertical="center", wrap_text=True)

    for row in range(16, 16 + len(resumen_dash)):
        ws.cell(row, 2).number_format = "#,##0"
        ws.cell(row, 3).number_format = "Q #,##0.00"
        ws.cell(row, 4).number_format = "Q #,##0.00"
        ws.cell(row, 5).number_format = "0.00"
        ws.cell(row, 6).number_format = "0.00"
        ws.cell(row, 7).number_format = "0.00%"

    ws.merge_cells("I14:L14")
    ws["I14"] = "Lectura rápida del dashboard"
    ws["I14"].fill = dark_fill
    ws["I14"].font = white_font
    ws["I14"].alignment = Alignment(horizontal="center")

    segmento_mayor_valor = resumen_excel.sort_values("ValorTotal", ascending=False).iloc[0]
    lectura = (
        f"Se analizaron {len(clientes_excel):,} clientes. "
        f"El segmento con mayor valor monetario es {segmento_mayor_valor['Segmento']} "
        f"con Q {segmento_mayor_valor['ValorTotal']:,.2f}. "
        "La segmentación permite diseñar campañas diferenciadas: fidelización para VIP, "
        "reactivación para clientes en riesgo y promociones para clientes regulares o esporádicos."
    )
    ws.merge_cells("I15:L19")
    ws["I15"] = lectura
    ws["I15"].fill = light_blue_fill
    ws["I15"].alignment = Alignment(vertical="top", wrap_text=True)
    for row in ws["I15:L19"]:
        for cell in row:
            cell.border = border

    for rng in ["A4:L6", "A8:L12", "A14:G19", "I14:L19"]:
        for row in ws[rng]:
            for cell in row:
                cell.border = border

    start_row = 15
    end_row = 15 + len(resumen_dash)
    cats = Reference(ws, min_col=1, min_row=start_row + 1, max_row=end_row)

    chart_specs = [
        ("Clientes por segmento", "Clientes", 2, "A21"),
        ("Valor monetario por segmento", "Valor total", 3, "G21"),
        ("Ticket promedio por segmento", "Ticket promedio", 4, "A40"),
        ("Recencia promedio por segmento", "Días", 6, "G40"),
    ]
    for title, y_title, col_idx, anchor in chart_specs:
        chart = BarChart()
        chart.type = "col"
        chart.style = 10
        chart.title = title
        chart.y_axis.title = y_title
        chart.x_axis.title = "Segmento"
        data = Reference(ws, min_col=col_idx, min_row=start_row, max_row=end_row)
        chart.add_data(data, titles_from_data=True)
        chart.set_categories(cats)
        chart.height = 7
        chart.width = 14
        ws.add_chart(chart, anchor)

    orden = ["Dashboard BI", "ResumenSegmentos", "Clientes_RFM", "TopClientes", "Estrategias_GT"]
    wb._sheets = [wb[s] for s in orden]
    wb.save(salida_excel)

    ok("Excel final generado correctamente.")
    print(f"Archivo generado: {salida_excel}")
    return salida_excel


# %% 9. EJECUCIÓN PRINCIPAL DEL PROYECTO
# -----------------------------------------------------------------------------
def main():
    titulo("PROYECTO RFM DONALD - SPYDER IDE | VERSIÓN CORREGIDA")
    print(f"Servidor configurado: {SERVER}")
    print(f"Base configurada: {DATABASE}")

    total_pasos = 10
    conn = None
    salida_graficas = Path.cwd() / CARPETA_GRAFICAS
    if GUARDAR_GRAFICAS:
        salida_graficas.mkdir(exist_ok=True)

    try:
        paso(1, total_pasos, "Conectar a SQL Server")
        conn = conectar_sql_server()

        paso(2, total_pasos, "Validar estructura de base de datos")
        validar_estructura(conn)

        paso(3, total_pasos, "Verificar cantidad de datos disponibles")
        conteos = obtener_conteos(conn)

        paso(4, total_pasos, "Ejecutar consulta SQL RFM")
        df_rfm = obtener_rfm(conn)

        paso(5, total_pasos, "Limpiar y preparar datos RFM")
        df_modelo = limpiar_datos_rfm(df_rfm)

        paso(6, total_pasos, "Escalar variables para K-Means")
        X, X_scaled, features, scaler = preparar_matriz_modelo(df_modelo)
        print("Variables usadas en el modelo:", features)

        paso(7, total_pasos, "Evaluar K-Means con método del codo y silhouette")
        resultados_k = evaluar_kmeans(X_scaled, salida_graficas)

        paso(8, total_pasos, "Entrenar modelo K-Means")
        df_resultado, kmeans = entrenar_kmeans(df_modelo, X_scaled)

        paso(9, total_pasos, "Asignar segmentos comerciales y generar gráficas")
        df_resultado, perfil_cluster, perfil_segmentos, etiquetas = asignar_segmentos(df_resultado)
        generar_visualizaciones(df_resultado, salida_graficas)

        paso(10, total_pasos, "Exportar Excel final del proyecto")
        salida_excel = Path.cwd() / NOMBRE_EXCEL_SALIDA
        exportar_excel(df_resultado, salida_excel)

        titulo("PROYECTO EJECUTADO CORRECTAMENTE")
        ok("Conexión, consulta RFM, K-Means, segmentación y Excel final completados.")
        print(f"Clientes analizados: {len(df_resultado):,}")
        print(f"Clusters generados: {df_resultado['Cluster'].nunique()}")
        print(f"Excel final: {salida_excel}")
        if GUARDAR_GRAFICAS:
            print(f"Gráficas guardadas en: {salida_graficas}")

        # Variables quedan en el entorno de Spyder para inspección.
        globals().update({
            "conn": conn,
            "conteos": conteos,
            "df_rfm": df_rfm,
            "df_modelo": df_modelo,
            "X": X,
            "X_scaled": X_scaled,
            "features": features,
            "scaler": scaler,
            "resultados_k": resultados_k,
            "kmeans": kmeans,
            "df_resultado": df_resultado,
            "perfil_cluster": perfil_cluster,
            "perfil_segmentos": perfil_segmentos,
            "etiquetas": etiquetas,
        })

    except Exception as exc:
        titulo("EL PROYECTO SE DETUVO POR UN ERROR")
        error("No se completó la ejecución.")
        print("Detalle del error:")
        print(exc)
        print("\nRevisa el mensaje anterior. Normalmente el problema está en SERVER, DATABASE, driver ODBC o estructura de tablas.")
        raise

    finally:
        if conn is not None:
            try:
                conn.close()
                ok("Conexión SQL Server cerrada correctamente.")
            except Exception:
                pass


if __name__ == "__main__":
    main()
