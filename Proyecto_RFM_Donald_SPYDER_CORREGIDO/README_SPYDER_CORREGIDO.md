# Proyecto RFM Donald - Versión Spyder CORREGIDA

Esta versión corrige y robustece el script para ejecutarlo en **Spyder IDE**.

## Archivo principal

- `01_proyecto_RFM_Donald_Spyder_CORREGIDO.py`

Está dividido con secciones `# %%`, por lo que puedes ejecutarlo completo con **F5** o por bloques con **Ctrl + Enter**.

## Qué se corrigió

- Validación automática del driver ODBC de SQL Server.
- Mensajes claros en consola con ✅, ⚠️ y ❌.
- Validación de tablas y columnas antes de correr la consulta grande.
- Manejo de errores de conexión con explicación clara.
- Validación para evitar dataset vacío.
- Corrección de recencias negativas cuando existan fechas futuras.
- Validación de cantidad mínima de clientes para K-Means.
- Evaluación de método del codo y silhouette con protección contra errores.
- Exportación de Excel con hojas finales:
  - Dashboard BI
  - ResumenSegmentos
  - Clientes_RFM
  - TopClientes
  - Estrategias_GT
- Guardado opcional de gráficas PNG en `graficas_rfm`.

## Configuración antes de ejecutar

Abre el archivo principal y revisa estas líneas:

```python
SERVER = r"localhost\SQL2026"
DATABASE = "DonaldV2"
```

Si tu instancia real es SQL Express local, usa por ejemplo:

```python
SERVER = r"KAZ\SQLEXPRESS,1433"
DATABASE = "DonaldV2"
```

Si usas la base del laboratorio anterior:

```python
SERVER = r"localhost"
DATABASE = "DonaldV2ExamenParcial"
```

## Instalar dependencias

En CMD o Anaconda Prompt:

```bash
pip install -r requirements.txt
```

## Cómo ejecutar en Spyder

1. Abre Spyder.
2. Abre `01_proyecto_RFM_Donald_Spyder_CORREGIDO.py`.
3. Ajusta `SERVER` y `DATABASE` si es necesario.
4. Ejecuta con **F5**.
5. Al finalizar debe aparecer en consola:

```text
PROYECTO EJECUTADO CORRECTAMENTE
✅ Conexión, consulta RFM, K-Means, segmentación y Excel final completados.
```

## Resultado esperado

El script genera o actualiza:

- `Proyecto_RFM_Donald_EXCEL_FINAL_SIN_PORTADA.xlsx`
- Carpeta `graficas_rfm` con gráficas PNG

## Frase para defenderlo

> El análisis se ejecutó en Python utilizando Spyder IDE. Se validó la estructura de la base DonaldV2, se extrajo el modelo RFM desde SQL Server, se aplicó K-Means con scikit-learn y se generó un Excel final con dashboard, segmentos, top clientes y estrategias de marketing directo para Guatemala.
