# 📑 Buscador de registros sanitarios (ISP)

Aplicación en Streamlit para consultar registros sanitarios del Instituto de
Salud Pública de Chile (ISP) por número de registro con formato `F-12345/67`.
El flujo es:

1. Pega uno o más números de registro (uno por línea o separados por comas).
2. La aplicación descarga la página pública del ISP y extrae los datos visibles.
3. Los resultados se muestran en tabla y pueden descargarse en Excel.

## Ejecutar localmente

```bash
pip install -r requirements.txt
streamlit run streamlit_app.py
```

En la barra lateral puedes ajustar la URL del buscador del ISP y el nombre del
parámetro que recibe el número de registro en caso de que el sitio cambie.
