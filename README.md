# 🔍 Auditoría de Etiquetas para Importaciones

Aplicación web para auditar automáticamente hojas de etiquetas de producto enviadas por proveedores, verificando que los campos obligatorios coincidan con las bases de datos internas.

## ¿Qué hace?

- Lee imágenes (JPG, PNG, TIFF), PDFs y archivos Excel usando OCR (Tesseract)
- Valida 6 campos por artículo: código, descripción, país de origen, empresa importadora, dirección y RFC
- Genera reportes HTML y Excel descargables
- Procesa carpetas completas en lote (vía ZIP)
- Guarda historial de auditorías con tendencias de mejora/regresión
- Aprende correcciones de proveedores para aplicarlas automáticamente

## Uso rápido

1. Carga la **base dinámica** (Excel del ERP con artículos vigentes)
2. Sube la **etiqueta** del proveedor (imagen, PDF o Excel)
3. Haz clic en **AUDITAR ETIQUETA**
4. Descarga el reporte HTML o Excel

## Ejecutar localmente

```bash
pip install -r requirements.txt
streamlit run app.py
```

> Para imágenes: instala [Tesseract OCR](https://github.com/UB-Mannheim/tesseract/wiki) y asegúrate de que esté en el PATH.

## Estructura del repositorio

```
app.py              — Aplicación principal (Streamlit)
requirements.txt    — Dependencias Python
packages.txt        — Paquetes del sistema (Tesseract, para Streamlit Cloud)
.streamlit/
  config.toml       — Configuración de tema y límites
```

## Campos auditados

| Campo | Regla de validación |
|---|---|
| Código de artículo | Coincidencia exacta con base dinámica |
| País de origen | Nombre o código ISO presente en texto |
| Empresa importadora | Coincidencia fuzzy (≥2 palabras clave) |
| Dirección | ≥75% palabras clave + CP obligatorio |
| RFC / Tax-ID | Exacto, sin guiones ni espacios |
| Descripción | Referencia informativa (⚠️ si difiere) |

## Despliegue en Streamlit Cloud (gratis)

1. Sube este repositorio a GitHub
2. Entra a [share.streamlit.io](https://share.streamlit.io)
3. Conecta tu cuenta de GitHub
4. Selecciona el repositorio y el archivo `app.py`
5. Haz clic en **Deploy** — en ~3 minutos tienes tu URL pública

---

*Desarrollado para Digital Finance International — Área de Compras y Logística*
