# Document AI Local v1.5

Aplicación local para analizar archivos PDF, TXT, CSV y Excel desde una interfaz web en Flask. Incluye resumen básico sin servicios externos, soporte opcional para Ollama en local, análisis visual para Excel, chat con el documento, buscador inteligente y exportación de informes descargables.

## Requisitos

- Python 3.10 o superior
- `pip`
- Ollama opcional para el resumen con IA local

## Instalación

1. Crear el entorno virtual:

```bash
python3 -m venv .venv
```

2. Activarlo:

```bash
source .venv/bin/activate
```

3. Instalar dependencias:

```bash
pip install -r requirements.txt
```

## Ejecución

Inicia la aplicación con:

```bash
python app.py
```

Después abre:

```text
http://localhost:5000
```

## Funciones incluidas

- Subida de archivos `PDF`, `TXT`, `CSV` y `XLSX`
- Límite de 10 MB por archivo
- Análisis local de nombre, tipo, tamaño y volumen aproximado de contenido
- Vista previa del documento
- Resumen básico:
  - Texto/PDF: extracción de frases relevantes
  - CSV/Excel: columnas, filas, vacíos y primeras filas
- Análisis visual para `XLSX`:
  - exclusión automática de columnas de fecha del análisis numérico
  - detección automática de columnas categóricas y numéricas útiles
  - selector de `Eje X` y `Eje Y`
  - métricas de media, máximo, mínimo, suma y número de registros
  - gráficos interactivos de barras, líneas y sectores
  - agrupación automática cuando hay más de 15 categorías
  - scroll horizontal y rotación de etiquetas largas para mejorar legibilidad
  - sectores con `Top 8` y agrupación del resto en `Otros`
- Resumen con IA local opcional mediante Ollama
- Chat con el documento:
  - preguntas sobre el archivo actual
  - historial de conversación tipo chat
  - respuestas en español usando Ollama local
  - soporte para texto, PDF y tablas
- Buscar en documento:
  - búsqueda exacta por palabra, frase o concepto
  - fragmentos con coincidencias resaltadas
  - soporte de página en PDF y fila en tablas cuando está disponible
  - búsqueda semántica opcional con IA local
- Exportación de informes:
  - botón `Generar informe`
  - descarga en `PDF`, `TXT` y `HTML`
  - cabecera, resumen, datos, gráficos y conclusiones automáticas
  - portada simple y diseño coherente para PDF

## Uso de Ollama opcional

Si tienes Ollama instalado y ejecutándose en `localhost:11434`, la interfaz mostrará el botón `Resumen con IA`.

### Instalar y ejecutar un modelo

Ejemplo con el modelo por defecto del proyecto:

```bash
ollama pull llama3.2:3b
ollama run llama3.2:3b
```

La aplicación detecta automáticamente si Ollama está disponible. Si no lo está, seguirá funcionando con el resumen básico local.

## Seguridad aplicada

- Solo se aceptan extensiones permitidas
- No se ejecuta ningún archivo subido
- Los archivos se guardan temporalmente en `uploads/`
- Se muestran errores claros ante formatos inválidos o fallos de análisis

## Novedades v1.5

- Nueva exportación de informes en `PDF`, `TXT` y `HTML`
- Portada y estructura profesional para el informe descargable
- Inclusión de resumen, estadísticas, datos relevantes, gráficos y conclusiones
- Insights extra para `CSV` y `XLSX`: productos destacados, máximos, mínimos, totales y tendencia
- Insights extra para `PDF` y `TXT`: temas principales, palabras clave y resumen ejecutivo

## Estructura

```text
document-ai/
├── app.py
├── requirements.txt
├── uploads/
├── static/
│   ├── app.js
│   └── style.css
└── templates/
    └── index.html
```
