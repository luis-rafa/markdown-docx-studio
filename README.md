# Markdown to Word Converter

Aplicación web que permite convertir documentos Markdown a Microsoft Word utilizando plantillas con placeholders.

## Características

- ✅ Conversión de Markdown a Word usando Pandoc
- ✅ Soporte para plantillas DOCX personalizadas
- ✅ Detección automática de placeholders en plantillas
- ✅ Interfaz web moderna y responsive
- ✅ Reemplazo de valores en tiempo real

## Estructura del Proyecto

```
/workspace
├── backend/              # API FastAPI
│   ├── main.py          # Código principal del backend
│   └── requirements.txt # Dependencias Python
├── frontend/            # Interfaz web
│   ├── public/
│   │   └── index.html   # Interfaz de usuario
│   └── package.json     # Configuración npm
├── templates/           # Archivos de ejemplo
│   ├── ejemplo.md       # Documento Markdown de ejemplo
│   └── plantilla_ejemplo.docx (generado)
└── scripts/
    └── create_template.py  # Script para crear plantilla
```

## Requisitos Previos

- Python 3.8+
- Node.js 16+
- Pandoc

## Instalación

### 1. Instalar Pandoc

**Ubuntu/Debian:**
```bash
sudo apt-get install pandoc
```

**macOS:**
```bash
brew install pandoc
```

**Windows:**
Descargar desde https://pandoc.org/installing.html

### 2. Configurar Backend

```bash
cd /workspace/backend
pip install -r requirements.txt
```

### 3. Configurar Frontend

```bash
cd /workspace/frontend
npm install
```

### 4. Crear Plantilla de Ejemplo (Opcional)

```bash
cd /workspace
python scripts/create_template.py
```

## Uso

### Iniciar el Backend

```bash
cd /workspace/backend
python main.py
```

El servidor se ejecutará en `http://localhost:8000`

### Iniciar el Frontend

```bash
cd /workspace/frontend
npm run serve
```

La interfaz estará disponible en `http://localhost:3000`

## Cómo Usar la Aplicación

1. **Abrir la aplicación** en tu navegador (http://localhost:3000)

2. **Subir archivo Markdown** (.md) con el contenido que deseas convertir

3. **Subir plantilla Word** (.docx) que contenga placeholders en formato `{{nombre_placeholder}}`

4. **Completar los placeholders** detectados automáticamente

5. **Hacer clic en "Convertir a Word"** para descargar el documento generado

## Formato de Placeholders

En tu plantilla de Word, usa el siguiente formato para los placeholders:

```
{{nombre_del_placeholder}}
```

Ejemplos:
- `{{titulo}}`
- `{{autor}}`
- `{{fecha}}`
- `{{nombre_cliente}}`

## API Endpoints

### POST /api/extract-placeholders
Extrae placeholders de una plantilla DOCX.

**Request:**
- `template`: archivo DOCX

**Response:**
```json
{
  "placeholders": ["titulo", "autor", "fecha"]
}
```

### POST /api/convert
Convierte Markdown a Word usando una plantilla.

**Request:**
- `markdown`: archivo MD
- `template`: archivo DOCX
- `replacements`: JSON con los valores de reemplazo

**Response:**
- Archivo DOCX descargable

## Ejemplo de Uso con cURL

```bash
# Extraer placeholders
curl -X POST http://localhost:8000/api/extract-placeholders \
  -F "template=@plantilla.docx"

# Convertir documento
curl -X POST http://localhost:8000/api/convert \
  -F "markdown=@documento.md" \
  -F "template=@plantilla.docx" \
  -F 'replacements={"titulo":"Mi Título","autor":"Juan Pérez"}' \
  --output resultado.docx
```

## Tecnologías Utilizadas

- **Backend:** FastAPI, Python-docx, Pandoc
- **Frontend:** HTML5, CSS3, JavaScript Vanilla
- **Conversión:** Pandoc

## Licencia

MIT
