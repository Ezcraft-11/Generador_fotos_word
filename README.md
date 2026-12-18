# Generador de fotos a Word 🖼️➡️📄

Herramienta en Python que acomoda tus fotos automáticamente en documentos de Word, en una **cuadrícula de 2×2 en hoja horizontal**, lista para imprimir.

## Por qué lo hice

Acomodar fotos una por una en Word es lento y aburrido. Con este programa solo pones las fotos en una carpeta y él arma los documentos.

## Qué hace

- **Convierte fotos `.heic`** (las del iPhone) a `.jpg` con `Convertir_heic_a_jpg.py`.
- **Genera un documento Word por cada 4 fotos**, ya acomodadas, con `Generador_word.py`.
- Los dos pasos se conectan: la conversión deja las fotos en `Fotos_JPG`, que es justo la carpeta que usa el generador.

## Descarga rápida (sin instalar Python)

1. Ve a la sección **Releases**, en la barra derecha de este repositorio, y descarga el `.exe` que necesites.
2. Junto al `.exe`, crea la carpeta de fotos:
   - Para convertir de `.heic` a `.jpg`: una carpeta llamada `mis_fotos`.
   - Para generar los Word: una carpeta llamada `Fotos_JPG`.
3. Guarda tus fotos en esa carpeta y abre el programa.

## Usarlo con Python

```bash
git clone https://github.com/Ezcraft-11/Generador_fotos_word.git
cd Generador_fotos_word/Ordenar_fotos_word
pip install -r requirements.txt
python Convertir_heic_a_jpg.py   # opcional: convierte .heic a .jpg
python Generador_word.py         # arma los documentos de Word
```

## Tecnologías

Python · python-docx · Pillow · pillow-heif · PyInstaller (para los `.exe`)
