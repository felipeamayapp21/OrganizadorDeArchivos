# Organizador de Archivos

Script por terminal que clasifica y organiza automaticamente cualquier carpeta llena de archivos.

## Uso rapido

```bash
# Ejecutar y escribir la ruta cuando pregunte
python Organizar.py

# O pasar la ruta directamente
python Organizar.py C:\Users\TuUsuario\Downloads
```

Al ejecutar sin argumentos, el script pide la ruta a organizar. Presionar Enter usa `~/Downloads`.

## Instalacion

```bash
pip install -r requirements.txt
```

## Comandos

| Comando | Que hace |
|---------|----------|
| `python Organizar.py .` | Organiza la carpeta actual |
| `python Organizar.py --recursive` | Incluye subcarpetas |
| `python Organizar.py --dry-run` | Solo simula, no mueve nada |
| `python Organizar.py --confirm` | Pide confirmacion antes de mover |
| `python Organizar.py --stats` | Muestra estadisticas sin organizar |
| `python Organizar.py --categorize` | Clasifica archivos desconocidos uno por uno |
| `python Organizar.py --merge DIR1 DIR2 --output-dir DEST` | Fusiona varias carpetas en una organizada |
| `python Organizar.py --undo _organizar_undo.json` | Revierte la ultima organizacion |
| `python Organizar.py --help` | Todos los parametros disponibles |

## Estructura que genera

```
Documentos/
  Word/           → .docx .doc
  Excel/          → .xlsx .xls .csv
  PowerPoint/     → .pptx .ppt
  PDF/            → .pdf
  Texto/          → .txt .md .rtf
  Bases_de_Datos/ → .sql .db .json
  Cisco_PT/       → .pkt .pka
Imagenes/         → .jpg .png .gif .webp .svg .ico
Videos/           → .mp4 .mkv .avi .mov
Audio_Musica/     → .mp3 .wav .flac .ogg
Programas/        → .exe .msi .apk .iso
Comprimidos/      → .zip .rar .7z .tar .gz
Codigo_Fuente/    → .py .js .ts .html .css .java .cpp .rs .go
Otros/            → todo lo demas
```

Los documentos se organizan por ano/mes automaticamente. El resto va directo a su carpeta.

## Features

- Clasifica por extension a 15 categorias
- Fecha EXIF en imagenes (via Pillow)
- SHA-256 para detectar duplicados exactos
- Hilos paralelos para procesar rapido
- Modo deshacer con JSON
- Filtros por tamano, fecha y categoria
- Reglas personalizadas via JSON externo
- 100% terminal, sin interfaz grafica
