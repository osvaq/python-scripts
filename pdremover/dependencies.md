# Dependencias

PDREMOVER-PA (`pdremover1-trial.py`) corre sobre **Python 3.10 o superior**
(probado en Python 3.12).

## Resumen

| Paquete | ¿Obligatorio? | Para qué se usa |
|---------|:---:|-----------------|
| `python-docx` | Sí, para procesar `.docx` | Leer y escribir documentos Word (párrafos, tablas, cuadros de texto, encabezados y pies) |
| `spacy` | Opcional (recomendado) | Reconocimiento de entidades nombradas (NER) para detectar nombres de personas en prosa |
| `es_core_news_sm` | Opcional (recomendado) | Modelo de spaCy entrenado en español; es lo que spaCy carga para el NER |

> Los archivos `.txt` no requieren ninguna dependencia externa: se procesan
> solo con la biblioteca estándar de Python.

## Instalación

```bash
pip install python-docx spacy
python -m spacy download es_core_news_sm
```

## Detalle de cada dependencia

### python-docx
- **Módulo que se importa:** `docx`
- **Versión probada:** 1.2.0
- **Necesario si:** vas a procesar archivos `.docx`. Si solo usas `.txt`, no
  hace falta.
- Sin él, al intentar procesar un `.docx` el script fallará con un error claro.

### spacy
- **Módulo que se importa:** `spacy`
- **Versión probada:** 3.8.14
- **Necesario si:** quieres la mejor detección de nombres. Es **opcional por
  diseño**: si no está instalado, el script imprime un aviso y sigue
  funcionando solo con las heurísticas basadas en reglas (contexto, tratamiento
  y aprendizaje de apellidos).

### es_core_news_sm (modelo de spaCy)
- Es el modelo de lenguaje español que spaCy usa para el NER. No es un paquete
  de PyPI normal: se descarga con `python -m spacy download es_core_news_sm`.
- Sin este modelo, aunque `spacy` esté instalado, el NER no puede cargarse y el
  script recae automáticamente en las heurísticas.

## Nota sobre la instalación de spaCy

Al preparar el entorno, `python -m spacy download` puede requerir el paquete
`click` (dependencia de la línea de comandos de spaCy). Si el comando de
descarga falla con `ModuleNotFoundError: No module named 'click'`, instálalo:

```bash
pip install click
```

## requirements.txt equivalente

Si prefieres un archivo `requirements.txt`:

```
python-docx>=1.1
spacy>=3.7
```

El modelo `es_core_news_sm` **no** se lista ahí; se instala aparte con el
comando `python -m spacy download es_core_news_sm` (o desde su URL de release
de GitHub si necesitas fijar la versión).
