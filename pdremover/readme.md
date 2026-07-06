# PDREMOVER-PA por Osvaldo Quintero - Panamá

Anonimizador de datos personales para documentos panameños. Detecta y remueve
automáticamente **nombres, cédulas de identidad, pasaportes, teléfonos,
direcciones y correos electrónicos** de archivos Word (`.docx`) y texto
(`.txt`), reemplazándolos por marcadores como `[NOMBRE REMOVIDO]` o
`[CÉDULA REMOVIDA]`.

Está diseñado específicamente para el contexto panameño: reconoce los formatos
de cédula de Panamá, la numeración telefónica local (+507), el vocabulario
registral y notarial, y los barrios y vías de Ciudad de Panamá.

El documento original **nunca se modifica**: por cada archivo se genera una
copia nueva con el sufijo `_anonimo`.

---

## Versión de prueba (límite de 5 documentos)

Esta es una **versión de prueba**: procesa un máximo de **5 documentos por
ejecución**. Si le pasas una carpeta, una lista o un comodín con más archivos,
solo se convierten los primeros 5 y el resto se omite.

¿Necesitas la **versión ilimitada**? Contacta al autor, **Osvaldo Quintero**,
en [tradslegal.com](https://tradslegal.com) o por GitHub
([@osvaq](https://github.com/osvaq)).

---

## ⚠️ Este programa no se puede modificar

Este software se distribuye para usarse **tal cual**. No está permitido
modificar, editar ni alterar el archivo ni ninguna parte de su contenido.
Úsalo sin cambios. Consulta los términos completos en
[`license.txt`](license.txt).

---

## Para qué sirve

Para cumplir con la Ley de Protección de Datos y cuando necesitas compartir un contrato, una escritura, una demanda o cualquier documento legal sin exponer los datos personales de las partes —por ejemplo
para usarlo como plantilla, enviarlo a un tercero, publicarlo o alimentar una
herramienta de IA— este script hace la primera pasada de anonimización por ti.

Datos que detecta y remueve:

| Tipo | Ejemplos que reconoce |
|------|-----------------------|
| **Cédulas panameñas** |; también con guiones de OCR y escritas en letras ("cédula número ocho setecientos once…") |
| **Nombres de personas** | Etiquetados ("Nombre:", "Firmado por:"), con tratamiento (Sr., Dra., Licda.), en MAYÚSCULAS o capitalizados, con iniciales ("MOHAMED M. SAKER GHOSN") |
| **Pasaportes** | Formato `PA0345678` o precedidos de la palabra "pasaporte" |
| **Teléfonos** | Celulares `6XXX-XXXX`, fijos `XXX-XXXX`, con o sin `+507` |
| **Direcciones** | Calle, Avenida, Urbanización, Edificio, PH, "con domicilio en…", etc. |
| **Correos** | Cualquier dirección de correo electrónico |

---

## Instalación

Requiere **Python 3.10+**. Instala las dependencias:

```bash
pip install python-docx spacy
python -m spacy download es_core_news_sm
```

> spaCy es **opcional**. Si no está instalado, el script funciona igual (con
> un aviso) usando solo las heurísticas; la detección de nombres en prosa
> normal será un poco menos precisa. Ver [`dependencies.md`](dependencies.md)
> para el detalle.

---

## Uso

```bash
# Un solo documento
python pdremover1-trial.py contrato.docx

# Varios archivos a la vez
python pdremover1-trial.py contrato1.docx demanda.txt escritura.docx

# Una carpeta completa (procesa todos los .docx y .txt)
python pdremover1-trial.py "C:/Documentos/Contratos"

# Con comodines
python pdremover1-trial.py "*.docx"
```

Cada documento genera su copia anonimizada junto al original:

```
contrato.docx  →  contrato_anonimo.docx
```

Comportamiento en lote:

- Los archivos que ya terminan en `_anonimo` se **omiten** automáticamente, así
  que puedes correr el script sobre la misma carpeta las veces que quieras.
- Ignora los temporales de Word (`~$...`).
- Si un documento falla, lo reporta y continúa con los demás.

---

## Cómo funciona

La detección de datos estructurados (cédulas, teléfonos, pasaportes, correos)
se hace con **expresiones regulares** afinadas a los formatos panameños, con
salvaguardas para no confundir una cédula con una fecha o un teléfono.

La detección de **nombres** es lo más delicado —es fácil borrar de más o de
menos— y usa un pipeline híbrido de cuatro capas que exige **evidencia de que
algo es una persona** antes de removerlo:

1. **NER de spaCy** (modelo estadístico `es_core_news_sm`): reconocimiento de
   entidades nombradas en español. Redacta las entidades de tipo *persona* y
   conserva lugares e instituciones — por eso "Hospital San Fernando" o
   "Vía España" sobreviven mientras un nombre propio en prosa se remueve.

2. **Análisis de rachas con contexto** (reglas): recorre las secuencias de
   palabras capitalizadas o en MAYÚSCULAS y solo las redacta si hay un
   disparador de persona cerca —antes ("FIRMADO POR", "señor", "Presidente:")
   o después (", con cédula", ", mayor de edad", una cédula pegada)—. Esto es
   clave en documentos escaneados donde todo está en mayúsculas.

3. **Patrón de tratamiento**: nombres precedidos de Sr./Sra./Dr./Licda./Ing.

4. **Aprendizaje dentro del documento**: los apellidos confirmados en las capas
   anteriores se recuerdan, y si reaparecen sueltos más adelante ("el señor
   Viquez…") también se remueven. Por eso cada archivo se procesa en dos
   pasadas: una para aprender y otra para redactar.

Una lista blanca de barrios y vías de Panamá (Vía España, Campo Alegre, Bella
Vista, El Cangrejo…) evita que se confundan con nombres de personas, y un
vocabulario registral/legal amplio impide borrar frases como "PERSONA
JURÍDICA" o "CONSTANCIA DE INSCRIPCIÓN".

---

## Limitaciones

- La anonimización es **automática y no infalible**. En documentos reales puede
  escaparse un nombre inusual sin contexto cercano, o redactarse de más alguna
  frase. **Revisa siempre el resultado antes de compartirlo.**
- Los `.doc` antiguos no son compatibles: ábrelos en Word y guárdalos como
  `.docx`.
- El script no procesa PDF ni imágenes; para documentos escaneados, primero
  pásalos por OCR a `.txt` o `.docx`.

---

## Licencia

Software propietario. Se permite su uso sin modificaciones; queda prohibido
modificar, alterar o crear obras derivadas. Ver [`license.txt`](license.txt).
