#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
pdremover5.py — Removedor de datos personales de Panamá (v5).

Características de remocion:
  1. Cedulas con guiones tipograficos: el OCR suele producir guiones largos
     o espacios alrededor; ahora se
     reconocen todas las variantes de guion.
  2. Cedulas escritas en letras (estilo notarial).

Filosofía EVIDENCIA antes que forma. Un grupo de palabras capitalizadas
solo se redacta como nombre si hay evidencia de que es una persona.

Detecta y remueve: nombres, cédulas panameñas (todos los formatos),
pasaportes, teléfonos, direcciones y correos, en .docx y .txt.

Requiere: pip install python-docx spacy
          python -m spacy download es_core_news_sm
(sin spaCy funciona igual, con un aviso, usando solo las heurísticas)

Uso:
    python pdremover5.py documento.docx
    python pdremover5.py doc1.docx doc2.txt
    python pdremover5.py "C:/carpeta/con/documentos"
    python pdremover5.py "*.docx"

El original nunca se modifica: se genera una copia con sufijo "_anonimo".
"""

import argparse
import re
import sys
from collections import Counter
from pathlib import Path

# ---------------------------------------------------------------------------
# Marcadores de reemplazo
# ---------------------------------------------------------------------------
TAG_NOMBRE = "[NOMBRE REMOVIDO]"
TAG_CEDULA = "[CÉDULA REMOVIDA]"
TAG_PASAPORTE = "[PASAPORTE REMOVIDO]"
TAG_TELEFONO = "[TELÉFONO REMOVIDO]"
TAG_DIRECCION = "[DIRECCIÓN REMOVIDA]"
TAG_CORREO = "[CORREO REMOVIDO]"

# ---------------------------------------------------------------------------
# Cédula panameña
# ---------------------------------------------------------------------------
# El OCR produce guiones tipográficos (– — ‐ ‑ ‒ ―) y a veces espacios
# alrededor del guion; se aceptan todas las variantes.
_G = r"\s?[-‐‑‒–—―]\s?"
RE_CEDULA = re.compile(
    r"\b(?:"
    r"(?:PE|E|N)%s\d{1,4}%s\d{1,6}"
    r"|\d{1,2}%sNT%s\d{1,4}%s\d{1,6}"
    r"|\d{1,2}(?:AV|PI)%s\d{1,4}%s\d{1,6}"
    r"|\d{1,2}%s\d{1,4}%s\d{1,6}"
    r")\b" % (_G, _G, _G, _G, _G, _G, _G, _G, _G),
    re.IGNORECASE,
)


def _parece_fecha(texto: str) -> bool:
    normal = re.sub(_G, "-", texto)
    m = re.fullmatch(r"(\d{1,2})-(\d{1,2})-(\d{4})", normal)
    if not m:
        return False
    d, mes, anio = int(m.group(1)), int(m.group(2)), int(m.group(3))
    return 1 <= d <= 31 and 1 <= mes <= 12 and 1900 <= anio <= 2099


# Cédula escrita en letras (estilo notarial): "cédula de identidad personal
# número ocho setecientos once seiscientos ochenta y dos"
_NUMPAL = (
    r"(?:cero|un[oa]?|dos|tres|cuatro|cinco|seis|siete|ocho|nueve|diez|"
    r"once|doce|trece|catorce|quince|diecis[eé]is|diecisiete|dieciocho|"
    r"diecinueve|veinte|veinti\w+|treinta|cuarenta|cincuenta|sesenta|"
    r"setenta|ochenta|noventa|cien(?:to)?s?|doscient[oa]s|trescient[oa]s|"
    r"cuatrocient[oa]s|quinient[oa]s|seiscient[oa]s|setecient[oa]s|"
    r"ochocient[oa]s|novecient[oa]s|mil|y|gui[oó]n)\b"
)
RE_CEDULA_LETRAS = re.compile(
    r"(c[eé]dula[^.;:]{0,60}?(?:n[úu]mero|No\.?|N[°º])\s+)"
    r"(%s(?:\s+%s){2,})" % (_NUMPAL, _NUMPAL),
    re.IGNORECASE,
)


# ---------------------------------------------------------------------------
# Pasaporte, teléfono, correo
# ---------------------------------------------------------------------------
RE_PASAPORTE_PA = re.compile(r"\bPA\d{7}\b")
RE_PASAPORTE_LBL = re.compile(
    r"(pasaporte\s*(?:panameño\s*)?(?:No\.?|N[°º]\.?|núm(?:ero)?\.?|#)?\s*[:\-]?\s*)"
    r"([A-Z]{0,3}\d{5,9}[A-Z]{0,2})\b",
    re.IGNORECASE,
)
_SEP = r"[\s.\-‐‑‒–—―]"          # separadores, incluidos guiones de OCR
RE_TELEFONO = re.compile(
    r"(?:\+?\(?507\)?%s?)?"
    r"(?:6\d{3}%s?\d{4}"
    r"|[2-9]\d{2}%s\d{4})"
    r"\b" % (_SEP, _SEP, _SEP)
)
RE_TELEFONO_LBL = re.compile(
    r"((?:tel(?:éfono|efono)?|cel(?:ular)?|móvil|movil|whatsapp)\s*"
    r"(?:No\.?|N[°º]\.?)?\s*[:\-]?\s*)"
    r"(\+?\(?507\)?%s?)?(\d{3,4}%s?\d{4})\b" % (_SEP, _SEP),
    re.IGNORECASE,
)
RE_CORREO = re.compile(r"\b[\w.+-]+@[\w-]+\.[\w.-]{2,}\b")

# ---------------------------------------------------------------------------
# Direcciones
# ---------------------------------------------------------------------------
# Nota: Corregimiento/Distrito/Provincia/Ciudad NO inician una dirección
# (son geografía pública, no identifican a nadie); solo cuentan como
# segmento encadenado de una dirección física real.
_VIAS = (
    r"Calle|Avenida|Ave\.?|Av\.?|Vía|Via|Urbanizaci[oó]n|Urb\.?|Barriada|Bda\.?|"
    r"Residencial|Edificio|Edif\.?|Torre|P\.?H\.?|Apartamento|Apto\.?|"
    r"Casa\s+(?:No\.?|N[°º]|#)?\s*\d+|Local\s+(?:No\.?|N[°º]|#)?\s*\d+"
)
_SEGMENTO = (
    r"Calle|Avenida|Ave\.?|Av\.?|Vía|Via|Urbanizaci[oó]n|Urb\.?|Barriada|Bda\.?|"
    r"Residencial|Edificio|Edif\.?|Torre|Piso|P\.?H\.?|Apartamento|Apto\.?|"
    r"Casa|Local|Oficina|Ofic\.?|Sector|Entrada|Ciudad\s+de|"
    r"Corregimiento(?:\s+de)?|Distrito(?:\s+de)?|Provincia(?:\s+de)?|"
    r"San|Santa|Villa|Altos?\s+de|Vista|No\.?|N[°º]|#|\d"
)
_CUERPO = r"(?:\s*(?:No\.|N[°º]\.?|#)\s*|[A-ZÁÉÍÓÚÑ]\.\s*|[^\n,.;:]){1,60}"
RE_DIRECCION = re.compile(
    r"\b(?:%s)\s+%s(?:,\s*(?:%s)%s){0,6}" % (_VIAS, _CUERPO, _SEGMENTO, _CUERPO)
)
# "con domicilio en <dirección>": la cola tiene forma de dirección (segmentos
# encadenados por coma).
RE_DOMICILIO = re.compile(
    r"\b((?:con\s+)?domicilio\s+en|domiciliad[oa]\s+en|residente\s+en|"
    r"reside\s+en|ubicad[oa]\s+en|direcci[oó]n\s*[:\-])\s*"
    r"(%s(?:,\s*(?:%s)%s){0,6})" % (_CUERPO, _SEGMENTO, _CUERPO),
    re.IGNORECASE,
)

# Vías, barrios y lugares públicos de Panamá: mencionarlos no identifica a
# nadie; solo se redactan si vienen con más detalle (edificio, piso, casa).
_LUGARES_PUBLICOS = {
    "vía españa", "via españa", "vía argentina", "via argentina",
    "vía brasil", "via brasil", "vía porras", "via porras",
    "vía israel", "via israel", "vía transístmica", "via transistmica",
    "vía tocumen", "via tocumen", "avenida balboa", "avenida central",
    "hospital san fernando", "hospital santo tomás", "hospital santo tomas",
    "hospital nacional", "campo alegre", "bella vista", "betania",
    "el cangrejo", "obarrio", "marbella", "paitilla", "punta paitilla",
    "punta pacífica", "punta pacifica", "casco viejo", "casco antiguo",
    "san francisco", "el dorado", "río abajo", "rio abajo", "juan díaz",
    "juan diaz", "pueblo nuevo", "parque lefevre", "san miguelito",
    "las cumbres", "el carmen", "la cresta", "altos del golf",
    "coco del mar", "costa del este", "ciudad de panamá", "ciudad de panama",
}


def _es_lugar_publico(texto: str) -> bool:
    return re.sub(r"\s+", " ", texto.strip().rstrip(".,;")).lower() in _LUGARES_PUBLICOS


# ---------------------------------------------------------------------------
# Vocabulario común (nunca es parte de un nombre de persona)
# ---------------------------------------------------------------------------
_CONECTORES = {"de", "del", "la", "lo", "las", "los", "san", "santa", "y", "e",
               "da", "van", "von"}

_NUMEROS = {
    "uno", "dos", "tres", "cuatro", "cinco", "seis", "siete", "ocho", "nueve",
    "diez", "once", "doce", "trece", "catorce", "quince", "dieciséis",
    "dieciseis", "diecisiete", "dieciocho", "diecinueve", "veinte",
    "veintiuno", "veintidós", "veintidos", "veintitrés", "veintitres",
    "veinticuatro", "veinticinco", "veintiséis", "veintiseis", "veintisiete",
    "veintiocho", "veintinueve", "treinta", "cuarenta", "cincuenta",
    "sesenta", "setenta", "ochenta", "noventa", "cien", "ciento", "cientos",
    "doscientos", "trescientos", "cuatrocientos", "quinientos", "seiscientos",
    "setecientos", "ochocientos", "novecientos", "mil", "miles", "millón",
    "millon", "millones", "primero", "segundo", "tercero", "cuarto", "quinto",
    "sexto", "séptimo", "septimo", "octavo", "noveno", "décimo", "decimo",
}

_STOPWORDS = _NUMEROS | {
    # geografía / instituciones
    "panamá", "panama", "chiriquí", "chiriqui", "colón", "colon", "veraguas",
    "darién", "darien", "coclé", "cocle", "herrera", "bocas", "toro", "chorrera",
    "arraiján", "arraijan", "república", "republica", "ciudad", "nación", "nacion",
    "ministerio", "ministro", "ministra", "tribunal", "corte", "suprema",
    "justicia", "asamblea", "nacional", "internacional", "municipio",
    "alcaldía", "alcaldia", "gobierno", "autoridad", "registro", "público",
    "publico", "pública", "publica", "notaría", "notaria", "notario",
    "universidad", "banco", "caja", "seguro", "social", "empresa", "sociedad",
    "anónima", "anonima", "fundación", "fundacion", "asociación", "asociacion",
    "instituto", "dirección", "direccion", "general", "departamento",
    "oficina", "juzgado", "fiscalía", "fiscalia", "hospital", "clínica",
    "clinica", "iglesia", "colegio", "escuela", "centro", "españa", "espana",
    "excelencia", "despacho", "encargado", "encargada", "órgano", "organo",
    "ejecutivo", "ejecutiva", "legislativo", "judicial",
    # términos legales / documentales / registrales
    "ley", "artículo", "articulo", "decreto", "resolución", "resolucion",
    "contrato", "cláusula", "clausula", "código", "codigo", "civil", "penal",
    "trabajo", "laboral", "gaceta", "oficial", "certificado", "certificación",
    "certificacion", "certifica", "certifico", "acta", "escritura", "poder",
    "documento", "expediente", "constitución", "constitucion", "título",
    "titulo", "capítulo", "capitulo", "considerando", "resuelve", "firma",
    "fecha", "página", "pagina", "anexo", "número", "numero", "entrada",
    "modo", "presentación", "presentacion", "telemática", "telematica",
    "persona", "jurídica", "juridica", "jurídico", "juridico", "natural",
    "apertura", "folio", "electrónico", "electronico", "electrónica",
    "electronica", "identificador", "vía", "via", "representante", "legal",
    "cual", "cuales", "contiene", "concede", "personería", "personeria",
    "firmado", "motivo", "finalización", "finalizacion", "trámite", "tramite",
    "inscripción", "inscripcion", "inscrita", "inscrito", "asiento", "tomo",
    "rollo", "imagen", "sello", "timbre", "valide", "validez", "verificación",
    "verificacion", "sistema", "localización", "localizacion", "ubicación",
    "ubicacion", "protocolo", "protocoliza", "protocolizan", "protocolizar",
    "protocolización", "protocolizacion", "circuito", "provincia", "distrito",
    "corregimiento", "estatuto", "reglamento", "disposición", "disposicion",
    "disposiciones", "objeto", "fines", "duración", "duracion", "domicilio",
    "patrimonio", "disolución", "disolucion", "liquidación", "liquidacion",
    "quórum", "quorum", "votación", "votacion", "reunión", "reunion",
    "sesión", "sesion", "mayoría", "mayoria", "junta", "directiva", "miembro",
    "socio", "presidente", "presidenta", "secretario", "secretaria",
    "tesorero", "tesorera", "vocal", "director", "directora", "suplente",
    "fundador", "calificación", "calificacion", "comprobante", "recibo",
    "boleta", "original", "constancia", "pago", "online", "importe",
    "solicitud", "presente", "siguiente", "aprobación", "aprobacion",
    "aprobar", "libro", "proyecto", "apartado", "postal", "inventario",
    "balance", "ordinaria", "ordinario", "extraordinaria", "extraordinario",
    "transcripción", "transcripcion", "declara", "declaro", "vigente",
    "vigencia", "honorarios", "derechos", "tarifa", "tasa", "factura",
    "efectivo", "tarjeta", "transferencia", "diario",
    # palabras de dirección
    "calle", "avenida", "edificio", "piso", "apartamento", "urbanización",
    "urbanizacion", "barriada", "residencial", "torre",
    # meses y calendario
    "enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto",
    "septiembre", "octubre", "noviembre", "diciembre", "lunes", "martes",
    "miércoles", "miercoles", "jueves", "viernes", "sábado", "sabado", "domingo",
    # títulos y tratamientos (son disparadores de contexto, nunca nombre)
    "doctor", "doctora", "licenciado", "licenciada", "ingeniero", "ingeniera",
    "profesor", "profesora", "arquitecto", "arquitecta", "magister",
    "magíster", "señores", "señorita",
    # conectores / genéricos
    "el", "un", "una", "en", "por", "para", "con", "sin", "este", "esta",
    "ese", "esa", "que", "quien", "cuyo", "cuya", "ambas", "ambos", "dicho",
    "dicha", "señor", "señora", "usted", "salario", "monto", "total",
    "balboas", "dólares", "dolares", "adelante", "suscrito", "mediante",
    "ante", "entre", "hasta", "desde", "sobre",
    # roles contractuales
    "arrendador", "arrendadora", "arrendatario", "arrendataria", "comprador",
    "compradora", "vendedor", "vendedora", "contratista", "contratante",
    "empleador", "empleadora", "demandante", "demandado", "demandada",
    "empleado", "empleada", "trabajador", "trabajadora", "ficha", "formulario",
    # palabras de los marcadores de redacción
    "removido", "removida", "cédula", "cedula", "pasaporte", "teléfono",
    "telefono", "correo", "nombre",
}


def _es_comun(palabra: str) -> bool:
    """¿Es vocabulario común? Acepta también el plural de una stopword."""
    b = palabra.lower()
    if b in _STOPWORDS:
        return True
    if b.endswith("es") and b[:-2] in _STOPWORDS:
        return True
    if b.endswith("s") and b[:-1] in _STOPWORDS:
        return True
    return False


def _clase_token(token: str) -> str:
    """NOM (posible nombre), INI (inicial), CON (conector) o STOP (común)."""
    limpio = token.strip(".,;:()\"'«»“”¿?¡!\t-–—")
    bajo = limpio.lower()
    if bajo in _CONECTORES:
        return "CON"
    if _es_comun(bajo):
        return "STOP"
    if re.fullmatch(r"[A-ZÁÉÍÓÚÑÜ]", limpio):
        return "INI"
    if re.fullmatch(r"[A-ZÁÉÍÓÚÑÜ][A-ZÁÉÍÓÚÑÜa-záéíóúñü]+", limpio):
        return "NOM"
    return "STOP"


# ---------------------------------------------------------------------------
# Contexto de persona: la evidencia se exige
# ---------------------------------------------------------------------------
_CTX_ANTES = re.compile(
    r"(?:firmado\s+por|\(?\s*fdo\.?\s*\)?|se[ñn]or(?:a|es|ita)?|don|do[ñn]a|"
    r"doctor(?:a)?|dr[a]?\.?|licenciad[oa]|licda?\.?|lic\.?|ingenier[oa]|"
    r"ing\.?|arq\.?|mgtr\.?|magíster|magister|profesor(?:a)?|prof[a]?\.?|"
    r"comparec\w+|suscrit[oa]s?|portador(?:a)?|nombre(?:\s+completo)?|"
    r"firmante|cliente|trabajador(?:a)?|emplead[oa]|arrendatari[oa]|"
    r"arrendador(?:a)?|apoderad[oa]|representante\s+legal|"
    r"representad[oa]\s+por|president[ea]|secretari[oa]|tesorer[oa]|vocal|"
    r"director(?:a)?|c[eé]dula\s+(?:no\.?|n[°º])?|NOMBRE\s+REMOVIDO\]|"
    r"por\s+(?:una|la\s+otra|otra)\s+parte|a\s+saber)"
    r"\s*[:\-,.]?\s*$",
    re.IGNORECASE,
)
_CTX_DESPUES = re.compile(
    r"^[\s,;:]*(?:"
    r"con\s+c[eé]dula|c[eé]dula|portador(?:a)?|var[oó]n|mujer|hombre|dama|"
    r"caballero|ciudadan[oa]|vecin[oa]|solter[oa]|casad[oa]|viud[oa]|"
    r"divorciad[oa]|mayor\s+de\s+edad|paname[ñn][oa]|de\s+nacionalidad|"
    r"president[ea]\b|secretari[oa]\b|tesorer[oa]\b|vocal\b|director(?:a)?\b|"
    r"\[C[EÉ]DULA|\[NOMBRE\s+REMOVIDO|\d{1,2}[-‐‑‒–—―]\d{1,4}[-‐‑‒–—―]\d{1,6}"
    r")",
    re.IGNORECASE,
)


# ---------------------------------------------------------------------------
# Rachas de palabras tipo nombre (la decisión la toma el análisis
# palabra por palabra + la exigencia de contexto)
# ---------------------------------------------------------------------------
_PALABRA = r"[A-ZÁÉÍÓÚÑÜ][a-záéíóúñü]+"
_INICIAL = r"[A-ZÁÉÍÓÚÑÜ]\."
RE_RACHA_CAPS = re.compile(
    r"(?<![\wÁÉÍÓÚÑÜáéíóúñü])"
    r"(?:[A-ZÁÉÍÓÚÑÜ]{2,}|[A-ZÁÉÍÓÚÑÜ]\.)"
    r"(?:[ \t]+(?:[A-ZÁÉÍÓÚÑÜ]{2,}|[A-ZÁÉÍÓÚÑÜ]\.)){1,14}(?!\w)"
)
RE_RACHA_GEN = re.compile(
    r"(?<![\wÁÉÍÓÚÑÜáéíóúñü])"
    r"%s(?:[ \t]+(?:de|del|la|los|las|san|santa|y|e|da|van|von|%s|%s)){1,10}(?!\w)"
    % (_PALABRA, _INICIAL, _PALABRA)
)
RE_NOMBRE_TRATO = re.compile(
    r"\b(?:Sr|Sra|Srta|Dr|Dra|Lic|Licda|Ing|Arq|Mgtr|Prof|Profa|Don|Doña)\.?\s+"
    r"(%s(?:\s+(?:de\s+(?:l[ao]s?\s+)?|del\s+|San\s+|Santa\s+)?(?:%s|%s)){0,4})"
    % (_PALABRA, _INICIAL, _PALABRA)
)


# ---------------------------------------------------------------------------
# spaCy (opcional)
# ---------------------------------------------------------------------------
def _cargar_nlp():
    try:
        import spacy
        return spacy.load(
            "es_core_news_sm",
            exclude=["parser", "lemmatizer", "morphologizer", "attribute_ruler"],
        )
    except Exception:
        print(
            "aviso: spaCy no disponible; se usan solo heurísticas. Para "
            "mejores resultados: pip install spacy && "
            "python -m spacy download es_core_news_sm",
            file=sys.stderr,
        )
        return None


# ---------------------------------------------------------------------------
# Motor de redacción
# ---------------------------------------------------------------------------
class Anonimizador:
    def __init__(self, nlp=None):
        self.nlp = nlp
        self.contador: Counter = Counter()
        # Solo se aprende de fuentes de ALTA confianza (tratamiento,
        # contexto de persona, NER con 3+ palabras); nunca de heurísticas
        # sueltas — así el barrido no se contamina como en la v3.
        self.aprendidos: set[str] = set()

    # -- aprendizaje ---------------------------------------------------------
    def _aprender(self, nombre: str) -> None:
        for palabra in re.findall(r"[\wÁÉÍÓÚÑÜáéíóúñü]+", nombre):
            bajo = palabra.lower()
            if (len(bajo) >= 4 and not bajo.isdigit()
                    and not _es_comun(bajo) and bajo not in _CONECTORES):
                self.aprendidos.add(bajo)

    # -- contexto ------------------------------------------------------------
    @staticmethod
    def _hay_contexto(texto: str, ini: int, fin: int) -> bool:
        antes = texto[max(0, ini - 45):ini]
        despues = texto[fin:fin + 60]
        return bool(_CTX_ANTES.search(antes) or _CTX_DESPUES.search(despues))

    def _hay_aprendido(self, frase: str) -> bool:
        return any(
            p.lower() in self.aprendidos
            for p in re.findall(r"[\wÁÉÍÓÚÑÜáéíóúñü]+", frase)
        )

    # -- rachas --------------------------------------------------------------
    def _redactar_racha(self, m: re.Match) -> str:
        texto_doc = m.string
        base = m.start()
        texto = m.group(0)
        tokens = [(t.start(), t.end(), t.group(0))
                  for t in re.finditer(r"\S+", texto)]
        grupos, actual, conectores_pend = [], [], []
        for i, tok in enumerate(tokens):
            clase = _clase_token(tok[2])
            if clase in ("NOM", "INI"):
                if actual and conectores_pend:
                    actual.extend(conectores_pend)
                conectores_pend = []
                actual.append(i)
            elif clase == "CON" and actual:
                conectores_pend.append(i)
            else:
                if actual:
                    grupos.append(actual)
                actual, conectores_pend = [], []
        if actual:
            grupos.append(actual)

        salida = texto
        for grupo in reversed(grupos):
            idx = sorted(grupo)
            toks = [tokens[i] for i in idx]
            nombres = [t for t in toks if _clase_token(t[2]) in ("NOM", "INI")]
            completos = [t for t in nombres if _clase_token(t[2]) == "NOM"
                         and len(t[2].strip(".,;:")) >= 3]
            if len(nombres) < 2 or not completos:
                continue
            frase = texto[toks[0][0]:toks[-1][1]]
            if _es_lugar_publico(frase):
                continue
            # EVIDENCIA: contexto de persona o apellido ya confirmado
            con_contexto = self._hay_contexto(
                texto_doc, base + toks[0][0], base + toks[-1][1])
            if not con_contexto and not self._hay_aprendido(frase):
                continue
            if con_contexto:
                self._aprender(frase)
            salida = salida[:toks[0][0]] + TAG_NOMBRE + salida[toks[-1][1]:]
            self.contador["nombres"] += 1
        return salida

    # -- NER -----------------------------------------------------------------
    def _redactar_ner(self, texto: str) -> str:
        if self.nlp is None or not texto.strip():
            return texto
        spans = []
        for ent in self.nlp(texto).ents:
            if ent.label_ != "PER":
                continue
            toks = list(ent)
            # recorta títulos/vocabulario común en los extremos
            while toks and (_es_comun(toks[0].text) or _clase_token(toks[0].text) == "STOP"):
                toks.pop(0)
            while toks and (_es_comun(toks[-1].text) or
                            _clase_token(toks[-1].text) in ("STOP", "CON")):
                toks.pop()
            if len(toks) < 2:
                continue
            # el interior no puede contener vocabulario común
            interior = [t.text for t in toks if t.text.lower() not in _CONECTORES]
            if any(_es_comun(w) for w in interior):
                continue
            if not all(w[:1].isupper() for w in interior):
                continue
            if not any(len(w.strip(".")) >= 3 for w in interior):
                continue
            frase = texto[toks[0].idx:toks[-1].idx + len(toks[-1].text)]
            if _es_lugar_publico(frase):
                continue
            spans.append((toks[0].idx, toks[-1].idx + len(toks[-1].text)))
            if len(interior) >= 3:        # alta confianza: aprender apellidos
                self._aprender(frase)
            self.contador["nombres"] += 1
        for a, b in reversed(spans):
            texto = texto[:a] + TAG_NOMBRE + texto[b:]
        return texto

    # -- barrido de apellidos confirmados --------------------------------------
    def _barrer_aprendidos(self, texto: str) -> str:
        if not self.aprendidos:
            return texto
        patron = re.compile(
            r"\b(?:%s)\b" % "|".join(sorted(map(re.escape, self.aprendidos))),
            re.IGNORECASE,
        )

        def _r(m):
            if m.group(0)[0].isupper():
                self.contador["nombres"] += 1
                return TAG_NOMBRE
            return m.group(0)

        return patron.sub(_r, texto)

    # -- redacción completa -----------------------------------------------------
    def redactar(self, texto: str) -> str:
        c = self.contador

        def sub(regex, reemplazo, texto, clave, filtro=None):
            def _r(m):
                if filtro and not filtro(m):
                    return m.group(0)
                c[clave] += 1
                return reemplazo(m) if callable(reemplazo) else reemplazo
            return regex.sub(_r, texto)

        # 1. Campos etiquetados estructurados
        texto = sub(RE_PASAPORTE_LBL, lambda m: m.group(1) + TAG_PASAPORTE,
                    texto, "pasaportes")
        texto = sub(RE_TELEFONO_LBL, lambda m: m.group(1) + TAG_TELEFONO,
                    texto, "teléfonos")
        texto = sub(RE_DOMICILIO, lambda m: m.group(1) + " " + TAG_DIRECCION,
                    texto, "direcciones",
                    filtro=lambda m: not _es_lugar_publico(m.group(2)))
        # 2. Cédula (antes que teléfono); también las escritas en letras
        texto = sub(RE_CEDULA_LETRAS, lambda m: m.group(1) + TAG_CEDULA,
                    texto, "cédulas")
        texto = sub(RE_CEDULA, TAG_CEDULA, texto, "cédulas",
                    filtro=lambda m: not _parece_fecha(m.group(0)))
        # 3. Pasaporte PA#######
        texto = sub(RE_PASAPORTE_PA, TAG_PASAPORTE, texto, "pasaportes")
        # 4. Teléfonos
        texto = sub(RE_TELEFONO, TAG_TELEFONO, texto, "teléfonos")
        # 5. Correos
        texto = sub(RE_CORREO, TAG_CORREO, texto, "correos")
        # 6. Direcciones
        texto = sub(RE_DIRECCION, TAG_DIRECCION, texto, "direcciones",
                    filtro=lambda m: not _es_lugar_publico(m.group(0)))

        # 7. Nombres con tratamiento (Sr., Dra., Lic., …)
        def _trato(m):
            self._aprender(m.group(1))
            return m.group(0)[: m.start(1) - m.start(0)] + TAG_NOMBRE
        texto = sub(RE_NOMBRE_TRATO, _trato, texto, "nombres")

        # 8. NER (spaCy): nombres en prosa normal
        texto = self._redactar_ner(texto)

        # 9. Rachas MAYÚSCULAS / Capitalizadas — exigen evidencia de persona
        texto = RE_RACHA_CAPS.sub(self._redactar_racha, texto)
        texto = RE_RACHA_GEN.sub(self._redactar_racha, texto)

        # 10. Apellidos confirmados que reaparecen sueltos
        texto = self._barrer_aprendidos(texto)

        # 11. Estética: colapsar marcadores contiguos (con iniciales sueltas
        # en medio: "[NOMBRE REMOVIDO] M. [NOMBRE REMOVIDO]")
        texto = re.sub(
            r"(\[NOMBRE REMOVIDO\])(?:[ \t,]+(?:[A-ZÁÉÍÓÚÑÜ]\.[ \t]*)?"
            r"\[NOMBRE REMOVIDO\])+",
            r"\1", texto,
        )
        return texto


# ---------------------------------------------------------------------------
# Manejo de archivos (dos pasadas: aprender y luego redactar)
# ---------------------------------------------------------------------------
def procesar_txt(entrada: Path, salida: Path, an: Anonimizador) -> None:
    try:
        texto = entrada.read_text(encoding="utf-8")
        codec = "utf-8"
    except UnicodeDecodeError:
        texto = entrada.read_text(encoding="latin-1")
        codec = "latin-1"
    an.redactar(texto)                    # pasada 1: aprender nombres
    salida.write_text(an.redactar(texto), encoding=codec)


def _todos_los_parrafos(doc):
    """Párrafos del cuerpo (incluye tablas y cuadros de texto) + encabezados
    y pies de página."""
    from docx.text.paragraph import Paragraph

    W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
    parrafos = [Paragraph(el, doc) for el in doc.element.body.iter(W + "p")]
    for seccion in doc.sections:
        for parte in (seccion.header, seccion.footer):
            for el in parte._element.iter(W + "p"):
                parrafos.append(Paragraph(el, parte))
    return parrafos


def _aplicar_a_parrafo(parrafo, an: Anonimizador) -> None:
    original = parrafo.text
    if not original.strip():
        return
    nuevo = an.redactar(original)
    if nuevo != original:
        for run in parrafo.runs:
            run.text = ""
        if parrafo.runs:
            parrafo.runs[0].text = nuevo
        else:
            parrafo.add_run(nuevo)


def procesar_docx(entrada: Path, salida: Path, an: Anonimizador) -> None:
    import docx

    doc = docx.Document(str(entrada))
    parrafos = _todos_los_parrafos(doc)
    for p in parrafos:                    # pasada 1: aprender nombres
        if p.text.strip():
            an.redactar(p.text)
    for p in parrafos:                    # pasada 2: redactar de verdad
        _aplicar_a_parrafo(p, an)
    doc.save(str(salida))


def procesar(entrada: Path, nlp) -> None:
    if not entrada.exists():
        raise FileNotFoundError(f"No existe el archivo: {entrada}")

    ext = entrada.suffix.lower()
    salida = entrada.with_name(entrada.stem + "_anonimo" + entrada.suffix)
    an = Anonimizador(nlp)

    if ext == ".txt":
        procesar_txt(entrada, salida, an)
    elif ext == ".docx":
        procesar_docx(entrada, salida, an)
    elif ext == ".doc":
        raise ValueError(
            f"{entrada.name}: el formato .doc antiguo no es compatible; "
            "ábralo en Word y guárdelo como .docx"
        )
    else:
        raise ValueError(f"{entrada.name}: formato no compatible (use .docx o .txt)")

    print(f"✔ {entrada.name} → {salida.name}")


def expandir_entradas(rutas: list[str]) -> list[Path]:
    archivos: list[Path] = []
    for ruta in rutas:
        p = Path(ruta)
        if "*" in ruta or "?" in ruta:
            candidatos = sorted(p.parent.glob(p.name))
        elif p.is_dir():
            candidatos = sorted(
                f for f in p.iterdir() if f.suffix.lower() in (".docx", ".txt")
            )
        else:
            candidatos = [p]
        archivos.extend(
            f for f in candidatos
            if not f.stem.endswith("_anonimo") and not f.name.startswith("~$")
        )
    return archivos


def main() -> int:
    for flujo in (sys.stdout, sys.stderr):
        if hasattr(flujo, "reconfigure"):
            flujo.reconfigure(encoding="utf-8", errors="replace")

    parser = argparse.ArgumentParser(
        description="Remueve datos personales de Panamá (nombres, cédulas, "
        "pasaportes, teléfonos, direcciones, correos) de documentos .docx o .txt."
    )
    parser.add_argument(
        "archivos", nargs="+",
        help="documento(s), carpeta(s) o patrón con comodines (*.docx)",
    )
    args = parser.parse_args()

    archivos = expandir_entradas(args.archivos)
    if not archivos:
        parser.error("no se encontró ningún documento .docx o .txt para procesar")

    nlp = _cargar_nlp()
    errores = 0
    for ruta in archivos:
        try:
            procesar(ruta, nlp)
        except Exception as e:
            errores += 1
            print(f"✘ {ruta}: {e}", file=sys.stderr)
    print(f"\n{len(archivos) - errores} de {len(archivos)} documento(s) procesado(s).")
    return 1 if errores else 0


if __name__ == "__main__":
    sys.exit(main())
