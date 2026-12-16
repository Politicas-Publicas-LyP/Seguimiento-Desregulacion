import pandas as pd
import requests
from bs4 import BeautifulSoup
from datetime import date, datetime, timedelta
import os
import smtplib
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart
import sys
import re
import unicodedata
import time
import html as _html

# --- CONFIGURACIÓN DE CREDENCIALES (GitHub Secrets) ---
EMAIL_ORIGEN = os.environ.get('EMAIL_ORIGEN')
PASSWORD_APP = os.environ.get('PASSWORD_APP')
# Soporta múltiples destinatarios separados por coma:
#   EMAIL_DESTINO="correo1@gmail.com,correo2@gmail.com"
EMAIL_DESTINO = os.environ.get('EMAIL_DESTINO', '')

# El envío usa SMTP. Por defecto apunta a Gmail, pero el servidor es configurable:
# así podés usar CUALQUIER proveedor (Gmail, GMX, Zoho, etc.) sin tocar el código,
# definiendo SMTP_HOST y SMTP_PORT como variables/secrets.
#   - Gmail:  SMTP_HOST=smtp.gmail.com  (requiere contraseña de aplicación)
#   - GMX:    SMTP_HOST=mail.gmx.com    (permite la contraseña normal de la cuenta)
# EMAIL_ORIGEN = dirección remitente; PASSWORD_APP = la contraseña SMTP que pida
# el proveedor (de aplicación en Gmail, o la normal en GMX).
SMTP_HOST = os.environ.get('SMTP_HOST') or 'smtp.gmail.com'
SMTP_PORT = int(os.environ.get('SMTP_PORT') or '587')

# ─── CAPA DE IA (confirmación de coincidencias con Claude / Gemini) ──────────
# El filtro de keywords PRESELECCIONA candidatos; la IA confirma cuáles son
# coincidencias reales (la norma efectivamente modifica/deroga/crea lo del caso)
# y descarta las que solo comparten vocabulario. Apagada por defecto: si USAR_IA
# no es "true", el radar funciona igual que ahora (solo keywords).
USAR_IA = (os.environ.get('USAR_IA', 'false').lower() == 'true')

# Proveedor de IA. Por defecto se usa la API de Claude (Anthropic) si está el
# secret ANTHROPIC_API_KEY; si no, cae a Gemini (comportamiento anterior).
# Se puede forzar con la variable IA_PROVEEDOR = "claude" | "gemini".
ANTHROPIC_API_KEY = os.environ.get('ANTHROPIC_API_KEY', '')
# Haiku es el modelo más barato y rápido; alcanza para clasificar normas.
# Si se quiere más matiz: CLAUDE_MODEL=claude-sonnet-5-5.
CLAUDE_MODEL = os.environ.get('CLAUDE_MODEL') or 'claude-haiku-5-5'
CLAUDE_API_URL = "https://api.anthropic.com/v1/messages"
# Alternativa sin API key: Claude Code ("claude -p") con la sesión del plan de
# Claude (Team) de un usuario. Se activa cargando el secret CLAUDE_CODE_OAUTH_TOKEN
# (generado en la PC con "claude setup-token"). Consume de los límites de uso de
# ese usuario, no de créditos de API.
CLAUDE_CODE_OAUTH_TOKEN = os.environ.get('CLAUDE_CODE_OAUTH_TOKEN', '')
CLAUDE_CODE_MODEL = os.environ.get('CLAUDE_CODE_MODEL') or 'haiku'
IA_TIMEOUT_CLAUDE_CODE = 90      # segundos por llamada a "claude -p"

# Frenos para que una IA caída NUNCA impida que salga el mail del día:
IA_MAX_ERRORES_SEGUIDOS = 3      # tras N errores seguidos, se deja de consultar la IA
IA_PRESUPUESTO_SEGUNDOS = 15 * 60  # tiempo máximo total de la fase de IA por corrida

GEMINI_API_KEY = os.environ.get('GEMINI_API_KEY', '')
# Modelo configurable. Por defecto flash-lite: tiene MÁS cupo gratuito (más
# pedidos por minuto y por día) y sufre menos saturación (HTTP 503) que el flash
# completo, lo que lo hace más confiable para una corrida diaria desatendida.
# Si querés más matiz de razonamiento: GEMINI_MODEL=gemini-2.5-flash.
GEMINI_MODEL = os.environ.get('GEMINI_MODEL') or 'gemini-2.5-flash-lite'
GEMINI_API_BASE = "https://generativelanguage.googleapis.com/v1beta/models"
_prov = (os.environ.get('IA_PROVEEDOR') or '').strip().lower()
if _prov not in ('claude', 'claude_code', 'gemini'):
    # Prioridad: API key de Claude > token del plan (Claude Code) > Gemini.
    if ANTHROPIC_API_KEY:
        _prov = 'claude'
    elif CLAUDE_CODE_OAUTH_TOKEN:
        _prov = 'claude_code'
    elif GEMINI_API_KEY:
        _prov = 'gemini'
    else:
        _prov = 'claude'
IA_PROVEEDOR = _prov
IA_MODELO, IA_API_KEY, IA_SECRET = {
    'claude': (CLAUDE_MODEL, ANTHROPIC_API_KEY, 'ANTHROPIC_API_KEY'),
    'claude_code': (CLAUDE_CODE_MODEL, CLAUDE_CODE_OAUTH_TOKEN, 'CLAUDE_CODE_OAUTH_TOKEN'),
    'gemini': (GEMINI_MODEL, GEMINI_API_KEY, 'GEMINI_API_KEY'),
}[IA_PROVEEDOR]

IA_MAX_CHARS_NORMA = 8000    # recorte del texto de la norma que se manda a la IA
if IA_PROVEEDOR == 'claude':
    # API paga (créditos de la cuenta): sin cuota gratuita que cuidar. Los topes
    # quedan solo como freno de gasto ante un día anómalo. Costo estimado con
    # Haiku: ~2.500 tokens por consulta → centavos de dólar por corrida.
    IA_DELAY_SEGUNDOS = 1.0
    IA_MAX_CONSULTAS = 80
    IA_MAX_POR_CASO = 8
elif IA_PROVEEDOR == 'claude_code':
    # Consume de los límites del plan del usuario (compartidos con su uso diario):
    # topes moderados para no comerle el cupo de la sesión.
    IA_DELAY_SEGUNDOS = 2.0
    IA_MAX_CONSULTAS = 40
    IA_MAX_POR_CASO = 15
else:
    # Topes para no pasarnos de la cuota gratuita de Gemini:
    IA_DELAY_SEGUNDOS = 6.0  # pausa entre consultas (límite por minuto del tier gratuito)
    IA_MAX_CONSULTAS = 20    # máximo de consultas a la IA por corrida
    IA_MAX_POR_CASO = 4      # máximo de normas por caso que se mandan a la IA (evita
                             # que una tanda —p. ej. 15 asignaciones de frecuencias—
                             # consuma toda la cuota confirmando lo mismo una y otra vez)

# --- CONFIGURACIÓN GENERAL ---
NOMBRE_ARCHIVO_BASE = 'seguimiento_desregulacion_estandarizado'
NOMBRE_HOJA_EXCEL = 'Radar'
HOJA_EXPLICACIONES = 'Explicaciones'   # contexto de cada caso para la IA

# ─── FUENTE DE LA BASE DE DATOS ──────────────────────────────────────────────
# "excel_local"  → lee el archivo .xlsx del repositorio (comportamiento original).
# "google_sheets" → lee la planilla en la nube (se actualiza sin re-subir el archivo).
# Cuando termines el setup de Google, cambiá esto a "google_sheets" (o definí el
# secret/variable FUENTE_DATOS en GitHub).
FUENTE_DATOS = os.environ.get('FUENTE_DATOS', 'excel_local')

# ID de la planilla de Google (está en la URL:
#   https://docs.google.com/spreadsheets/d/ESTE_ES_EL_ID/edit ).
GOOGLE_SHEET_ID = os.environ.get('GOOGLE_SHEET_ID', '')

# Contenido del JSON de la cuenta de servicio (se carga como secret en GitHub,
# pegando el archivo .json completo como valor del secret GOOGLE_CREDENTIALS_JSON).
GOOGLE_CREDENTIALS_JSON = os.environ.get('GOOGLE_CREDENTIALS_JSON', '')
URL_BORA_BASE = "https://www.boletinoficial.gob.ar"

# Solo escaneamos la Primera Sección (Decretos, Resoluciones, Leyes, etc.)
URL_PRIMERA_SECCION = f"{URL_BORA_BASE}/seccion/primera"

# ─── FUENTE PRIMARIA DE NORMAS DEL DÍA ───────────────────────────────────────
# "vigia" → usa la API de Vigía (vigia-api.openarg.org) como fuente primaria del
#           listado de normas del día (más confiable y con metadata). Si Vigía
#           falla o está desactualizada, cae automáticamente al scraping del BORA.
# "bora"  → usa directamente el scraping del BORA (comportamiento histórico).
# En AMBOS casos el matching corre sobre el TEXTO COMPLETO bajado de la ficha del
# BORA (diseño híbrido): Vigía aporta la LISTA del día, no reemplaza el texto.
FUENTE_PRIMARIA = (os.environ.get('FUENTE_PRIMARIA') or 'vigia').lower()

# ─── REINTENTOS ANTE BORA INACCESIBLE ────────────────────────────────────────
# Lo define el workflow: 'false' en los horarios tempranos, 'true' en el último
# horario del día (o en una ejecución manual forzada). Si el BORA no responde y NO
# es el último intento, el radar no manda aviso ni marca el día como enviado: el
# próximo horario vuelve a probar. Por defecto 'true' (corridas locales = como antes).
ULTIMO_INTENTO = (os.environ.get('ULTIMO_INTENTO') or 'true').lower() == 'true'

# ─── PROXY DE LECTURA DEL BORA (Cloudflare) ──────────────────────────────────
# Desde oct-2026 el BORA rechaza casi todas las conexiones desde servidores del
# exterior (GitHub Actions incluido). Si BORA_PROXY_URL está definida, TODAS las
# lecturas del BORA (índice y fichas) pasan por el Worker 'bora-proxy-sam'
# (carpeta cloudflare-proxy/), que las hace desde un Durable Object de Cloudflare.
# Si un 'lector' no conecta, se prueba con el siguiente y se sigue con el que anda.
BORA_PROXY_URL = (os.environ.get('BORA_PROXY_URL') or '').strip().rstrip('/')
BORA_PROXY_TOKEN = os.environ.get('BORA_PROXY_TOKEN', '')
BORA_PROXY_LECTORES = [f"lector-{i}" for i in range(1, 9)]
BORA_PROXY_TIMEOUT = 75          # cada intento fallido tarda ~40 s en Cloudflare
BORA_PROXY_MAX_FALLOS = 2        # tras N URLs sin ningún lector OK, se deja de insistir
_proxy_estado = {'idx': 0, 'fallos_seguidos': 0, 'ultimo_motivo': ''}
# Último lector que funcionó: se guarda en este archivo (lo commitea el workflow) y
# la próxima corrida arranca por ahí, sin perder ~40 s por cada lector caído.
ARCHIVO_LECTOR_PROXY = '.lector_proxy'
try:
    with open(ARCHIVO_LECTOR_PROXY, encoding='utf-8') as _f:
        _guardado = _f.read().strip()
    if _guardado in BORA_PROXY_LECTORES:
        _proxy_estado['idx'] = BORA_PROXY_LECTORES.index(_guardado)
except OSError:
    pass
VIGIA_API_BASE = (os.environ.get('VIGIA_API_BASE') or 'https://vigia-api.openarg.org').rstrip('/')
# Token opcional (los endpoints de datos de Vigía son públicos; no hace falta hoy).
VIGIA_API_TOKEN = os.environ.get('VIGIA_API_TOKEN', '')
VIGIA_TIMEOUT = 25           # timeout por request a Vigía
VIGIA_MAX_PAGINAS = 8        # tope de páginas (x100) al traer las normas del día

# Incluir listado completo de normas del día en el email (sin IA, solo títulos y links)
INCLUIR_LISTADO_BOLETIN = True

# Umbral de score para considerar un match (bajado de 3.5 a 2.5 para no perder coincidencias)
SCORE_MINIMO = 2.5

# Estados que se consideran INACTIVOS (no se cruzan contra el BORA).
# Cualquier otro estado —incluido 'PENDIENTE' o vacío— se trata como ACTIVO.
ESTADOS_INACTIVOS = {"INACTIVO", "BAJA", "CERRADO", "ARCHIVADO", "DESCARTADO"}

# Si el escaneo del BORA devuelve menos normas que este mínimo, se asume que algo
# falló (bloqueo de IP, HTML incompleto) y se dispara una alerta en lugar de
# enviar un "sin novedades" engañoso.
MINIMO_NORMAS_ESPERADAS = 5

# Si en un día aparecen más coincidencias que esto, casi seguro hay una regresión
# (keywords genéricas, ruido). Se avisa para recalibrar en vez de naturalizar una
# avalancha de alertas (premortem: avalancha de ruido).
MAX_ALERTAS_RAZONABLE = 25

# ─── FASE 2: LECTURA DE TEXTO COMPLETO ───────────────────────────────────────
# Si es True, el radar entra a la ficha de cada norma sustantiva y matchea contra
# el TEXTO COMPLETO (título + resumen + cuerpo), no solo el título del índice.
# Poner en False para volver al comportamiento anterior (solo títulos).
LEER_TEXTO_COMPLETO = True

# Pausa (segundos) entre cada pedido a la ficha de una norma, para no saturar el
# BORA ni que bloqueen la IP de GitHub Actions (premortem: fallo de throttling).
BORA_DELAY_SEGUNDOS = 1.2

# Si el cuerpo de una norma trae menos caracteres que esto, se asume lectura fallida
# (shell vacío / HTML incompleto) y se cae al título + resumen como respaldo.
MIN_CARACTERES_CUERPO = 250

# Si más de esta fracción de las normas no se pudieron leer, se dispara alerta:
# probablemente el BORA cambió el HTML o está bloqueando (fallar ruidoso).
MAX_FRACCION_FALLOS_LECTURA = 0.5

# Umbral de score para texto completo.
SCORE_MINIMO_TEXTO = 3.0

# Reglas anti-falsos-positivos para texto completo. Una coincidencia exige:
#  - score por encima del umbral, y
#  - una FRASE multipalabra O al menos 2 keywords DISTINTIVAS (términos
#    específicos, no genéricos ni del armazón del BORA).
# Así un texto largo no dispara alerta por compartir una o dos palabras comunes
# con un caso (premortem: avalancha de ruido). Calibrado con normas reales del
# 09/06/2026: bajó de 142 coincidencias a ~1 por norma, conservando las correctas.
EXIGIR_KEYWORD_DISTINTIVA = True
LONGITUD_KEYWORD_DISTINTIVA = 7   # palabras sueltas con 7+ letras pueden ser distintivas
MIN_KEYWORDS_DISTINTIVAS = 2      # mínimo de keywords distintivas (si no hay frase)

# --- FILTROS ---
# Normas de personal / actos administrativos rutinarios: si el TÍTULO contiene
# alguno de estos términos, la norma se ignora (no es una desregulación).
EXCLUSIONES_RRHH = [
    "DESIGNASE", "DASE POR ASIGNADA", "DASE POR PRORROGADA",
    "PRORROGASE", "ACEPTASE LA RENUNCIA", "CONTRATACIONES",
    "LICENCIA", "TRASLADO", "NOMBRAMIENTO", "CESE",
    # Personal militar/fuerzas de seguridad y otros actos de personal.
    "PROMOCIONES", "ASCENSO", "ASCENSOS", "CONDECORACION", "CONDECORACIONES",
    "INCORPORACION", "INCORPORASE", "INCORPORANSE", "PASE A RETIRO",
    "RETIRO", "RETIROS", "HABER DE RETIRO", "JUBILACION", "RECONOCIMIENTO DE SERVICIOS",
    "DISTINCIONES", "FELICITACIONES",
    # Variantes que el filtro por subcadena cubría de rebote y por palabra entera no.
    "DESIGNANSE", "DASE POR DESIGNADO", "DASE POR DESIGNADA", "DANSE POR DESIGNADOS",
    "DANSE POR DESIGNADAS", "DASE POR CONCLUIDA", "DASE POR CONCLUIDO",
    "PRORROGANSE", "TRASLADOS", "LICENCIAS",
]

# Tipos de norma que NO se cruzan contra la base (rutinarios: edictos, balances,
# convocatorias, notificaciones). Los avisos oficiales casi nunca son una
# desregulación, pero hacen ruido porque el organismo nombrado coincide con un caso.
TIPOS_NO_MATCHEABLES = {"Aviso"}

# Stoplist (palabras de ruido). Incluye el ARMAZÓN del sitio del BORA (menú, pie)
# y vocabulario legal/administrativo UBICUO que aparece en casi toda norma. NO
# incluye términos de dominio (VENTANILLA, COMERCIO, IMPORTACION, ARANCEL,
# JUGUETES, ARBITRAJE...) que sí distinguen un caso. Una palabra acá vale 0 y
# nunca cuenta como distintiva.
PALABRAS_RUIDO = {
    # Originales
    "TODAS", "TODOS", "OPTAR", "UNICO", "UNICA", "FIJOS", "BANCO",
    "NACION", "DECRETO", "DECRETOS", "NORMA", "NORMAS", "NORMATIVA", "NORMATIVAS",
    "ACTO", "ACTOS", "ENTIDADES", "ORGANISMOS", "ORGANISMO", "PERSONAL", "GENERAL",
    "NACIONAL", "NACIONALES", "ARGENTINA", "ARGENTINAS", "ARGENTINO", "ARGENTINOS",
    "CADA", "SERA", "DICHO", "DICHA", "PARTE", "PARTES",
    # Conectores, adjetivos y verbos genéricos
    "SERIA", "CONVENIENTE", "CONVENDRIA", "CONVENDRÍA", "INADECUADO", "INADECUADA",
    "ENCIMA", "CUANDO", "ENTRE", "MENOR", "MAYOR", "AMPLIAR", "BAJA", "PERMITE",
    "ELIMINAR", "ELIMINA", "DEROGAR", "DEROGACION", "DEROGASE", "MODIFICAR",
    "MODIFICACION", "MODIFICACIONES", "REQUIERE", "EXIGE", "PROHIBE", "PROHIBIR",
    "CREANDO", "FACILITE", "INCENTIVE", "ENCARECEN", "ENCARECIENDO", "ESTABLECIO",
    "ESTABLECESE", "ESTABLECIDO", "FIGURA", "REALIZAR", "ENCUENTRA", "MODELO",
    "INCISO", "VENCIDO", "PREVIA", "RESPECTO", "APLICACION",
    # Vocabulario legal/administrativo ubicuo (aparece en casi toda norma)
    "OBLIGACION", "ESTADO", "SISTEMA", "REGIMEN", "ANEXO", "REFORMA", "REGISTRO",
    "INFORMACION", "AGENCIA", "CONDICIONES", "PLAZOS", "COSTOS", "SERIE", "SERIAN",
    "DEBERIA", "PODRIA", "CONVENIENTES",
    "RESOLUCION", "RESOLUCIONES", "OFICIAL", "BOLETIN", "SECCION", "DERECHOS",
    "HUMANOS", "AUTORIDADES", "AUTORIDAD", "MEDIDAS", "MEDIDA", "DIRECCION",
    "DIRECCIONES", "MINISTERIO", "SECRETARIA", "GESTION", "RECURSOS", "CIUDADANOS",
    "JURIDICA", "JURIDICO", "VIGENTE", "VIGENCIA", "MARCO", "REGLAMENTO",
    "REGLAMENTARIA", "DISPOSICION", "DISPOSICIONES", "LEY", "LEYES", "EXPEDIENTE",
    "PUBLICO", "PUBLICA", "PUBLICOS", "PUBLICAS", "SERVICIOS", "SERVICIO",
    "INTERVENCION", "ARTICULOS", "ARTICULO", "PROCEDIMIENTO", "PROCEDIMIENTOS",
    "PERSONA", "PERSONAS", "FISICAS", "PRESTADORES", "TITULARES", "PRIVADO",
    "PRIVADA", "IMPLEMENTACION", "CONTRATO", "DESARROLLO", "INVESTIGACION",
    "SEGURIDAD", "APARTADO", "TECNICO", "TECNICOS", "TECNICA", "ESTUDIOS",
    "ESTUDIO", "DESPACHO", "ASIGNACION", "INFRAESTRUCTURA", "TERCEROS",
}

# Siglas cortas que sí son relevantes y no deben descartarse
SIGLAS_PERMITIDAS = {
    "DNU", "IVA", "UIF", "ANR", "SRT", "ART", "CNV", "UBA",
    "IGJ", "SSN", "SSS", "SAS", "BCE", "FCI", "PPP",
    "EIA", "UVA", "CEA", "APN", "CFI", "BNA", "YPF",
    "AGN", "PIB", "PBI", "ONP", "AFI", "FMI", "BCRA",
    "AFIP", "ARCA", "ANAC", "EANA", "ENACOM", "ANMAT",
    "SENASA", "ENRE", "CNRT", "ORSNA", "ENARGAS",
    # Siglas y códigos específicos de los casos de desregulación seguidos.
    "VUCE", "VUCEA", "CUD", "DDP", "BK", "BIT", "ZAP", "CIBU", "OMS",
    "OACI", "NCM", "LCM", "RENPI", "RENFO", "INADI", "INAES", "INET",
    "UNDEF", "INPRES", "CONETEC", "CONICET", "ARICCAME", "ENOHSA",
    "MIPYME", "PSAV", "ENOSHA", "INAFCI",
}

# --- Tipos de norma y sus patrones de detección ---
TIPOS_NORMA = [
    ("Decreto de Necesidad y Urgencia", [r"\bDNU\b", r"\bDECRETO DE NECESIDAD Y URGENCIA\b"]),
    ("Decreto",                         [r"\bDECRETO\b"]),
    ("Decisión Administrativa",         [r"\bDECISION ADMINISTRATIVA\b"]),
    ("Resolución Conjunta",             [r"\bRESOLUCION CONJUNTA\b"]),
    ("Resolución General",              [r"\bRESOLUCION GENERAL\b"]),
    ("Resolución",                      [r"\bRESOLUCION\b"]),
    ("Disposición",                     [r"\bDISPOSICION\b"]),
    ("Comunicación",                    [r"\bCOMUNICACION\b"]),
    ("Aviso",                           [r"\bAVISO\b"]),
    ("Ley",                             [r"\bLEY\b"]),
    ("Acordada",                        [r"\bACORDADA\b"]),
]

COLORES_TIPO = {
    "Decreto de Necesidad y Urgencia": ("#c0392b", "#fdecea"),
    "Decreto":                         ("#2c3e50", "#eaf2f8"),
    "Decisión Administrativa":         ("#8e44ad", "#f4ecf7"),
    "Resolución Conjunta":             ("#2980b9", "#ebf5fb"),
    "Resolución General":              ("#2980b9", "#ebf5fb"),
    "Resolución":                      ("#2471a3", "#d6eaf8"),
    "Disposición":                     ("#27ae60", "#eafaf1"),
    "Comunicación":                    ("#f39c12", "#fef9e7"),
    "Aviso":                           ("#95a5a6", "#f2f4f4"),
    "Ley":                             ("#c0392b", "#fdedec"),
    "Acordada":                        ("#7d3c98", "#f5eef8"),
    "Otros":                           ("#7f8c8d", "#f2f3f4"),
    "Personal (RRHH)":                 ("#bdc3c7", "#f8f9f9"),
}

ORDEN_TIPOS = [
    "Ley", "Decreto de Necesidad y Urgencia", "Decreto",
    "Decisión Administrativa", "Resolución Conjunta",
    "Resolución General", "Resolución", "Disposición",
    "Acordada", "Comunicación", "Aviso", "Otros", "Personal (RRHH)"
]


# ═══════════════════════════════════════════════════════════════════════════════
# FUNCIONES AUXILIARES
# ═══════════════════════════════════════════════════════════════════════════════

def normalizar_texto(texto):
    if not isinstance(texto, str):
        return ""
    texto = ''.join(
        c for c in unicodedata.normalize('NFD', texto)
        if unicodedata.category(c) != 'Mn'
    )
    texto = re.sub(r'[^A-Z0-9\s]', ' ', texto.upper())
    return re.sub(r'\s+', ' ', texto).strip()


def peso_keyword(keyword: str) -> float:
    k = keyword.strip().upper()
    if k in PALABRAS_RUIDO:
        return 0.0
    # Frase de varias palabras: señal muy fuerte (p. ej. "CONDICIONES HABILITANTES",
    # "CODIGO CIVIL Y COMERCIAL", "CONVENCIONES COLECTIVAS").
    if ' ' in k:
        return 3.0
    # Siglas relevantes (CONICET, VUCE, ARICCAME, ENARGAS, ...).
    if k in SIGLAS_PERMITIDAS:
        return 1.5
    n = len(k)
    if n <= 4:
        return 0.0
    elif n <= 6:
        return 0.8
    elif n <= 9:
        return 1.5
    elif n <= 12:
        return 2.0
    else:
        return 2.6


def es_distintiva(keyword: str) -> bool:
    """Una keyword es DISTINTIVA si es una frase de varias palabras o un término
    específico y largo. Las genéricas (ruido, palabras cortas) no lo son.
    Sirve para exigir al menos una señal fuerte antes de declarar coincidencia."""
    k = keyword.strip().upper()
    if not k or k in PALABRAS_RUIDO:
        return False
    if ' ' in k:
        return True
    if k in SIGLAS_PERMITIDAS:
        return True
    return len(k) >= LONGITUD_KEYWORD_DISTINTIVA


def es_keyword_valida(keyword: str) -> bool:
    """Determina si una keyword debe incluirse en el matching."""
    k = keyword.strip().upper()
    if not k:
        return False
    if len(k) <= 3:
        return k in SIGLAS_PERMITIDAS
    return True


def _get_via_proxy(url):
    """Lee una URL del BORA a través del Worker de Cloudflare, rotando lectores."""
    if _proxy_estado['fallos_seguidos'] >= BORA_PROXY_MAX_FALLOS:
        return None   # el proxy viene fallando: no gastar minutos en cada ficha
    h = {'X-Token': BORA_PROXY_TOKEN} if BORA_PROXY_TOKEN else {}
    for _ in range(len(BORA_PROXY_LECTORES)):
        nombre = BORA_PROXY_LECTORES[_proxy_estado['idx']]
        try:
            r = requests.get(BORA_PROXY_URL, params={'url': url, 'n': nombre},
                             headers=h, timeout=BORA_PROXY_TIMEOUT)
            if r.status_code == 403 and 'No autorizado' in r.text[:100]:
                # Lo rechaza el propio Worker: BORA_PROXY_TOKEN no coincide con el
                # TOKEN de Cloudflare. Cambiar de lector no sirve.
                _proxy_estado['fallos_seguidos'] = BORA_PROXY_MAX_FALLOS
                _proxy_estado['ultimo_motivo'] = ("el Worker rechazó el token "
                                                  "(BORA_PROXY_TOKEN no coincide)")
                print(f"  ❌ Proxy: {_proxy_estado['ultimo_motivo']}")
                return None
            if r.status_code < 500 and r.status_code not in (403, 429):
                _proxy_estado['fallos_seguidos'] = 0
                try:
                    with open(ARCHIVO_LECTOR_PROXY, 'w', encoding='utf-8') as f:
                        f.write(nombre + "\n")
                except OSError:
                    pass
                return r
            # 403/429 = el BORA bloqueó a ese lector (p. ej. quedó ubicado fuera de
            # Sudamérica); 5xx = el lector no conectó. En ambos casos: otro lector.
            _proxy_estado['ultimo_motivo'] = (f"el BORA respondió {r.status_code} a "
                                              f"todos los lectores del proxy")
            print(f"  ⚠️  Proxy ({nombre}): status {r.status_code}; pruebo otro lector")
        except requests.exceptions.RequestException as e:
            print(f"  ⚠️  Proxy ({nombre}): error de red ({e}); pruebo otro lector")
        _proxy_estado['idx'] = (_proxy_estado['idx'] + 1) % len(BORA_PROXY_LECTORES)
    _proxy_estado['fallos_seguidos'] += 1
    print(f"  ❌ Ningún lector del proxy pudo leer {url}")
    return None


def get_con_reintentos(url, headers, timeout=15, intentos=3, espera=5):
    if BORA_PROXY_URL and 'boletinoficial.gob.ar' in url:
        return _get_via_proxy(url)
    for intento in range(1, intentos + 1):
        try:
            r = requests.get(url, headers=headers, timeout=timeout)
            if r.status_code < 500:
                return r
            print(f"  ⚠️  Status {r.status_code} en intento {intento}/{intentos} — {url}")
        except requests.exceptions.RequestException as e:
            print(f"  ⚠️  Error de red en intento {intento}/{intentos}: {e}")
        if intento < intentos:
            time.sleep(espera)
    print(f"  ❌ Todos los intentos fallaron para {url}")
    return None


def obtener_texto_norma(url, headers):
    """Entra a la ficha de una norma y devuelve (resumen_oficial, cuerpo_texto).

    - resumen_oficial: el meta-description del BORA (siempre server-rendered;
      contiene organismo + tipo + título extendido de la norma).
    - cuerpo_texto: el texto visible de la página tras quitar menús y pie.
    Si la lectura falla, devuelve ('', '') y quien llama cae al título como respaldo.
    """
    r = get_con_reintentos(url, headers, timeout=20, intentos=2, espera=4)
    if r is None or r.status_code != 200:
        return "", ""

    try:
        soup = BeautifulSoup(r.text, 'html.parser')
        resumen = ""
        meta = soup.find('meta', attrs={'name': 'description'})
        if meta and meta.get('content'):
            resumen = meta['content']
        for tag in soup(['script', 'style', 'nav', 'footer', 'header', 'noscript']):
            tag.decompose()
        texto_pagina = soup.get_text(" ", strip=True)

        # CRÍTICO: recortar SOLO el cuerpo del aviso. La página del BORA trae un
        # armazón (menú "Boletín Oficial", pie con "Ministerio de Justicia y
        # Derechos Humanos", etc.) que, si se matchea, genera falsos positivos en
        # TODAS las normas. El cuerpo real va entre "Ver texto del aviso" y el
        # widget "Compartir por email" (o "Fecha de publicación" como respaldo).
        ini = texto_pagina.find("Ver texto del aviso")
        ini = ini + len("Ver texto del aviso") if ini != -1 else 0
        fin = texto_pagina.find("Compartir por email", ini)
        if fin == -1:
            m = re.search(r"Fecha de publicaci", texto_pagina[ini:])
            fin = ini + m.start() if m else len(texto_pagina)
        cuerpo = texto_pagina[ini:fin].strip()
        return resumen, cuerpo
    except Exception as e:
        print(f"  ⚠️  Error al parsear la ficha {url}: {e}")
        return "", ""


def clasificar_tipo_norma(titulo_normalizado: str) -> str:
    for nombre_tipo, patrones in TIPOS_NORMA:
        for patron in patrones:
            if re.search(patron, titulo_normalizado):
                return nombre_tipo
    return "Otros"


# Coincidencia por PALABRA/FRASE ENTERA (antes era por subcadena: "CESE" saltaba
# dentro de "PROCESES" y "RETIRO" dentro de "RETIROS DE MERCADERIA", etc.).
_PATRON_RRHH = re.compile(r'\b(?:' + '|'.join(re.escape(e) for e in EXCLUSIONES_RRHH) + r')\b')
# Salvaguarda: si el texto indica un cambio NORMATIVO, no se descarta como "personal"
# aunque tenga un término de la lista (p. ej. "Régimen de Contrataciones. Modificación",
# "Régimen de Licencias", "Retiro voluntario: reglamentación"). Preferimos revisar
# una norma de más a perder una desregulación en silencio.
_PATRON_NORMATIVO = re.compile(
    r'\b(?:MODIFICACION|MODIFICASE|MODIFICANSE|DEROGASE|DEROGANSE|DEROGACION|'
    r'SUSTITUYESE|SUSTITUYENSE|REGLAMENTACION|REGLAMENTASE|REGIMEN|REGLAMENTO|'
    r'CREASE|DISUELVESE|SUPRIMESE|ELIMINASE)\b')


def es_norma_de_rrhh(texto_normalizado: str) -> bool:
    """True si el título/resumen describe un acto de personal (designación, prórroga,
    renuncia, ascenso...). Usa palabras enteras y respeta la salvaguarda normativa."""
    if not _PATRON_RRHH.search(texto_normalizado):
        return False
    return not _PATRON_NORMATIVO.search(texto_normalizado)


def parsear_destinatarios(email_destino_raw: str) -> list:
    """Convierte la variable EMAIL_DESTINO en una lista de direcciones."""
    if not email_destino_raw:
        return []
    return [e.strip() for e in email_destino_raw.split(',') if e.strip()]


# ═══════════════════════════════════════════════════════════════════════════════
# MÓDULO 1: CARGA DE LA BASE (Excel local o Google Sheets)
# ═══════════════════════════════════════════════════════════════════════════════

def leer_base_excel_local():
    """Lee la hoja Radar desde el archivo .xlsx del repositorio."""
    archivo_excel = f"{NOMBRE_ARCHIVO_BASE}.xlsx"
    if not os.path.exists(archivo_excel):
        print(f"❌ Error: No se encontró el archivo '{archivo_excel}'.")
        sys.exit(1)
    try:
        df = pd.read_excel(archivo_excel, sheet_name=NOMBRE_HOJA_EXCEL)
        print(f"📄 Base leída desde Excel local: {len(df)} filas.")
        return df
    except Exception as e:
        print(f"❌ Error al leer el Excel: {e}")
        enviar_alerta_error("No se pudo leer el Excel local", str(e))
        sys.exit(1)


def leer_base_google_sheets():
    """Lee la hoja Radar desde Google Sheets con una cuenta de servicio.
    Requiere los secrets GOOGLE_SHEET_ID y GOOGLE_CREDENTIALS_JSON."""
    if not GOOGLE_SHEET_ID or not GOOGLE_CREDENTIALS_JSON:
        msg = ("Falta GOOGLE_SHEET_ID y/o GOOGLE_CREDENTIALS_JSON. No se puede leer "
               "la base desde Google Sheets. Cargá ambos secrets en GitHub o volvé a "
               "FUENTE_DATOS='excel_local'.")
        print(f"❌ {msg}")
        enviar_alerta_error("Faltan credenciales de Google Sheets", msg)
        sys.exit(1)
    import json
    import gspread
    from google.oauth2.service_account import Credentials

    # Google a veces devuelve 500/503 (backend saturado) o 429 (cuota) de forma
    # TRANSITORIA. No es un problema de configuración: reintentamos con esperas
    # crecientes antes de dar la lectura por fallida (evita corridas truncas y el
    # mail de alerta espurio que después genera un duplicado).
    TRANSITORIOS = ('500', '502', '503', '504', '429', 'timeout', 'timed out',
                    'connection', 'temporarily', 'unavailable')
    esperas = [0, 6, 15, 30]
    ultimo_error = None
    for intento, espera in enumerate(esperas, 1):
        if espera:
            print(f"   ↻ Reintentando lectura de Google Sheets en {espera}s "
                  f"(intento {intento}/{len(esperas)})...")
            time.sleep(espera)
        try:
            info = json.loads(GOOGLE_CREDENTIALS_JSON)
            scopes = ["https://www.googleapis.com/auth/spreadsheets.readonly"]
            creds = Credentials.from_service_account_info(info, scopes=scopes)
            gc = gspread.authorize(creds)
            ws = gc.open_by_key(GOOGLE_SHEET_ID).worksheet(NOMBRE_HOJA_EXCEL)
            df = pd.DataFrame(ws.get_all_records())  # fila 1 = encabezados
            if df.empty:
                raise ValueError("La hoja se leyó pero no tiene filas de datos.")
            print(f"☁️  Base leída desde Google Sheets: {len(df)} filas.")
            return df
        except Exception as e:
            ultimo_error = e
            es_transitorio = any(t in str(e).lower() for t in TRANSITORIOS)
            if not es_transitorio:
                break   # error de configuración/permiso: no tiene sentido reintentar
            print(f"   ⚠️  Bache transitorio de Google Sheets: {e}")

    msg = (f"No se pudo leer la base desde Google Sheets tras varios intentos: "
           f"{ultimo_error}. Verificá que la planilla esté compartida con el email de la "
           f"cuenta de servicio, que el ID y el nombre de hoja ('{NOMBRE_HOJA_EXCEL}') "
           f"sean correctos, y que la API de Google Sheets esté habilitada.")
    print(f"❌ {msg}")
    enviar_alerta_error("Error leyendo Google Sheets", msg)
    sys.exit(1)


def cargar_archivo_robusto():
    # Elegir la fuente según la configuración (no rompe nada: por defecto Excel local).
    if FUENTE_DATOS == 'google_sheets':
        print("🔗 Fuente de datos: Google Sheets")
        df = leer_base_google_sheets()
    else:
        print("🔗 Fuente de datos: Excel local")
        df = leer_base_excel_local()

    df.columns = [c.upper().strip() for c in df.columns]
    mapeo = {
        'ACCION_ESPERADA': 'ACCION',
        'ACCION ESPERADA': 'ACCION',
        'PALABRAS CLAVE': 'PALABRAS_CLAVE'
    }
    df = df.rename(columns=mapeo)

    if 'PALABRAS_CLAVE' not in df.columns:
        print("❌ Error: No se encontró la columna PALABRAS_CLAVE.")
        sys.exit(1)

    df['PALABRAS_CLAVE'] = df['PALABRAS_CLAVE'].fillna('').astype(str).str.upper()
    df['ACCION'] = df['ACCION'].fillna('REVISAR').astype(str).str.upper() if 'ACCION' in df.columns else 'REVISAR'

    if 'ID_CASO' not in df.columns:
        df['ID_CASO'] = [f"CASO-{i+1}" for i in range(len(df))]

    # --- Filtro de estado (CORREGIDO) ---
    # Antes el código activaba solo ESTADO == 'ACTIVO', pero en la base los estados
    # reales son 'Pendiente' e 'Inactivo': ninguno coincidía con 'ACTIVO', de modo
    # que se cruzaban apenas las filas con estado vacío. Ahora se ACTIVA todo lo que
    # no esté explícitamente inactivo (los 'Pendiente' y los vacíos pasan a activos).
    if 'ESTADO' in df.columns:
        df['ESTADO'] = df['ESTADO'].fillna('PENDIENTE').astype(str).str.upper().str.strip()
        total_antes = len(df)
        df = df[~df['ESTADO'].isin(ESTADOS_INACTIVOS)]
        excluidos = total_antes - len(df)
        print(f"   Estados: {total_antes} filas en la base → {len(df)} activas "
              f"({excluidos} inactivas excluidas).")
    else:
        print("   ⚠️  No hay columna ESTADO: se consideran activos todos los casos.")

    # --- Alarma de base vacía (fallar ruidoso, no silencioso) ---
    if len(df) == 0:
        msg = ("La base de datos quedó con 0 casos activos tras aplicar los filtros. "
               "Esto suele indicar un cambio en los nombres de columnas, en los valores "
               "de la columna ESTADO, o un archivo vacío. El radar se detiene para no "
               "enviar un 'sin coincidencias' engañoso.")
        print(f"❌ {msg}")
        enviar_alerta_error("Base de datos vacía (0 casos activos)", msg)
        sys.exit(1)

    print(f"✅ Base de datos cargada: {len(df)} casos activos.")
    return df


# ═══════════════════════════════════════════════════════════════════════════════
# MÓDULO 2: ESCANEO DEL BORA (solo Primera Sección)
# ═══════════════════════════════════════════════════════════════════════════════

# Identidad con la que el Radar lee el BORA. IMPORTANTE: el BORA bloquea ("Acceso
# automatizado no permitido", HTTP 403) a los programas que se hacen pasar por un
# navegador (User-Agent de Chrome) o que usan el de herramientas genéricas (curl,
# python-requests). Deja pasar a un bot que se identifica honestamente. Verificado
# el 16/12/2026: Chrome/curl/requests → 403; "RadarLyP/1.0 (+url)" → 200 con 72 normas.
# No volver a poner un User-Agent de navegador.
HEADERS_NAVEGADOR = {
    'User-Agent': 'RadarLyP/1.0 (+https://libertadyprogreso.org)',
    'Accept': 'text/html',
    'Accept-Language': 'es-AR,es;q=0.9',
}

# Mapa del 'tipo' de Vigía al TIPO del Radar. "OTRA" (avisos/edictos) → "Aviso",
# que el matching ya omite (igual que se omiten los avisos del BORA).
TIPO_VIGIA_A_RADAR = {
    "DNU": "Decreto de Necesidad y Urgencia",
    "DECRETO": "Decreto",
    "LEY": "Ley",
    "RESOLUCION": "Resolución",
    "DISPOSICION": "Disposición",
    "COMUNICACION": "Comunicación",
    "PROYECTO": "Otros",
    "OTRA": "Aviso",
}


def _vigia_get_json(path, params=None):
    """GET a la API de Vigía. Devuelve el JSON; lanza excepción si falla."""
    h = {'Accept': 'application/json', 'User-Agent': HEADERS_NAVEGADOR['User-Agent']}
    if VIGIA_API_TOKEN:
        h['Authorization'] = f"Bearer {VIGIA_API_TOKEN}"
    r = requests.get(f"{VIGIA_API_BASE}{path}", headers=h, params=params, timeout=VIGIA_TIMEOUT)
    if r.status_code != 200:
        raise RuntimeError(f"HTTP {r.status_code}: {r.text[:160]}")
    return r.json()


def _vigia_bora_fresco(hoy_iso):
    """True si la fuente bora_primera de Vigía está OK y actualizada al día de hoy."""
    data = _vigia_get_json("/health/sources")
    for s in data.get("sources", []):
        if s.get("code") == "bora_primera":
            ok = (s.get("last_status") == "ok" and not s.get("stale")
                  and s.get("max_fecha_publicacion") == hoy_iso)
            print(f"  🛰️  Vigía bora_primera: status={s.get('last_status')}, "
                  f"max_fecha={s.get('max_fecha_publicacion')}, stale={s.get('stale')} → "
                  f"{'FRESCO' if ok else 'no fresco'}")
            return ok
    print("  ⚠️  Vigía: no apareció la fuente 'bora_primera' en /health/sources.")
    return False


def _norma_desde_vigia(it):
    """Normaliza un item de Vigía al registro interno de norma."""
    organismo = it.get("organismo") or it.get("emisor") or ""
    numero = it.get("numero") or ""
    titulo = it.get("titulo") or ""
    texto_titulo = f"{organismo} {numero} {titulo}".strip()
    titulo_norm = normalizar_texto(texto_titulo)
    return {
        'TEXTO': texto_titulo[:200],
        'TEXTO_NORM': titulo_norm,
        'TEXTO_MATCH': titulo_norm,
        'TEXTO_ORIGINAL': texto_titulo,
        'URL': it.get("url"),
        'TIPO': TIPO_VIGIA_A_RADAR.get((it.get("tipo") or "").upper(), "Otros"),
        'ES_RRHH': es_norma_de_rrhh(titulo_norm),
        'VIGIA_RESUMEN': it.get("resumen") or "",
        'VIGIA_RESUMEN_IA': it.get("resumen_ia") or "",
    }


def obtener_lista_vigia(hoy_iso):
    """Lista de normas de HOY (Primera Sección) desde la API de Vigía.
    Devuelve (normas, ok). ok=False si Vigía no está fresca o falla → fallback."""
    try:
        if not _vigia_bora_fresco(hoy_iso):
            return [], False
        normas, vistas = [], set()
        for pagina in range(VIGIA_MAX_PAGINAS):
            data = _vigia_get_json("/normas", params={"limit": 100, "offset": pagina * 100})
            page = data.get("items", [])
            if not page:
                break
            hay_de_hoy = False
            for it in page:
                if it.get("fecha_publicacion") == hoy_iso:
                    hay_de_hoy = True
                    if (it.get("bora_seccion") == "Primera Sección"
                            and it.get("url") and it["url"] not in vistas):
                        vistas.add(it["url"])
                        normas.append(_norma_desde_vigia(it))
            if not hay_de_hoy:
                break   # ya pasamos el bloque de normas de hoy
        print(f"  🛰️  Vigía: {len(normas)} normas de hoy (Primera Sección).")
        return normas, True
    except Exception as e:
        print(f"  ⚠️  Vigía no disponible: {e}")
        return [], False


def obtener_lista_bora():
    """Lista de normas del día desde el scraping del índice del BORA (fallback).
    Devuelve (normas, ok)."""
    r = get_con_reintentos(URL_PRIMERA_SECCION, HEADERS_NAVEGADOR, timeout=30, intentos=4, espera=8)
    if r is None or r.status_code != 200:
        detalle = ("sin respuesta" if r is None else
                   f"HTTP {r.status_code}: {r.text[:80].strip()!r}")
        print(f"  ⚠️  No se pudo acceder a la Primera Sección del BORA ({detalle}).")
        return [], False
    soup = BeautifulSoup(r.text, 'html.parser')
    normas, vistas = [], set()
    for link in soup.find_all('a', href=True):
        href = link['href']
        texto = link.get_text(" ", strip=True).upper()
        if 'detalleAviso' in href and len(texto) > 10:
            full_url = URL_BORA_BASE + href if href.startswith('/') else href
            if full_url in vistas:
                continue
            vistas.add(full_url)
            tn = normalizar_texto(texto)
            normas.append({
                'TEXTO': texto, 'TEXTO_NORM': tn, 'TEXTO_MATCH': tn,
                'TEXTO_ORIGINAL': texto, 'URL': full_url,
                'TIPO': clasificar_tipo_norma(tn), 'ES_RRHH': es_norma_de_rrhh(tn),
                'VIGIA_RESUMEN': '', 'VIGIA_RESUMEN_IA': '',
            })
    return normas, True


def escanear_boletin():
    """Obtiene las normas del día (Vigía primaria, BORA fallback) y baja el texto
    completo de cada una. Devuelve (normas, leido_ok, fuente_usada)."""
    fecha_hoy = date.today().strftime('%d/%m/%Y')
    hoy_iso = (datetime.utcnow() - timedelta(hours=3)).strftime('%Y-%m-%d')  # fecha Argentina

    # --- Elegir fuente del listado ---
    if FUENTE_PRIMARIA == 'vigia':
        print(f"📡 Fuente primaria: Vigía — normas de hoy ({hoy_iso})...")
        normas, ok = obtener_lista_vigia(hoy_iso)
        if ok:
            fuente_usada = 'vigia'
        else:
            print("  ↩️  Vigía no disponible/atrasada → fallback al scraping del BORA.")
            normas, ok = obtener_lista_bora()
            fuente_usada = 'bora_fallback'
    else:
        print(f"📡 Fuente primaria: BORA (scraping) — {fecha_hoy}...")
        normas, ok = obtener_lista_bora()
        fuente_usada = 'bora'

    if not ok:
        return [], False, fuente_usada

    print(f"  ✅ {len(normas)} normas en la Primera Sección (fuente: {fuente_usada}).")

    # --- Leer el texto completo de cada norma sustantiva (igual para ambas fuentes) ---
    if LEER_TEXTO_COMPLETO:
        sustantivas = [n for n in normas
                       if not n['ES_RRHH'] and n['TIPO'] not in TIPOS_NO_MATCHEABLES]
        print(f"  📖 Leyendo el texto completo de {len(sustantivas)} normas "
              f"sustantivas (pausa de {BORA_DELAY_SEGUNDOS}s entre cada una)...")
        fallos = 0
        for i, norma in enumerate(sustantivas, 1):
            resumen, cuerpo = obtener_texto_norma(norma['URL'], HEADERS_NAVEGADOR)
            if len(cuerpo) < MIN_CARACTERES_CUERPO:
                fallos += 1
            # Texto a matchear = título + (resumen/resumen IA de Vigía, si hay) + cuerpo
            # del BORA. Los resúmenes de Vigía cubren el caso en que falle la lectura.
            combinado = (f"{norma['TEXTO']} {norma.get('VIGIA_RESUMEN', '')} "
                         f"{norma.get('VIGIA_RESUMEN_IA', '')} {resumen} {cuerpo}")
            norma['TEXTO_MATCH'] = normalizar_texto(combinado)
            norma['TEXTO_ORIGINAL'] = combinado
            # Con el listado del BORA el título casi no trae descripción ("Organismo –
            # Disposición 88/2026"): se re-evalúa el filtro de personal con el resumen
            # oficial de la ficha (y el de Vigía, si hay), no con el cuerpo completo.
            if not norma['ES_RRHH'] and es_norma_de_rrhh(normalizar_texto(
                    f"{norma['TEXTO']} {norma.get('VIGIA_RESUMEN', '')} {resumen}")):
                norma['ES_RRHH'] = True
            if i % 15 == 0:
                print(f"     ... {i}/{len(sustantivas)} leídas ({fallos} fallidas)")
            time.sleep(BORA_DELAY_SEGUNDOS)

        total = max(1, len(sustantivas))
        frac_fallos = fallos / total
        print(f"  ✅ Texto completo leído. Fallos de lectura: {fallos}/{total} ({frac_fallos:.0%}).")
        if frac_fallos > MAX_FRACCION_FALLOS_LECTURA:
            msg = (f"No se pudo leer el cuerpo de {fallos} de {total} normas "
                   f"({frac_fallos:.0%}). "
                   + (f"Causa detectada: {_proxy_estado['ultimo_motivo']}. "
                      if _proxy_estado.get('ultimo_motivo') else
                      "Posible bloqueo del BORA o cambio de HTML. ")
                   + f"La IA y el matching trabajaron solo con título y resumen de Vigía. "
                   f"Las coincidencias de hoy pueden ser incompletas: revisar manualmente.")
            print(f"  ⚠️  {msg}")
            enviar_alerta_error("Lectura de texto completo degradada", msg)

    return normas, True, fuente_usada


# ═══════════════════════════════════════════════════════════════════════════════
# MÓDULO 3: MATCHING CON LA BASE DE DATOS
# ═══════════════════════════════════════════════════════════════════════════════

def cruzar_con_base(normas, df):
    alertas = []
    normas_ignoradas = 0

    for norma in normas:
        if norma['ES_RRHH']:
            normas_ignoradas += 1
            continue

        # Saltar avisos oficiales y otros tipos rutinarios (no son desregulaciones;
        # solo generan ruido porque el organismo emisor coincide con un caso).
        if norma.get('TIPO') in TIPOS_NO_MATCHEABLES:
            continue

        # Matchear contra el texto completo si está disponible; si no, contra el título.
        texto_norma = norma.get('TEXTO_MATCH') or norma['TEXTO_NORM']
        umbral = SCORE_MINIMO_TEXTO if LEER_TEXTO_COMPLETO else SCORE_MINIMO

        for _, row in df.iterrows():
            id_caso = row['ID_CASO']
            accion = row['ACCION']

            keywords_crudas = str(row['PALABRAS_CLAVE']).replace(';', ',').split(',')
            keywords = [normalizar_texto(k) for k in keywords_crudas if es_keyword_valida(k)]
            if not keywords:
                continue

            score_total = 0.0
            keywords_encontradas = []
            distintivas_encontradas = []

            for k in keywords:
                patron = r'\b' + re.escape(k) + r'\b'
                if re.search(patron, texto_norma):
                    w = peso_keyword(k)
                    if w > 0:
                        score_total += w
                        keywords_encontradas.append(k)
                        if es_distintiva(k):
                            distintivas_encontradas.append(k)

            # Reglas anti-falsos-positivos:
            # 1) el score debe superar el umbral, y
            # 2) debe coincidir una FRASE multipalabra O al menos
            #    MIN_KEYWORDS_DISTINTIVAS keywords distintivas (términos
            #    específicos). Compartir una o dos palabras genéricas con el caso
            #    ya no alcanza para disparar una alerta.
            tiene_frase = any(' ' in k for k in keywords_encontradas)
            if score_total < umbral:
                continue
            if EXIGIR_KEYWORD_DISTINTIVA and not (
                tiene_frase or len(distintivas_encontradas) >= MIN_KEYWORDS_DISTINTIVAS
            ):
                continue

            ya_alertado = any(
                a['ID'] == id_caso and a['URL'] == norma['URL']
                for a in alertas
            )
            if ya_alertado:
                continue

            print(
                f"  🎯 Match: {id_caso} | score={score_total:.1f} "
                f"| distintivas={distintivas_encontradas} | todas={keywords_encontradas}"
            )

            alertas.append({
                'ID': id_caso,
                'ACCION': accion,
                'URL': norma['URL'],
                'TITULO': norma['TEXTO'][:150],
                'SCORE': score_total,
                'KEYWORDS_ENCONTRADAS': keywords_encontradas,
                'KEYWORDS_DISTINTIVAS': distintivas_encontradas,
                'TIPO': norma['TIPO'],
                # Contexto para la capa de IA:
                'ORGANISMO': str(row.get('ORGANISMO', '') or ''),
                'NUMERO_NORMA': str(row.get('NUMERO_NORMA', '') or ''),
                'TEXTO_NORMA': norma.get('TEXTO_ORIGINAL', norma['TEXTO']),
            })

    return alertas, normas_ignoradas


# ═══════════════════════════════════════════════════════════════════════════════
# MÓDULO 3-BIS: CONFIRMACIÓN CON IA (Claude, con Gemini como alternativa)
# ═══════════════════════════════════════════════════════════════════════════════

def _consultar_claude(prompt: str) -> str:
    """Consulta la API de Claude (Messages API) y devuelve el texto de la respuesta.
    Lanza una excepción con el motivo concreto si algo falla (para diagnóstico)."""
    headers_ia = {
        # La key va en un header: nunca aparece en el log ni en los emails.
        "x-api-key": ANTHROPIC_API_KEY,
        "anthropic-version": "2023-06-01",
        "content-type": "application/json",
    }
    body = {
        "model": CLAUDE_MODEL,
        "max_tokens": 800,
        "temperature": 0,
        "system": "Respondés exclusivamente con un objeto JSON válido, sin texto antes ni después.",
        "messages": [{"role": "user", "content": prompt}],
    }
    # Errores de configuración: no tiene sentido reintentar.
    NO_REINTENTAR = (401, 403, 404)
    esperas = [0, 5, 15, 30]
    ultimo_error = None
    for espera in esperas:
        if espera:
            time.sleep(espera)
        try:
            r = requests.post(CLAUDE_API_URL, json=body, headers=headers_ia, timeout=60)
        except requests.exceptions.RequestException as e:
            ultimo_error = RuntimeError(f"red: {e}")
            continue
        if r.status_code == 400:
            txt = r.text[:300]
            # Sin saldo en la organización de la Console → tratar como cuota agotada.
            if 'credit balance' in txt.lower() or 'billing' in txt.lower():
                raise RuntimeError(f"CUOTA (sin créditos de API): {txt[:160]}")
            # Algunos modelos no aceptan 'temperature': reintentar sin el campo.
            if 'temperature' in txt.lower() and 'temperature' in body:
                body.pop('temperature')
                ultimo_error = RuntimeError(f"HTTP 400: {txt[:160]}")
                continue
            raise RuntimeError(f"HTTP 400: {txt}")
        if r.status_code in NO_REINTENTAR:
            raise RuntimeError(f"HTTP {r.status_code}: {r.text[:200]}")
        if r.status_code == 429:
            # Límite de velocidad (no de saldo): esperar lo que indique la API.
            try:
                pausa = min(60, int(float(r.headers.get('retry-after', '10'))))
            except ValueError:
                pausa = 10
            time.sleep(pausa)
            ultimo_error = RuntimeError(f"HTTP 429: {r.text[:160]}")
            continue
        if r.status_code != 200:
            # 500 / 529 (saturado): transitorio → reintentar con más espera.
            ultimo_error = RuntimeError(f"HTTP {r.status_code}: {r.text[:160]}")
            continue
        data = r.json()
        textos = [b.get("text", "") for b in (data.get("content") or [])
                  if b.get("type") == "text" and b.get("text")]
        if not textos:
            ultimo_error = RuntimeError(
                f"respuesta sin texto (stop_reason={data.get('stop_reason', '?')})")
            continue
        return " ".join(textos)
    raise ultimo_error


def _consultar_claude_code(prompt: str) -> str:
    """Consulta a Claude mediante Claude Code en modo no interactivo ("claude -p"),
    autenticado con el plan del usuario (CLAUDE_CODE_OAUTH_TOKEN). El prompt va por
    stdin y la respuesta vuelve en JSON ({"result": ..., "is_error": ...})."""
    import json
    import shutil
    import subprocess
    import tempfile
    exe = shutil.which('claude')
    if not exe:
        raise RuntimeError("no está instalado Claude Code (comando 'claude') en el runner")
    cmd = [exe, '-p', '--output-format', 'json', '--model', CLAUDE_CODE_MODEL,
           '--max-turns', '1']
    esperas = [0, 10]
    ultimo_error = None
    # Carpeta vacía como directorio de trabajo: que no lea archivos del repo.
    with tempfile.TemporaryDirectory() as cwd:
        for espera in esperas:
            if espera:
                time.sleep(espera)
            try:
                r = subprocess.run(cmd, input=prompt, capture_output=True, text=True,
                                   timeout=IA_TIMEOUT_CLAUDE_CODE, cwd=cwd, env=os.environ.copy())
            except subprocess.TimeoutExpired:
                ultimo_error = RuntimeError("timeout de claude -p")
                continue
            salida = (r.stdout or '').strip()
            try:
                data = json.loads(salida) if salida else {}
            except ValueError:
                data = {}
            resultado = str(data.get('result') or '')
            detalle = (resultado or r.stderr or salida)[:200]
            baja = detalle.lower()
            if data.get('is_error') or r.returncode != 0 or not resultado:
                # Límite de uso del plan alcanzado → tratar como cuota agotada.
                if 'limit' in baja and ('usage' in baja or 'reached' in baja or 'reset' in baja):
                    raise RuntimeError(f"CUOTA (límite del plan): {detalle}")
                # Token inválido o vencido: no tiene sentido reintentar.
                if any(k in baja for k in ('invalid api key', 'oauth', 'unauthorized',
                                           'authentication', 'login', '401')):
                    raise RuntimeError(f"autenticación de Claude Code: {detalle}")
                ultimo_error = RuntimeError(f"claude -p (código {r.returncode}): {detalle}")
                continue
            return resultado
    raise ultimo_error


def _consultar_ia(prompt: str) -> str:
    """Despacha la consulta al proveedor configurado (IA_PROVEEDOR)."""
    if IA_PROVEEDOR == 'claude':
        return _consultar_claude(prompt)
    if IA_PROVEEDOR == 'claude_code':
        return _consultar_claude_code(prompt)
    return _consultar_gemini(prompt)


def _consultar_gemini(prompt: str) -> str:
    """Hace una consulta a la API de Gemini y devuelve el texto de la respuesta.
    Lanza una excepción con el motivo concreto si algo falla (para diagnóstico)."""
    url = f"{GEMINI_API_BASE}/{GEMINI_MODEL}:generateContent"
    # La key va en un header (no en la URL) para que nunca aparezca en mensajes de
    # error, que terminan en el log público de Actions o en el email.
    headers_ia = {"x-goog-api-key": GEMINI_API_KEY}
    generation_config = {"temperature": 0, "maxOutputTokens": 600,
                         "responseMimeType": "application/json"}
    # Los modelos flash "completos" 2.5/3 "piensan" por defecto y se comen el
    # presupuesto de tokens dejando la respuesta vacía. Desactivamos ese pensamiento.
    # flash-lite ya viene sin pensamiento, así que NO le mandamos el parámetro
    # (evita un posible rechazo del campo).
    if ("2.5" in GEMINI_MODEL or "3." in GEMINI_MODEL) and "lite" not in GEMINI_MODEL:
        generation_config["thinkingConfig"] = {"thinkingBudget": 0}
    body = {"contents": [{"parts": [{"text": prompt}]}], "generationConfig": generation_config}

    # Errores de configuración (no tiene sentido reintentar): key/modelo/permiso.
    NO_REINTENTAR = (400, 401, 403, 404)
    # Esperas crecientes solo ante fallos TRANSITORIOS (503 saturado, 5xx, red).
    # El 429 (cuota) NO se reintenta: reintentar quema más cuota y alarga la corrida.
    esperas = [0, 5, 12]
    ultimo_error = None
    for espera in esperas:
        if espera:
            time.sleep(espera)
        try:
            r = requests.post(url, json=body, headers=headers_ia, timeout=40)
        except requests.exceptions.RequestException as e:
            ultimo_error = RuntimeError(f"red: {e}")
            continue
        if r.status_code in NO_REINTENTAR:
            # Surface el mensaje real (key inválida, modelo inexistente…) y cortar ya.
            raise RuntimeError(f"HTTP {r.status_code}: {r.text[:200]}")
        if r.status_code == 429:
            # Cuota agotada (por minuto o por día). Cortar de una: el que llama
            # detecta "CUOTA" y deja de consultar a la IA por el resto de la corrida.
            raise RuntimeError(f"CUOTA (HTTP 429): {r.text[:140]}")
        if r.status_code != 200:
            # 503 / 5xx: transitorio → reintentar con más espera.
            ultimo_error = RuntimeError(f"HTTP {r.status_code}: {r.text[:160]}")
            continue
        data = r.json()
        cands = data.get("candidates") or []
        if not cands:
            ultimo_error = RuntimeError(f"sin candidates: {str(data)[:160]}")
            continue
        parts = (cands[0].get("content") or {}).get("parts") or []
        textos = [p.get("text", "") for p in parts if p.get("text")]
        if not textos:
            ultimo_error = RuntimeError(
                f"respuesta sin texto (finishReason={cands[0].get('finishReason', '?')})")
            continue
        return " ".join(textos)
    raise ultimo_error


def leer_explicaciones():
    """Devuelve {ID_CASO: texto} con la explicación de cada caso (hoja "Explicaciones":
    columnas Nº / Propuesta / Normativa / Resumen). Le da a la IA el CONTEXTO de qué
    proponemos en cada caso. Nunca corta la corrida: ante cualquier problema, {}."""
    try:
        if FUENTE_DATOS == 'google_sheets' and GOOGLE_SHEET_ID and GOOGLE_CREDENTIALS_JSON:
            import json
            import gspread
            from google.oauth2.service_account import Credentials
            creds = Credentials.from_service_account_info(
                json.loads(GOOGLE_CREDENTIALS_JSON),
                scopes=["https://www.googleapis.com/auth/spreadsheets.readonly"])
            filas = gspread.authorize(creds).open_by_key(GOOGLE_SHEET_ID) \
                .worksheet(HOJA_EXPLICACIONES).get_all_values()
        else:
            d = pd.read_excel(f"{NOMBRE_ARCHIVO_BASE}.xlsx", sheet_name=HOJA_EXPLICACIONES,
                              header=None, dtype=str).fillna('')
            filas = d.values.tolist()
        # Buscar la fila de encabezados (la que tiene "Resumen").
        cab = next(i for i, f in enumerate(filas)
                   if any(normalizar_texto(str(c)) == 'RESUMEN' for c in f))
        enc = [normalizar_texto(str(c)) for c in filas[cab]]
        c_id = 0
        c_res = enc.index('RESUMEN')
        c_prop = enc.index('PROPUESTA') if 'PROPUESTA' in enc else None
        c_norm = enc.index('NORMATIVA') if 'NORMATIVA' in enc else None
        out = {}
        for f in filas[cab + 1:]:
            cid = str(f[c_id]).strip().upper() if len(f) > c_id else ''
            if not cid.startswith('DESREG'):
                continue
            partes = []
            for etiqueta, c in (("Normativa", c_norm), ("Propuesta", c_prop), ("Resumen", c_res)):
                if c is not None and c < len(f) and str(f[c]).strip():
                    partes.append(f"{etiqueta}: {str(f[c]).strip()}")
            if partes:
                out[cid] = " | ".join(partes)[:1500]
        print(f"  📚 Explicaciones de casos cargadas para la IA: {len(out)}.")
        return out
    except Exception as e:
        print(f"  ⚠️  No se pudo leer la hoja '{HOJA_EXPLICACIONES}' (la IA sigue sin ese "
              f"contexto): {e}")
        return {}


def confirmar_con_ia(id_caso, accion, desc_caso, texto_norma):
    """Le pide a la IA un VEREDICTO sobre la relación entre la norma y el caso:
      - "actua":  la norma ACTÚA sobre el objetivo del caso (lo deroga, modifica,
                  sustituye, crea, disuelve o reglamenta). Exige citar la EVIDENCIA.
      - "tema":   es del mismo tema/organismo pero no actúa sobre el objetivo.
      - "no":     solo lo menciona, lo usa o comparte vocabulario.
    Devuelve (veredicto, evidencia, razon); veredicto=None si la IA no respondió."""
    import json
    prompt = f"""Sos analista de políticas públicas de la Fundación Libertad y Progreso. \
Seguimos normas y organismos que proponemos desregular. Un filtro de palabras clave marcó que la norma \
publicada hoy en el Boletín Oficial podría tener que ver con UNO de nuestros casos. Tenés que decidir si \
de verdad nos importa. Sé estricto: el filtro ya trae muchos falsos positivos.

Clasificá la relación con UNO de estos veredictos:

- "actua": la norma TIENE POR OBJETO cambiar el objetivo del caso, es decir, DEROGA, MODIFICA, SUSTITUYE, \
CREA, DISUELVE o REGLAMENTA la norma, el régimen, la obligación o el organismo que figura como objetivo \
del caso. Para elegir "actua" TENÉS que copiar en "evidencia" la frase textual de la norma (artículo o \
considerando) que lo demuestra.
- "tema": la norma es del mismo tema u organismo y vale la pena que un analista la mire, pero NO actúa \
sobre el objetivo del caso (por ejemplo, regula otra cosa del mismo organismo).
- "no": la norma solo MENCIONA, CITA o USA al organismo o la norma del caso como parte de otro trámite \
(lo invoca como fundamento, le pide un dictamen o un informe, fija sueldos, bonificaciones, designaciones \
o gastos de su personal, aprueba un acto de rutina) o solo comparte vocabulario.

Ejemplos:
- Caso: eliminar el Tribunal de Tasaciones. Norma que usa un informe de valor del Tribunal para una \
expropiación → "no".
- Caso: modificar la ley de un organismo. Norma que fija bonificaciones al personal de ese organismo → "no".
- Caso: simplificar un trámite de la IGJ. Norma de otro organismo que digitaliza otro trámite → "no" \
(o "tema" si es la misma materia y vale la pena mirarla).
- Caso: derogar un artículo de la Ley 26.522. Norma que REGLAMENTA ese artículo → "actua", con la \
evidencia del artículo que lo reglamenta.

Ante la duda entre "actua" y "tema", elegí "tema". Ante la duda entre "tema" y "no", elegí "no".

CASO {id_caso} (acción que proponemos: {accion}):
{desc_caso}

NORMA DEL BOLETÍN:
{texto_norma[:IA_MAX_CHARS_NORMA]}

Respondé SOLO con un JSON válido, sin texto adicional:
{{"veredicto": "actua"|"tema"|"no", "evidencia": "<cita textual breve de la norma, o vacío>", \
"razon": "<una frase: qué hace la norma y por qué ese veredicto>"}}"""
    try:
        txt = _consultar_ia(prompt).strip()
        m = re.search(r'\{.*\}', txt, re.DOTALL)
        if not m:
            # Respuesta sin JSON: incierto → None (se conserva para revisión manual).
            return None, "", f"respuesta no interpretable: {txt[:120]}"
        obj = json.loads(m.group(0))
        veredicto = str(obj.get('veredicto', '')).strip().lower()
        if veredicto not in ('actua', 'tema', 'no'):
            return None, "", f"veredicto inválido: {txt[:120]}"
        return (veredicto, str(obj.get('evidencia', '') or '').strip()[:300],
                str(obj.get('razon', '') or '')[:300])
    except Exception as e:
        return None, "", f"error: {e}"


def confirmar_alertas_con_ia(alertas):
    """Revisa cada candidata con la IA. Devuelve (confirmadas, revisar, descartadas):
      - confirmadas: la norma actúa sobre el objetivo del caso, con evidencia textual.
      - revisar: del mismo tema/organismo pero sin acción clara sobre el objetivo, o
        "actúa" sin evidencia citada. No se descarta: va en naranja.
      - descartadas: solo menciona/usa al organismo o comparte vocabulario.
    Ante un error/duda de la IA, NO se pierde la candidata (queda en 'confirmadas' con nota)."""
    if not IA_API_KEY:
        msg = (f"USAR_IA está activado pero falta {IA_SECRET}. Se envían las "
               f"coincidencias por keywords sin el filtro de IA. Cargá el secret "
               f"{IA_SECRET} o poné USAR_IA=false.")
        print(f"  ⚠️  {msg}")
        enviar_alerta_error(f"IA activada sin {IA_SECRET}", msg)
        return alertas, [], []

    # Repartir candidatas para NO pasarnos de la cuota: se mandan a la IA hasta
    # IA_MAX_POR_CASO por caso y IA_MAX_CONSULTAS en total. El resto queda "sin
    # revisar" (se conserva arriba con nota; no se pierde nada).
    a_revisar_ia, sin_revisar, vistos_por_caso = [], [], {}
    for a in alertas:
        cid = a['ID']
        vistos_por_caso[cid] = vistos_por_caso.get(cid, 0) + 1
        if vistos_por_caso[cid] <= IA_MAX_POR_CASO and len(a_revisar_ia) < IA_MAX_CONSULTAS:
            a_revisar_ia.append(a)
        else:
            sin_revisar.append(a)

    confirmadas, revisar, descartadas, errores = [], [], [], 0
    cuota_agotada = False
    errores_seguidos, ia_caida, motivo_caida = 0, False, ''
    inicio_ia = time.time()
    explicaciones = leer_explicaciones()
    for i, a in enumerate(a_revisar_ia):
        # Freno por tiempo: si la IA viene lenta, no seguir esperando.
        if time.time() - inicio_ia > IA_PRESUPUESTO_SEGUNDOS:
            ia_caida, motivo_caida = True, (f"se superó el tiempo máximo de la fase de IA "
                                            f"({IA_PRESUPUESTO_SEGUNDOS // 60} min)")
            print(f"  🤖 ⏱️  {motivo_caida}: el resto queda sin revisar por IA")
            sin_revisar.extend(a_revisar_ia[i:])
            break
        expl = explicaciones.get(str(a['ID']).strip().upper(), '')
        desc = (f"Organismo: {a.get('ORGANISMO', '')}. "
                f"Norma objetivo: {a.get('NUMERO_NORMA', '')}. "
                + (f"Qué proponemos: {expl}. " if expl else "")
                + f"Términos que coincidieron: {', '.join(a['KEYWORDS_ENCONTRADAS'])}.")
        veredicto, evidencia, razon = confirmar_con_ia(a['ID'], a['ACCION'], desc,
                                                       a.get('TEXTO_NORMA', ''))
        # Cuota agotada: dejar de consultar la IA por el resto de la corrida.
        if veredicto is None and 'CUOTA' in (razon or '').upper():
            cuota_agotada = True
            print(f"  🤖 {a['ID']}: 🚫 cuota de IA agotada — se deja de consultar por hoy")
            sin_revisar.extend(a_revisar_ia[i:])   # este y los que faltan quedan sin revisar
            break
        a['IA_RAZON'] = razon
        if veredicto is None:
            errores += 1
            errores_seguidos += 1
            a['IA_RAZON'] = f"IA no disponible ({razon}); revisar manualmente"
            confirmadas.append(a); estado = "⚠️ sin respuesta"
            print(f"  🤖 {a['ID']}: {estado} — {a['IA_RAZON']}")
            if errores_seguidos >= IA_MAX_ERRORES_SEGUIDOS:
                ia_caida, motivo_caida = True, (f"{errores_seguidos} errores seguidos; "
                                                f"último: {razon}")
                print(f"  🤖 🚫 IA caída ({motivo_caida}): se deja de consultar por hoy")
                sin_revisar.extend(a_revisar_ia[i + 1:])
                break
            continue
        errores_seguidos = 0
        if veredicto == 'no':
            descartadas.append(a); estado = "✖ descarta"
        elif veredicto == 'actua' and len(evidencia) >= 15:
            a['IA_RAZON'] = f"{razon} — Evidencia: «{evidencia}»"
            confirmadas.append(a); estado = "✅ confirma"
        else:
            # "tema", o "actua" sin evidencia textual: no se pierde, va a revisar.
            if veredicto == 'actua':
                a['IA_RAZON'] = f"{razon} (la IA no citó evidencia textual)"
            revisar.append(a); estado = "🔶 para revisar"
        print(f"  🤖 {a['ID']}: {estado} — {a['IA_RAZON']}")
        time.sleep(IA_DELAY_SEGUNDOS)

    # Candidatas no revisadas por IA (tope por caso/total o cuota): se conservan
    # arriba con nota, para no perder ninguna coincidencia real.
    for a in sin_revisar:
        if not a.get('IA_RAZON'):
            a['IA_RAZON'] = ("no revisada por IA (tanda del día / tope de cuota); "
                             "revisar manualmente")
        confirmadas.append(a)

    print(f"  🤖 IA: {len(confirmadas)} firmes, {len(revisar)} para revisar, "
          f"{len(descartadas)} descartadas | {len(sin_revisar)} sin revisar por IA "
          f"(cuota_agotada={cuota_agotada}).")
    if ia_caida:
        enviar_alerta_error(
            f"La IA ({IA_PROVEEDOR}) no respondió hoy",
            f"Motivo: {motivo_caida}. El mail del día salió igual, con las coincidencias "
            f"por keywords marcadas como 'no revisadas por IA'. Si usa Claude Code, "
            f"revisar que el secret CLAUDE_CODE_OAUTH_TOKEN siga vigente (regenerarlo con "
            f"'claude setup-token') y el log del paso 'Instalar Claude Code'.")
    if cuota_agotada:
        enviar_alerta_error(
            "Cuota de IA agotada hoy",
            ("Se quedó sin créditos la organización de la Claude Console y varias "
             "coincidencias quedaron SIN revisar por IA (se muestran igual, marcadas). "
             "Revisar el saldo en platform.claude.com > Billing (los créditos mensuales "
             "del plan se renuevan con cada ciclo de facturación).")
            if IA_PROVEEDOR == 'claude' else
            ("Se alcanzó el límite de uso del plan de Claude del usuario cuyo token usa "
             "el Radar (CLAUDE_CODE_OAUTH_TOKEN), y varias coincidencias quedaron SIN "
             "revisar por IA (se muestran igual, marcadas). El límite se restablece solo; "
             "si pasa seguido, conviene pasar a créditos de API (ANTHROPIC_API_KEY).")
            if IA_PROVEEDOR == 'claude_code' else
            ("Se agotó la cuota gratuita de Gemini y varias coincidencias quedaron SIN "
             "revisar por IA (se muestran igual, marcadas). Suele resetearse al día "
             "siguiente; si pasa seguido, conviene subir el modelo/plan o afinar keywords."))
    return confirmadas, revisar, descartadas


# ═══════════════════════════════════════════════════════════════════════════════
# MÓDULO 4: CONSTRUCCIÓN DEL EMAIL
# ═══════════════════════════════════════════════════════════════════════════════

def construir_html_listado(normas):
    """Genera un listado limpio de normas agrupadas por tipo (sin IA)."""
    if not normas:
        return ""

    # Agrupar por tipo
    por_tipo = {}
    total_rrhh = 0
    for n in normas:
        if n['ES_RRHH']:
            total_rrhh += 1
            continue
        tipo = n['TIPO']
        if tipo not in por_tipo:
            por_tipo[tipo] = []
        por_tipo[tipo].append(n)

    total_sustantivas = sum(len(v) for v in por_tipo.values())

    html = f"""
    <div style="margin-top: 30px; border-top: 3px solid #2c3e50; padding-top: 20px;">
        <h2 style="color: #2c3e50; margin-bottom: 5px;">
            📋 Normas publicadas hoy en la Primera Sección
        </h2>
        <p style="color: #7f8c8d; margin-top: 0;">
            {total_sustantivas} normas sustantivas — {total_rrhh} de personal/RRHH filtradas
        </p>
    """

    for tipo in ORDEN_TIPOS:
        if tipo == "Personal (RRHH)" or tipo not in por_tipo:
            continue
        lista = por_tipo[tipo]
        color_borde, color_fondo = COLORES_TIPO.get(tipo, ("#7f8c8d", "#f2f3f4"))

        html += f"""
        <div style="margin: 15px 0;">
            <h3 style="color: {color_borde}; border-bottom: 2px solid {color_borde};
                       padding-bottom: 5px; margin-bottom: 8px;">
                {tipo} ({len(lista)})
            </h3>
        """

        for norma in lista:
            titulo = _html.escape(norma['TEXTO'][:140])
            if len(norma['TEXTO']) > 140:
                titulo += "..."

            html += f"""
            <div style="background-color: {color_fondo}; padding: 10px 14px;
                        border-left: 4px solid {color_borde}; margin: 6px 0 6px 10px;
                        border-radius: 0 4px 4px 0;">
                <p style="margin: 0 0 4px 0; font-size: 13px; color: #2c3e50;">
                    {titulo}
                </p>
                <a href="{norma['URL']}" style="font-size: 12px; color: {color_borde};">
                    🔗 Ver norma completa
                </a>
            </div>
            """

        html += "</div>"

    if total_rrhh > 0:
        html += f"""
        <p style="color: #95a5a6; font-style: italic; margin-top: 15px;">
            + {total_rrhh} resoluciones de personal filtradas
            (designaciones, prórrogas, renuncias, etc.)
        </p>
        """

    html += "</div>"
    return html


def construir_email_completo(alertas, normas_ignoradas, listado_html="", descartadas_ia=None,
                             fuente_usada=None, revisar_ia=None):
    fecha_hoy = date.today().strftime('%d/%m/%Y')

    # Nota de fuente: si se usó el fallback (Vigía no disponible), avisarlo arriba.
    nota_fuente = ""
    if fuente_usada == 'bora_fallback':
        nota_fuente = ("""
        <p style="background:#fef9e7; border:1px solid #f39c12; border-radius:4px;
                  padding:8px 12px; font-size:12px; color:#7d6608; margin:0 0 10px 0;">
            ⚠️ Vigía no estaba disponible o actualizada hoy: se leyó el BORA directamente
            (fuente de respaldo). El resultado es válido; solo cambió la fuente del listado.
        </p>""")
    if BORA_PROXY_URL:
        nota_fuente += ("""
        <p style="color:#95a5a6; font-size:11px; margin:0 0 10px 0;">
            Lectura del BORA a través del intermediario de Cloudflare (bora-proxy-sam).
        </p>""")

    cuerpo = f"""
    <div style="font-family: 'Segoe UI', Arial, sans-serif; max-width: 800px; margin: 0 auto;">
        <h2 style="color: #2c3e50;">Radar Legislativo — {fecha_hoy}</h2>
        <p><a href='{URL_PRIMERA_SECCION}'>Ver Primera Sección en el BORA</a></p>
        {nota_fuente}
        <hr style="border: 1px solid #ecf0f1;">
    """

    # Coincidencias con la base de datos
    if alertas:
        cuerpo += f"""
        <div style="background-color: #fdf2f2; border: 1px solid #e74c3c;
                    padding: 15px; border-radius: 6px; margin: 15px 0;">
            <h3 style="color: #e74c3c; margin-top: 0;">
                🎯 {len(alertas)} coincidencia(s) con tu base de datos
            </h3>
        """
        for a in alertas:
            cuerpo += f"""
            <div style="background: white; padding: 12px; margin: 10px 0;
                        border-left: 4px solid #e74c3c; border-radius: 0 4px 4px 0;">
                <h4 style="margin: 0 0 5px 0; color: #2c3e50;">
                    Caso: {a['ID']} — Acción: {a['ACCION']}
                </h4>
                <p style="margin: 3px 0; font-size: 13px;">
                    <b>Tipo:</b> {a['TIPO']}
                </p>
                <p style="margin: 3px 0; font-size: 13px;">
                    <b>Score:</b> {a['SCORE']:.1f} —
                    <b>Coincidencia por:</b> {', '.join(a.get('KEYWORDS_DISTINTIVAS') or a['KEYWORDS_ENCONTRADAS'])}
                </p>
                <p style="margin: 3px 0; font-size: 12px; color: #7f8c8d;">
                    Otras keywords: {', '.join(a['KEYWORDS_ENCONTRADAS'])}
                </p>
                <p style="margin: 3px 0; font-size: 13px; color: #16a085;">
                    {('🤖 <b>IA:</b> ' + _html.escape(a['IA_RAZON'])) if a.get('IA_RAZON') else ''}
                </p>
                <p style="margin: 3px 0; font-size: 13px;">
                    <b>Título:</b> {_html.escape(a['TITULO'])}
                </p>
                <p style="margin: 5px 0 0 0;">
                    <a href='{a['URL']}' style="font-size: 12px;">🔗 Leer norma completa</a>
                </p>
            </div>
            """
        cuerpo += "</div>"
    else:
        cuerpo += """
        <p style="color: #27ae60; font-weight: bold; margin-bottom: 4px;">
            ✅ El Boletín de hoy se leyó con éxito, pero no hubo coincidencias firmes con la base.
        </p>
        <p style="color: #7f8c8d; font-size: 13px; margin-top: 0;">
            Igual se sugiere una revisión manual del listado de abajo por las dudas.
        </p>
        """

    # Para revisar: del tema del caso, pero la IA no vio (con evidencia) que la norma
    # actúe sobre el objetivo. No se descartan: van en naranja.
    if revisar_ia:
        cuerpo += f"""
        <div style="background-color:#fef5e7; border:1px solid #e67e22;
                    border-radius:6px; padding:12px 15px; margin:15px 0;">
            <h4 style="color:#ca6f1e; margin:0 0 8px 0;">
                🔶 {len(revisar_ia)} para revisar — del tema, sin acción clara sobre el caso
            </h4>
            <p style="color:#7f8c8d; font-size:12px; margin-top:0;">
                Son del mismo tema u organismo que un caso, pero la IA no encontró evidencia
                de que la norma derogue, modifique, cree o reglamente el objetivo del caso.
                Revisalas por las dudas.
            </p>
        """
        for r in revisar_ia:
            cuerpo += f"""
            <div style="margin:8px 0 8px 10px; font-size:12px; color:#5d6d7e;">
                <b>{r['ID']}</b> — Acción: {r['ACCION']}<br>
                {_html.escape(r['TITULO'])}<br>
                🤖 {_html.escape(r.get('IA_RAZON', ''))}
                — <a href='{r['URL']}' style="font-size:11px;">ver norma</a>
            </div>
            """
        cuerpo += "</div>"

    # Candidatas que la IA descartó (se muestran para poder auditar la IA).
    if descartadas_ia:
        cuerpo += f"""
        <div style="background-color: #f8f9f9; border: 1px solid #d5dbdb;
                    padding: 12px 15px; border-radius: 6px; margin: 15px 0;">
            <h4 style="color: #7f8c8d; margin: 0 0 8px 0;">
                🤖 {len(descartadas_ia)} candidata(s) revisada(s) y descartada(s) por la IA
            </h4>
            <p style="color: #95a5a6; font-size: 12px; margin-top: 0;">
                Coincidieron por palabras clave pero la IA las consideró no relevantes.
                Listadas por si querés verificar.
            </p>
        """
        for d in descartadas_ia:
            cuerpo += f"""
            <div style="margin: 6px 0 6px 10px; font-size: 12px; color: #7f8c8d;">
                <b>{d['ID']}</b> — {_html.escape(d['TITULO'])}<br>
                🤖 {_html.escape(d.get('IA_RAZON', ''))}
                — <a href='{d['URL']}' style="font-size: 11px;">ver norma</a>
            </div>
            """
        cuerpo += "</div>"

    # Listado del boletín
    if listado_html:
        cuerpo += listado_html

    # Footer
    cuerpo += f"""
        <hr style="border: 1px solid #ecf0f1; margin-top: 25px;">
        <p style="color: #95a5a6; font-size: 12px;">
            Se filtraron {normas_ignoradas} resoluciones de personal (ruido administrativo).
            <br>Generado automáticamente por Radar Desregulación.
        </p>
    </div>
    """
    return cuerpo


# ═══════════════════════════════════════════════════════════════════════════════
# MÓDULO 5: ENVÍO DE EMAIL (soporta múltiples destinatarios)
# ═══════════════════════════════════════════════════════════════════════════════

def enviar_html(asunto: str, cuerpo_html: str) -> bool:
    """Envía un email HTML por SMTP de Gmail. Devuelve True si se envió.
    Requiere EMAIL_ORIGEN (cuenta Gmail) y PASSWORD_APP (contraseña de aplicación)."""
    destinatarios = parsear_destinatarios(EMAIL_DESTINO)
    if not all([EMAIL_ORIGEN, PASSWORD_APP]) or not destinatarios:
        print("❌ Faltan credenciales de email (EMAIL_ORIGEN/PASSWORD_APP) o destinatarios.")
        return False

    msg = MIMEMultipart()
    msg['From'] = EMAIL_ORIGEN
    msg['To'] = ', '.join(destinatarios)
    msg['Subject'] = asunto
    msg.attach(MIMEText(cuerpo_html, 'html'))

    try:
        server = smtplib.SMTP(SMTP_HOST, SMTP_PORT)
        server.starttls()
        server.login(EMAIL_ORIGEN, PASSWORD_APP)
        server.sendmail(EMAIL_ORIGEN, destinatarios, msg.as_string())
        server.quit()
        print(f"✅ Email enviado a {len(destinatarios)} destinatario(s).")
        return True
    except Exception as e:
        print(f"❌ Error al enviar email: {e}")
        return False


def enviar_alerta_error(titulo_error: str, detalle: str):
    """Envía un email de ALERTA cuando el radar no puede operar con normalidad.

    El objetivo es 'fallar ruidoso': si algo está mal (base vacía, BORA caído),
    el equipo debe enterarse, en lugar de recibir un 'sin novedades' que oculta
    el problema. Si no hay credenciales, al menos queda registrado en el log.
    """
    fecha_hoy = date.today().strftime('%d/%m/%Y')
    cuerpo_html = f"""
    <div style="font-family: 'Segoe UI', Arial, sans-serif; max-width: 700px; margin: 0 auto;">
        <div style="background-color: #fdf2f2; border: 2px solid #c0392b;
                    padding: 18px; border-radius: 6px;">
            <h2 style="color: #c0392b; margin-top: 0;">🚨 Radar Desregulación — ALERTA</h2>
            <p style="font-size: 14px;"><b>{titulo_error}</b></p>
            <p style="font-size: 13px; color: #2c3e50;">{detalle}</p>
            <p style="font-size: 12px; color: #7f8c8d; margin-top: 15px;">
                Fecha: {fecha_hoy}. El radar se detuvo deliberadamente: este aviso
                significa que NO se hizo el escaneo normal y conviene revisarlo.
            </p>
        </div>
    </div>
    """
    if not enviar_html(f"🚨 RADAR: ERROR — {titulo_error} ({fecha_hoy})", cuerpo_html):
        print(f"🚨 ALERTA (no se pudo enviar por email): {titulo_error} — {detalle}")


def enviar_aviso(titulo: str, detalle: str):
    """Envía un email INFORMATIVO (no de error) cuando el radar corrió pero no pudo
    llegar a un resultado concluyente hoy (BORA inaccesible, día sin novedades, etc.).
    No es una falla del sistema: solo avisa que conviene una revisión manual."""
    fecha_hoy = date.today().strftime('%d/%m/%Y')
    cuerpo_html = f"""
    <div style="font-family: 'Segoe UI', Arial, sans-serif; max-width: 700px; margin: 0 auto;">
        <div style="background-color: #eef5fb; border: 1px solid #2980b9;
                    padding: 18px; border-radius: 6px;">
            <h2 style="color: #2471a3; margin-top: 0;">ℹ️ Radar Desregulación — {fecha_hoy}</h2>
            <p style="font-size: 14px;"><b>{titulo}</b></p>
            <p style="font-size: 13px; color: #2c3e50;">{detalle}</p>
            <p style="font-size: 13px; color: #2c3e50; margin-top: 12px;">
                👉 Se recomienda una <b>revisión manual</b> del Boletín de hoy:
                <a href="{URL_PRIMERA_SECCION}">ver Primera Sección en el BORA</a>.
            </p>
        </div>
    </div>
    """
    if not enviar_html(f"ℹ️ RADAR: revisión manual sugerida ({fecha_hoy})", cuerpo_html):
        print(f"ℹ️ AVISO (no se pudo enviar por email): {titulo} — {detalle}")


def enviar_email(alertas, normas_ignoradas, listado_html="", descartadas_ia=None,
                 fuente_usada=None, revisar_ia=None):
    fecha_hoy = date.today().strftime('%d/%m/%Y')

    if alertas:
        asunto = f"🔴 RADAR: {len(alertas)} coincidencia(s) en el BORA ({fecha_hoy})"
    elif revisar_ia:
        asunto = f"🔶 RADAR: {len(revisar_ia)} para revisar en el BORA ({fecha_hoy})"
    elif listado_html:
        asunto = f"📋 Resumen del Boletín Oficial ({fecha_hoy})"
    else:
        asunto = f"✅ RADAR: Sin novedades ({fecha_hoy})"

    cuerpo_html = construir_email_completo(alertas, normas_ignoradas, listado_html,
                                          descartadas_ia, fuente_usada, revisar_ia)
    enviar_html(asunto, cuerpo_html)


# ═══════════════════════════════════════════════════════════════════════════════
# EJECUCIÓN PRINCIPAL
# ═══════════════════════════════════════════════════════════════════════════════

def ejecutar_radar():
    print("=" * 60)
    print("  RADAR DESREGULACIÓN")
    print("=" * 60)

    df = cargar_archivo_robusto()
    normas, leido_ok, fuente_usada = escanear_boletin()

    # Caso 1: no se pudo ni acceder al BORA (timeout / sitio caído). NO es una falla
    # del sistema: se manda un aviso informativo y se termina limpio (sin error rojo).
    if not leido_ok:
        if not ULTIMO_INTENTO:
            # No es el último horario: no avisar ni marcar el día, para reintentar.
            salida = os.environ.get('GITHUB_OUTPUT')
            if salida:
                with open(salida, 'a', encoding='utf-8') as f:
                    f.write("reintentar=si\n")
            print("ℹ️ BORA inaccesible. No es el último intento del día: sin aviso y "
                  "sin marcar el envío; el próximo horario vuelve a probar.")
            return
        enviar_aviso(
            "No se pudo acceder al Boletín Oficial hoy",
            "El radar intentó leer la Primera Sección del BORA pero no obtuvo respuesta "
            "(timeout o sitio caído). Suele ser un problema transitorio de red. No se "
            "pudo verificar el boletín de hoy.")
        print("ℹ️ BORA inaccesible: se envió aviso de revisión manual.")
        return

    # Caso 2: se accedió pero con muy pocas normas (día no hábil / sin edición, o un
    # posible cambio en el sitio). Aviso informativo, sin cortar con error.
    if len(normas) < MINIMO_NORMAS_ESPERADAS:
        enviar_aviso(
            "El Boletín de hoy trae muy pocas o ninguna norma",
            f"Se accedió al BORA correctamente, pero solo se encontraron {len(normas)} "
            f"norma(s) en la Primera Sección. Puede ser un día no hábil o sin edición. "
            f"Si esperabas que hubiera boletín, podría indicar un cambio en el sitio.")
        print(f"ℹ️ Solo {len(normas)} norma(s): se envió aviso de revisión manual.")
        return

    print(f"\n🔎 Cruzando {len(df)} casos contra {len(normas)} normas...")
    alertas, normas_ignoradas = cruzar_con_base(normas, df)

    print(f"\n📊 Coincidencias por keywords: {len(alertas)} | {normas_ignoradas} de RRHH filtradas.")

    # --- FASE 4: confirmación con IA (Claude / Gemini) ---
    # El filtro de keywords ya preseleccionó candidatas; la IA descarta las que
    # solo comparten vocabulario. Apagada por defecto (USAR_IA).
    descartadas_ia = []
    revisar_ia = []
    if USAR_IA and alertas:
        print(f"\n🤖 Confirmando {len(alertas)} candidata(s) con IA ({IA_PROVEEDOR}: {IA_MODELO})...")
        alertas, revisar_ia, descartadas_ia = confirmar_alertas_con_ia(alertas)
        print(f"📊 Tras IA: {len(alertas)} firmes, {len(revisar_ia)} para revisar, "
              f"{len(descartadas_ia)} descartadas.")

    # Salvaguarda: un número anómalo de coincidencias sugiere una regresión.
    if len(alertas) > MAX_ALERTAS_RAZONABLE:
        msg = (f"El radar generó {len(alertas)} coincidencias en un día, muy por encima "
               f"de lo normal ({MAX_ALERTAS_RAZONABLE}). Suele indicar keywords demasiado "
               f"genéricas o un cambio que reintrodujo ruido. Conviene revisar antes de "
               f"confiar en el resultado de hoy.")
        print(f"  ⚠️  {msg}")
        enviar_alerta_error("Número anómalo de coincidencias", msg)

    listado_html = ""
    if INCLUIR_LISTADO_BOLETIN:
        listado_html = construir_html_listado(normas)

    enviar_email(alertas, normas_ignoradas, listado_html, descartadas_ia, fuente_usada, revisar_ia)


if __name__ == "__main__":
    ejecutar_radar()
