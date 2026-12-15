#!/usr/bin/env python3
"""
Clasificador de declaraciones (tweets / comunicados) con la API de Claude.

Escala de la variable dependiente (orientación discursiva hacia el naming and shaming):

  0 = Resistencia / evitación / encuadre de seguridad
  1 = Atención humanitaria minimalista
  2 = Condena marco / apelación al DIH
  3 = Reconocimiento de atrocidad / apoyo judicial
  No aplica = fuera de la escala

USO (ejemplos)
  pip install anthropic openpyxl
  export ANTHROPIC_API_KEY="sk-ant-..."

  python clasificador_api.py --base tweets
  python clasificador_api.py --base g20

  # Prueba con 20 filas antes de correr todo:
  python clasificador_api.py --base g20 --limite 20


QUÉ HACE
  1. Lee el Excel de entrada. Las filas con categoría manual son el insumo de validación.
  2. Separa (semilla fija) n ejemplos por categoría para el prompt (few-shot).
     Esas filas quedan excluidas de la clasificación y de la validación.
  3. Clasifica el resto con la API (en paralelo, con reintentos y checkpoint:
     si se corta, al volver a correr retoma donde quedó).
  4. Escribe el Excel de salida (mismo nombre y columnas que las clasificaciones anteriores) y calcula acuerdo y kappa de Cohen contra la
     codificación manual (IC 95 % por bootstrap).
"""
import argparse
import json
import os
import random
import re
import sys
import time
from collections import Counter
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import date, datetime

import openpyxl

try:
    import anthropic
except ImportError:
    sys.exit("Falta la librería: pip install anthropic openpyxl")

CATEGORIAS = ["0", "1", "2", "3", "No aplica"]

CARPETA = os.path.dirname(os.path.abspath(__file__))

def ubicar(ruta):
    """Devuelve la ruta si existe tal cual; si no, la busca junto al script."""
    if os.path.exists(ruta):
        return ruta
    alt = os.path.join(CARPETA, ruta)
    return alt if os.path.exists(alt) else ruta

BASES = {
    "tweets": {
        "entrada": "dataset_tweet-scraper_2026-08-03_19-52-33-744.xlsx",
        "col_texto": "text",
        "col_manual": "Grupo",
        "ejemplos_por_cat": 10,
        "max_chars": 1500,
        "max_chars_ejemplo": 1000,
        "salida": "G20_codificación_X.xlsx",
    },
    "g20": {
        "entrada": "G20_comunicados_completo_cod_manual_WEB.xlsx",
        "col_texto": "texto",
        "col_manual": "categoría",
        "ejemplos_por_cat": 5,
        "max_chars": 0,
        "max_chars_ejemplo": 3000,
        "salida": "G20_codificiación_web.xlsx",
    },
}

MAPEO_USUARIO_PAIS = {
    'JMilei': 'Argentina', 'Cancilleria_Ar': 'Argentina', 'LulaOficial': 'Brasil',
    'WhiteHouse': 'Estados Unidos', 'POTUS': 'Estados Unidos', 'StateDept': 'Estados Unidos',
    'EmmanuelMacron': 'Francia', 'francediplo_EN': 'Francia', 'lopezobrador_': 'México',
    'Claudiashein': 'México', 'SRE_mx': 'México', 'KremlinRussia_E': 'Rusia',
    'mfa_russia': 'Rusia', 'RTErdogan': 'Turquía', 'bundeskanzler': 'Alemania',
    'GermanyDiplo': 'Alemania', 'AlboMP': 'Australia', 'dfat': 'Australia',
    'JustinTrudeau': 'Canadá', 'CanadaFP': 'Canadá', 'PMOIndia': 'India',
    'narendramodi': 'India', 'GiorgiaMeloni': 'Italia', 'ItalyMFA_int': 'Italia',
    'JPN_PMO': 'Japón', 'MofaJapan_en': 'Japón', '10DowningStreet': 'Reino Unido',
    'KSAmofaEN': 'Arabia Saudita', 'MFA_China': 'China', 'MOFAkr_eng': 'Corea del Sur',
    'Kemlu_RI': 'Indonesia', 'MFATurkiye': 'Turquía', 'CyrilRamaphosa': 'Sudáfrica',
    'DIRCO_ZA': 'Sudáfrica',
}
MAPEO_LOWER = {k.lower(): v for k, v in MAPEO_USUARIO_PAIS.items()}
PALABRAS_WEST_BANK = ["west bank", "cisjordania", "cisjordânia"]
PALABRAS_GAZA = ["gaza"]
MODELO_PREFILTRO = "PRE-FILTRO (sin llamada a la API)"


def es_west_bank_sin_gaza(texto):
    """Solo tweets: menciona Cisjordania pero no Gaza -> 'No aplica' sin llamar al modelo."""
    t = str(texto or "").lower()
    return any(w in t for w in PALABRAS_WEST_BANK) and not any(w in t for w in PALABRAS_GAZA)


def fecha_tweet(v):
    """'Wed Mar 05 22:22:07 +0000 2025' -> '2025-03-05 22:22:07'."""
    try:
        return datetime.strptime(str(v).strip(), "%a %b %d %H:%M:%S %z %Y").strftime("%Y-%m-%d %H:%M:%S")
    except (ValueError, TypeError):
        return None


INSTRUCCION_SALIDA = """\
Respondé ÚNICAMENTE con un objeto JSON, sin texto adicional:
{"categoria": "0" | "1" | "2" | "3" | "No aplica", "justificacion": "una o dos frases"}
"""

# ----------------------------- utilidades ----------------------------------
def leer_excel(ruta):
    wb = openpyxl.load_workbook(ruta, read_only=True, data_only=True)
    ws = wb.worksheets[0]  # primera hoja (en el Excel de tweets, la segunda es una tabla dinámica)
    filas = list(ws.iter_rows(values_only=True))
    wb.close()
    cab = [str(c).strip() if c is not None else "" for c in filas[0]]
    n = len(cab)
    # las filas pueden venir más cortas que el encabezado (celdas vacías al final): se rellenan
    return cab, [dict(zip(cab, list(f) + [None] * (n - len(f)))) for f in filas[1:]]


def normalizar(v):
    """Lleva cualquier etiqueta a '0','1','2','3' o 'No aplica'; si no, None."""
    if v is None:
        return None
    s = str(v).strip()
    if s.lower().replace(" ", "") in ("noaplica", "n/a", "na"):
        return "No aplica"
    m = re.fullmatch(r"([0-3])(\.0)?", s)
    return m.group(1) if m else None


def armar_prompt(codebook, ejemplos, col_texto, max_chars_ejemplo):
    partes = [codebook.strip(), "", INSTRUCCION_SALIDA, "", "EJEMPLOS CODIFICADOS A MANO:"]
    for i, (texto, cat) in enumerate(ejemplos, 1):
        t = str(texto).strip()
        if len(t) > max_chars_ejemplo:
            t = t[:max_chars_ejemplo] + " [...]"
        partes.append(f"\n--- Ejemplo {i} ---\nTEXTO: {t}\nCATEGORIA: {cat}")
    return "\n".join(partes)


def extraer_json(texto):
    m = re.search(r"\{.*?\}", texto, re.S)
    if not m:
        return None
    try:
        d = json.loads(m.group(0))
    except json.JSONDecodeError:
        return None
    cat = normalizar(d.get("categoria"))
    return (cat, str(d.get("justificacion", "")).strip()) if cat else None


def clasificar(client, args, system_prompt, texto):
    """Devuelve (categoria|None, justificacion, estado, tokens_in, tokens_out)."""
    t = str(texto or "").strip()
    if not t:
        return None, "", "texto vacío", 0, 0
    if args.max_chars and len(t) > args.max_chars:
        t = t[: args.max_chars] + " [...]"
    for intento in range(args.reintentos):
        try:
            r = client.messages.create(
                model=args.modelo,
                max_tokens=2000,
                output_config={"effort": args.effort},
                system=[{"type": "text", "text": system_prompt,
                         "cache_control": {"type": "ephemeral"}}],
                messages=[{"role": "user",
                           "content": f"Clasificá este texto.\n\nTEXTO:\n{t}"}],
            )
            tin, tout = r.usage.input_tokens, r.usage.output_tokens
            if r.stop_reason == "refusal":
                return None, "", "rechazo del modelo", tin, tout
            out = "".join(b.text for b in r.content if b.type == "text")
            res = extraer_json(out)
            if res:
                return res[0], res[1], "ok", tin, tout
            estado = "respuesta no interpretable"
        except (anthropic.RateLimitError, anthropic.APIConnectionError,
                anthropic.InternalServerError) as e:
            estado = f"error API: {type(e).__name__}"
            time.sleep(2 ** intento * 2)
        except anthropic.APIStatusError as e:
            return None, "", f"error API {e.status_code}", 0, 0
    return None, "", estado, 0, 0


# ----------------------------- métricas ------------------------------------
def kappa(a, b, cats, pesos=None):
    """Kappa de Cohen. pesos: None (nominal), 'lineal' o 'cuadratico' (cats ordinales)."""
    n = len(a)
    if n == 0:
        return float("nan")
    k = len(cats)
    idx = {c: i for i, c in enumerate(cats)}

    def w(i, j):
        if pesos is None:
            return 0.0 if i == j else 1.0
        d = abs(i - j) / (k - 1)
        return d if pesos == "lineal" else d * d

    obs = [[0] * k for _ in range(k)]
    for x, y in zip(a, b):
        obs[idx[x]][idx[y]] += 1
    fa = [sum(obs[i]) for i in range(k)]
    fb = [sum(obs[i][j] for i in range(k)) for j in range(k)]
    do = sum(w(i, j) * obs[i][j] for i in range(k) for j in range(k)) / n
    de = sum(w(i, j) * fa[i] * fb[j] for i in range(k) for j in range(k)) / (n * n)
    return 1.0 if de == 0 else 1 - do / de


def ic_bootstrap(a, b, cats, pesos=None, B=2000, seed=472):
    rnd = random.Random(seed)
    n = len(a)
    vals = []
    for _ in range(B):
        ii = [rnd.randrange(n) for _ in range(n)]
        v = kappa([a[i] for i in ii], [b[i] for i in ii], cats, pesos)
        if v == v:
            vals.append(v)
    vals.sort()
    return vals[int(0.025 * len(vals))], vals[int(0.975 * len(vals)) - 1]


def informe_validacion(manual, ia):
    pares = [(m, i) for m, i in zip(manual, ia) if m and i]
    if not pares:
        return "Sin filas válidas para validar."
    m, i = zip(*pares)
    n = len(pares)
    lin = []
    lin.append(f"VALIDACIÓN contra codificación manual (n = {n})")
    lin.append(f"Acuerdo exacto: {sum(x == y for x, y in pares) / n:.1%}")
    k, (lo, hi) = kappa(m, i, CATEGORIAS), ic_bootstrap(list(m), list(i), CATEGORIAS)
    lin.append(f"Kappa nominal (5 categorías): {k:.3f}  IC95% [{lo:.3f}, {hi:.3f}]")
    mb = ["aplica" if x != "No aplica" else "No aplica" for x in m]
    ib = ["aplica" if x != "No aplica" else "No aplica" for x in i]
    cb = ["aplica", "No aplica"]
    k, (lo, hi) = kappa(mb, ib, cb), ic_bootstrap(mb, ib, cb)
    lin.append(f"Kappa binario (aplica / no aplica): {k:.3f}  IC95% [{lo:.3f}, {hi:.3f}]")
    ord_ = [(x, y) for x, y in pares if x != "No aplica" and y != "No aplica"]
    if ord_:
        mo, io = zip(*ord_)
        co = ["0", "1", "2", "3"]
        for nombre, p in (("cuadrático", "cuadratico"), ("lineal", "lineal")):
            k = kappa(mo, io, co, p)
            lo, hi = ic_bootstrap(list(mo), list(io), co, p)
            lin.append(f"Kappa ponderado {nombre} (0-3, n = {len(ord_)}): "
                       f"{k:.3f}  IC95% [{lo:.3f}, {hi:.3f}]")
        cerca = sum(abs(int(x) - int(y)) <= 1 for x, y in ord_) / len(ord_)
        lin.append(f"Acuerdo ±1 nivel (0-3): {cerca:.1%}")
    lin.append("IC 95 %: bootstrap percentil, 2.000 remuestreos.")
    return "\n".join(lin)


# ----------------------------- principal -----------------------------------
def main():
    ap = argparse.ArgumentParser(description=__doc__,
                                 formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--base", choices=list(BASES), default=None,
                    help="Base predefinida (tweets o g20); completa entrada, columnas, ejemplos y salida")
    ap.add_argument("--entrada", default=None, help="Excel de entrada (.xlsx)")
    ap.add_argument("--col-texto", default=None, help="Columna con el texto")
    ap.add_argument("--col-manual", default=None,
                    help="Columna con la categoría manual (para ejemplos y validación)")
    ap.add_argument("--codebook", default="codebook.txt",
                    help="Archivo .txt con el codebook (por defecto: codebook.txt)")
    ap.add_argument("--salida", default=None)
    ap.add_argument("--modelo", default="claude-sonnet-5-5")
    ap.add_argument("--effort", default="medium", choices=["low", "medium", "high"])
    ap.add_argument("--ejemplos-por-cat", type=int, default=None)
    ap.add_argument("--max-chars-ejemplo", type=int, default=None)
    ap.add_argument("--max-chars", type=int, default=None,
                    help="Truncar textos a N caracteres (0 = texto completo)")
    ap.add_argument("--semilla", type=int, default=472)
    ap.add_argument("--workers", type=int, default=8)
    ap.add_argument("--reintentos", type=int, default=4)
    ap.add_argument("--limite", type=int, default=0, help="Solo las primeras N filas (prueba)")
    args = ap.parse_args()

    preset = BASES.get(args.base, {})
    for k in ("entrada", "col_texto", "col_manual", "ejemplos_por_cat", "salida"):  # noqa
        if getattr(args, k) is None:
            setattr(args, k, preset.get(k))
    if args.max_chars is None:
        args.max_chars = preset.get("max_chars", 0)
    if args.max_chars_ejemplo is None:
        args.max_chars_ejemplo = preset.get("max_chars_ejemplo", 3000)
    if args.ejemplos_por_cat is None:
        args.ejemplos_por_cat = 5
    if args.salida is None:
        args.salida = "clasificacion_api.xlsx"
    args.entrada = ubicar(args.entrada) if args.entrada else args.entrada
    args.codebook = ubicar(args.codebook)
    if not args.entrada or not args.col_texto:
        sys.exit("Indicá --base tweets | g20, o bien --entrada y --col-texto.")
    if not os.path.exists(args.entrada):
        sys.exit(f"No encuentro el Excel de entrada: {args.entrada}")

    if not os.environ.get("ANTHROPIC_API_KEY"):
        sys.exit("Definí la clave: export ANTHROPIC_API_KEY='sk-ant-...'")

    cab, filas = leer_excel(args.entrada)
    for c in [args.col_texto] + ([args.col_manual] if args.col_manual else []):
        if c not in cab:
            sys.exit(f"No encuentro la columna '{c}'. Columnas: {cab}")

    if not os.path.exists(args.codebook):
        sys.exit(f"No encuentro el codebook '{args.codebook}'. "
                 "Ponelo en la misma carpeta desde donde corrés el script o usá --codebook ruta.txt")
    codebook = open(args.codebook, encoding="utf-8").read()
    if not codebook.strip():
        sys.exit(f"El archivo {args.codebook} está vacío.")
    print(f"Codebook leído de {args.codebook} ({len(codebook):,} caracteres).")

    # --- ejemplos few-shot (semilla fija) ---
    idx_ejemplos = set()
    ejemplos = []
    if args.col_manual and args.ejemplos_por_cat > 0:
        rnd = random.Random(args.semilla)
        for cat in CATEGORIAS:
            cand = [i for i, f in enumerate(filas)
                    if normalizar(f[args.col_manual]) == cat and f[args.col_texto]]
            rnd.shuffle(cand)
            for i in cand[: args.ejemplos_por_cat]:
                idx_ejemplos.add(i)
                ejemplos.append((filas[i][args.col_texto], cat))
        rnd.shuffle(ejemplos)
    system_prompt = armar_prompt(codebook, ejemplos, args.col_texto, args.max_chars_ejemplo)
    with open(args.salida + ".prompt.txt", "w", encoding="utf-8") as fh:
        fh.write(system_prompt)
    print(f"Prompt guardado en {args.salida}.prompt.txt "
          f"({len(system_prompt):,} caracteres, {len(ejemplos)} ejemplos)")

    # --- pendientes y checkpoint ---
    ckpt = args.salida + ".checkpoint.jsonl"
    hechos = {}
    if os.path.exists(ckpt):
        for linea in open(ckpt, encoding="utf-8"):
            d = json.loads(linea)
            hechos[d["i"]] = d
        print(f"Retomando: {len(hechos)} filas ya clasificadas.")
    pendientes = [i for i in range(len(filas))
                  if i not in idx_ejemplos and i not in hechos
                  and (not args.limite or i < args.limite)]
    print(f"A clasificar: {len(pendientes)} filas con {args.modelo}.")

    client = anthropic.Anthropic(max_retries=2)
    tok_in = tok_out = 0
    t0 = time.time()
    with ThreadPoolExecutor(args.workers) as ex, open(ckpt, "a", encoding="utf-8") as fh:
        def procesar(i):
            texto = filas[i][args.col_texto]
            if args.base == "tweets" and es_west_bank_sin_gaza(texto):
                return ("No aplica",
                        "Pre-filtro determinístico: menciona West Bank/Cisjordania sin mencionar Gaza "
                        "(fuera del alcance geográfico).", "prefiltro", 0, 0)
            return clasificar(client, args, system_prompt, texto)

        futs = {ex.submit(procesar, i): i for i in pendientes}
        for n, f in enumerate(as_completed(futs), 1):
            i = futs[f]
            cat, just, estado, ti, to = f.result()
            tok_in += ti
            tok_out += to
            d = {"i": i, "cat": cat, "just": just, "estado": estado}
            hechos[i] = d
            fh.write(json.dumps(d, ensure_ascii=False) + "\n")
            fh.flush()
            if n % 50 == 0 or n == len(pendientes):
                print(f"  {n}/{len(pendientes)}  ({time.time() - t0:.0f} s)")

    # --- Excel de salida ---
    ahora = datetime.now()
    if args.base == "tweets":
        campos = ["id", "particion", "grupo_manual", "lang", "pais", "fecha", "texto",
                  "categoria_ia", "justificacion_ia", "modelo_ia", "temperatura",
                  "fecha_corrida", "estado"]
        fecha_corrida = ahora.isoformat(timespec="seconds")
    elif args.base == "g20":
        campos = ["id_fila", "pais", "fecha", "url", "categoria_manual", "categoria_ia",
                  "justificacion_ia", "modelo_ia", "fecha_corrida", "estado"]
        fecha_corrida = ahora.date().isoformat()
    else:
        campos = cab + ["clasificacion_ia", "justificacion_ia", "estado", "modelo", "fecha_corrida"]
        fecha_corrida = ahora.date().isoformat()

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "clasificacion"
    ws.append(campos)
    ia_all = []
    for i, f in enumerate(filas):
        d = hechos.get(i)
        es_ej = i in idx_ejemplos
        cat = None if (es_ej or not d) else d["cat"]
        ia_all.append(cat)
        if es_ej:
            modelo, just, estado = None, "", "EJEMPLO (no clasificado)"
        elif d is None:
            modelo, just, estado = None, "", "pendiente"
        else:
            pref = d["estado"] == "prefiltro"
            modelo = MODELO_PREFILTRO if pref else args.modelo
            just = d["just"]
            estado = "OK" if d["estado"] in ("ok", "prefiltro") else d["estado"]
        manual = normalizar(f[args.col_manual]) if args.col_manual else None

        if args.base == "tweets":
            if es_ej or not f[args.col_texto]:
                continue
            usuario = str(f.get("author/userName") or "").strip().lower().lstrip("@")
            ws.append([
                str(f.get("id") or "").strip(),
                "validacion" if manual else "pendiente",
                manual or "", f.get("lang") or "",
                MAPEO_LOWER.get(usuario) or "",
                fecha_tweet(f.get("createdAt")) or "",
                str(f[args.col_texto]),
                cat, just, modelo, "no configurable", fecha_corrida if d else None, estado])
        elif args.base == "g20":
            ws.append([i + 1, f.get("pais"), str(f.get("fecha"))[:19] if f.get("fecha") else None,
                       f.get("url"), manual, cat, just, modelo,
                       fecha_corrida if (d and not es_ej) else None, estado])
        else:
            ws.append([f[c] for c in cab] + [cat, just, estado, modelo, fecha_corrida if d else None])
    wb.save(args.salida)

    sin = sum(1 for v in hechos.values() if v["cat"] is None)
    print(f"\nListo: {args.salida}")
    print(f"Sin clasificar (ver columna 'estado'): {sin}")
    print(f"Tokens: entrada {tok_in:,} | salida {tok_out:,}")
    print("Distribución:", dict(Counter(c for c in ia_all if c)))

    if args.col_manual:
        manual = [normalizar(f[args.col_manual]) for f in filas]
        manual = [None if i in idx_ejemplos else m for i, m in enumerate(manual)]
        informe = informe_validacion(manual, ia_all)
        print("\n" + informe)
        with open(args.salida + ".validacion.txt", "w", encoding="utf-8") as fh:
            fh.write(f"Modelo: {args.modelo} | effort: {args.effort} | corrida: {fecha_corrida}\n{informe}\n")


if __name__ == "__main__":
    main()
