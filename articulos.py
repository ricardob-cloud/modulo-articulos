#!/usr/bin/env python3
"""Módulo de artículos v1.0 · ABCon (generación 2027).

Lee los artículos en Word (.docx) de la carpeta del sitio, los revisa y los agrega
como páginas al sitio.json antes de correr build.py. Después escribe el feed RSS
y la versión de cada artículo para LinkedIn.

Uso:
  python3 articulos.py preparar <sitio.json> <articulos.json> <carpeta_docx> <sitio_completo.json>
  python3 articulos.py despues  <sitio_completo.json> <articulos.json> <salida/> <para_linkedin/>

Cada Word lleva al inicio una tabla de 2 columnas (Campo | Valor) con la ficha del
artículo y después el texto. Ver plantilla-articulo.docx.
"""
import sys, os, re, json, html, unicodedata, glob
from datetime import date
from xml.sax.saxutils import escape as xesc

try:
    import docx  # python-docx
except ImportError:
    sys.exit("Falta python-docx: pip install python-docx")

VERSION = "1.0"
CAMPOS = {
    "título": "titulo", "titulo": "titulo",
    "pregunta": "pregunta",
    "respuesta corta": "respuesta",
    "categoría": "categoria", "categoria": "categoria",
    "tipo": "tipo",
    "página relacionada": "relacionada", "pagina relacionada": "relacionada",
    "fecha": "fecha", "autor": "autor",
    "enlace de linkedin": "linkedin",
    "estado": "estado",
    "dirección": "slug", "direccion": "slug",
    "descripción": "descripcion", "descripcion": "descripcion",
}
TIPOS = {"caso ilustrativo", "guía", "guia", "opinión", "opinion"}


def slugify(t):
    t = unicodedata.normalize("NFKD", t).encode("ascii", "ignore").decode().lower()
    t = re.sub(r"[^a-z0-9]+", "-", t).strip("-")
    partes = t.split("-")[:8]
    while partes and partes[-1] in {"a", "de", "del", "en", "la", "el", "los", "las", "y", "que", "por", "con", "su"}:
        partes.pop()
    return "-".join(partes)


def esc(t):
    return html.escape(t or "", quote=True)


def runs_html(p):
    out = []
    for r in p.runs:
        t = esc(r.text)
        if not t:
            continue
        if r.bold:
            t = f"<strong>{t}</strong>"
        if r.italic:
            t = f"<em>{t}</em>"
        out.append(t)
    return "".join(out).strip()


def leer_docx(ruta):
    d = docx.Document(ruta)
    if not d.tables:
        raise ValueError("no tiene la tabla de ficha al inicio")
    ficha, faqs = {}, {}
    for row in d.tables[0].rows:
        if len(row.cells) < 2:
            continue
        k = row.cells[0].text.strip().lower().rstrip(":")
        v = row.cells[1].text.strip()
        m = re.match(r"pregunta frecuente (\d+)", k)
        n = re.match(r"respuesta (\d+)", k)
        if m:
            faqs.setdefault(m.group(1), ["", ""])[0] = v
        elif n:
            faqs.setdefault(n.group(1), ["", ""])[1] = v
        elif k in CAMPOS:
            ficha[CAMPOS[k]] = v
    ficha["faqs"] = [faqs[i] for i in sorted(faqs) if faqs[i][0] and faqs[i][1]]
    # cuerpo: párrafos después de la tabla
    bloques, lista = [], None
    for p in d.paragraphs:
        estilo = (p.style.name or "").lower()
        texto = runs_html(p)
        if not texto:
            continue
        if estilo.startswith("heading") or estilo.startswith("título") or estilo.startswith("titulo"):
            if lista:
                bloques.append(("lista", lista)); lista = None
            nivel = re.sub(r"\D", "", estilo) or "2"
            bloques.append(("h3" if nivel >= "3" else "h2", texto))
        elif "list" in estilo or "lista" in estilo:
            lista = (lista or []) + [texto]
        else:
            if lista:
                bloques.append(("lista", lista)); lista = None
            bloques.append(("p", texto))
    if lista:
        bloques.append(("lista", lista))
    ficha["bloques"] = bloques
    return ficha


def secciones_de(bloques, primer_titulo):
    secs, actual = [], {"titulo": primer_titulo, "html": ""}
    for tipo, val in bloques:
        if tipo == "h2":
            if actual["html"]:
                secs.append(actual)
            actual = {"titulo": re.sub(r"<[^>]+>", "", val), "html": ""}
        elif tipo == "h3":
            actual["html"] += f"<h3>{val}</h3>"
        elif tipo == "lista":
            actual["html"] += "<ul>" + "".join(f"<li>{x}</li>" for x in val) + "</ul>"
        else:
            actual["html"] += f"<p>{val}</p>"
    if actual["html"]:
        secs.append(actual)
    return secs


def revisar(a, conf, rutas_sitio, vistos, archivo):
    err = []
    for c in ["titulo", "pregunta", "respuesta", "categoria", "tipo", "fecha", "estado"]:
        if not a.get(c):
            err.append(f"falta «{c}»")
    if a.get("categoria") and slugify(a["categoria"]) not in {slugify(k) for k in conf["categorias"]}:
        err.append(f"categoría «{a['categoria']}» no está en articulos.json")
    if a.get("tipo") and a["tipo"].lower() not in TIPOS:
        err.append(f"tipo «{a['tipo']}» no válido (Caso ilustrativo, Guía u Opinión)")
    if a.get("fecha") and not re.match(r"^\d{4}-\d{2}-\d{2}$", a["fecha"]):
        err.append("fecha debe ser AAAA-MM-DD")
    if a.get("relacionada") and a["relacionada"] not in rutas_sitio:
        err.append(f"página relacionada «{a['relacionada']}» no existe en el sitio")
    if a.get("ruta") in vistos:
        err.append(f"dirección repetida {a['ruta']}")
    if len(a.get("respuesta", "")) > 400:
        err.append("respuesta corta de más de 400 caracteres")
    return [f"{archivo}: {e}" for e in err]


MESES = ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto",
         "septiembre", "octubre", "noviembre", "diciembre"]


def fecha_txt(iso):
    a, m, d = iso.split("-")
    return f"{int(d)} de {MESES[int(m) - 1]} de {a}"


def recortar(t, n):
    t = re.sub(r"\s+", " ", t).strip()
    return t if len(t) <= n else t[: n - 1].rsplit(" ", 1)[0] + "…"


def preparar(sitio_json, conf_json, carpeta, salida_json):
    s = json.load(open(sitio_json, encoding="utf-8"))
    conf = json.load(open(conf_json, encoding="utf-8"))
    rutas_sitio = {p["ruta"] for p in s["paginas"]}
    base = conf.get("ruta_base", "/articulos/").rstrip("/") + "/"
    cats = {slugify(k): (k, v) for k, v in conf["categorias"].items()}
    marca = s["marca"]
    arts, errores, vistos = [], [], set()
    for f in sorted(glob.glob(os.path.join(carpeta, "*.docx"))):
        if os.path.basename(f).startswith(("~$", "plantilla")):
            continue
        try:
            a = leer_docx(f)
        except Exception as e:
            errores.append(f"{os.path.basename(f)}: {e}"); continue
        if (a.get("estado") or "").lower() != "publicado":
            print(f"· {os.path.basename(f)}: borrador, no se publica"); continue
        cat_slug = slugify(a.get("categoria", ""))
        a["slug"] = slugify(a.get("slug") or a.get("titulo", ""))
        a["ruta"] = f"{base}{a['slug']}/"
        e = revisar(a, conf, rutas_sitio, vistos, os.path.basename(f))
        if e:
            errores += e; continue
        vistos.add(a["ruta"])
        a["cat_slug"], a["cat_nombre"] = cat_slug, cats[cat_slug][0]
        a["archivo"] = os.path.basename(f)
        arts.append(a)
    if errores:
        print("ERRORES (no se publica nada hasta corregirlos):")
        for e in errores:
            print("  -", e)
        sys.exit(1)
    arts.sort(key=lambda a: a["fecha"], reverse=True)

    cta = conf["llamada_accion"]
    paginas = []
    for a in arts:
        rel = a.get("relacionada") or cats[a["cat_slug"]][1].get("pagina")
        secs = secciones_de(a["bloques"], a["pregunta"])
        if a["tipo"].lower() == "caso ilustrativo":
            secs.append({"titulo": "Sobre este caso", "html": f"<p>{esc(conf['aviso_caso'])}</p>"})
        txt_cta = cats[a["cat_slug"]][1].get("cta", cta["texto"])
        cta_html = f'<p>{esc(txt_cta)}</p><p><a class="btn" href="{cta["ruta"]}">{esc(cta["boton"])}</a></p>'
        if rel:
            nombre_rel = next((p.get("nombre", p["h1"]) for p in s["paginas"] if p["ruta"] == rel), rel)
            cta_html += f'<p>Para profundizar: <a href="{rel}">{esc(nombre_rel)}</a>.</p>'
        secs.append({"titulo": cta.get("titulo", "¿Por dónde empiezo?"), "html": cta_html})
        otros = [o for o in arts if o["cat_slug"] == a["cat_slug"] and o is not a][:3]
        autor = a.get("autor") or conf.get("autor", "")
        pie = f"<p>Por {esc(autor)}. Publicado el {fecha_txt(a['fecha'])}.</p>" if autor else ""
        if a.get("linkedin"):
            pie += f'<p>También publicado en <a href="{esc(a["linkedin"])}">la newsletter de LinkedIn</a>.</p>'
        if otros:
            pie += "<h3>Más artículos de " + esc(a["cat_nombre"]) + "</h3><ul>" + "".join(
                f'<li><a href="{o["ruta"]}">{esc(o["titulo"])}</a></li>' for o in otros) + "</ul>"
        secs.append({"titulo": "Sobre el autor", "html": pie})
        titulo = recortar(a["titulo"], 60 - len(f" | {marca}")) + f" | {marca}"
        paginas.append({
            "ruta": a["ruta"], "tipo": "articulo", "nombre": recortar(a["titulo"], 60),
            "titulo": titulo,
            "descripcion": recortar(a.get("descripcion") or a["respuesta"], 158),
            "h1": a["titulo"], "respuesta": a["respuesta"],
            "secciones": secs, "faqs": a["faqs"], "actualizado": a["fecha"],
        })

    def lista(items):
        if not items:
            return "<p>Pronto publicaremos artículos en esta sección.</p>"
        return "<ul>" + "".join(
            f'<li><a href="{a["ruta"]}">{esc(a["titulo"])}</a> · {fecha_txt(a["fecha"])}<br>{esc(recortar(a["respuesta"], 180))}</li>'
            for a in items) + "</ul>"

    nav_cats = " · ".join(f'<a href="{base}{k}/">{esc(v[0])}</a>' for k, v in cats.items()
                          if any(a["cat_slug"] == k for a in arts))
    secs_idx = []
    if nav_cats:
        secs_idx.append({"titulo": "Temas", "html": f"<p>{nav_cats}</p>"})
    secs_idx.append({"titulo": "Artículos recientes", "html": lista(arts)})
    if conf.get("enlaces_extra"):
        secs_idx.append({"titulo": conf.get("titulo_extra", "Guías"), "html": "<ul>" + "".join(
            f'<li><a href="{x["ruta"]}">{esc(x["texto"])}</a></li>' for x in conf["enlaces_extra"]) + "</ul>"})
    idx = conf["indice"]
    paginas.append({"ruta": base, "tipo": "metodo", "nombre": idx["nombre"], "titulo": idx["titulo"],
                    "descripcion": idx["descripcion"], "h1": idx["h1"], "respuesta": idx["respuesta"],
                    "secciones": secs_idx})
    for k, (nombre, v) in cats.items():
        items = [a for a in arts if a["cat_slug"] == k]
        if not items:
            continue
        paginas.append({"ruta": f"{base}{k}/", "tipo": "metodo", "nombre": f"Artículos de {nombre}",
                        "titulo": recortar(f"Artículos sobre {nombre.lower()}", 60 - len(f" | {marca}")) + f" | {marca}",
                        "descripcion": recortar(v.get("descripcion", f"Artículos y casos de {marca} sobre {nombre.lower()} en la empresa familiar: qué decidir, cuándo y cómo evitar conflictos."), 158),
                        "h1": v.get("h1", f"¿Qué hay que saber sobre {nombre.lower()} en la empresa familiar?"),
                        "respuesta": v.get("respuesta", f"Casos y guías sobre {nombre.lower()} en empresas familiares."),
                        "secciones": [{"titulo": "Artículos", "html": lista(items)}]})

    # reemplazar páginas que el módulo controla y ajustar menú
    controladas = {p["ruta"] for p in paginas}
    s["paginas"] = [p for p in s["paginas"] if p["ruta"] not in controladas] + paginas
    if conf.get("menu"):
        s["menu"] = [m if m["ruta"] != conf["menu"].get("reemplaza") else {"texto": conf["menu"]["texto"], "ruta": base}
                     for m in s["menu"]]
    s["_articulos"] = [{k: a[k] for k in ["ruta", "titulo", "respuesta", "fecha", "cat_nombre", "slug", "archivo"]} | {"bloques": a["bloques"], "pregunta": a["pregunta"]} for a in arts]
    json.dump(s, open(salida_json, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    print(f"Módulo de artículos v{VERSION}: {len(arts)} artículos publicados, {len(paginas)} páginas generadas")


def despues(sitio_completo, conf_json, salida, carpeta_li):
    s = json.load(open(sitio_completo, encoding="utf-8"))
    conf = json.load(open(conf_json, encoding="utf-8"))
    dom = s["dominio"].rstrip("/")
    base = conf.get("ruta_base", "/articulos/").rstrip("/") + "/"
    arts = s.get("_articulos", [])
    items = "".join(
        f"<item><title>{xesc(a['titulo'])}</title><link>{dom}{a['ruta']}</link><guid>{dom}{a['ruta']}</guid>"
        f"<pubDate>{a['fecha']}</pubDate><category>{xesc(a['cat_nombre'])}</category>"
        f"<description>{xesc(a['respuesta'])}</description></item>" for a in arts)
    rss = (f'<?xml version="1.0" encoding="UTF-8"?>\n<rss version="2.0"><channel><title>{xesc(conf["indice"]["nombre"])} · {xesc(s["marca"])}</title>'
           f"<link>{dom}{base}</link><description>{xesc(conf['indice']['descripcion'])}</description><language>es-MX</language>{items}</channel></rss>\n")
    os.makedirs(os.path.join(salida, base.strip("/")), exist_ok=True)
    open(os.path.join(salida, base.strip("/"), "feed.xml"), "w", encoding="utf-8").write(rss)
    os.makedirs(carpeta_li, exist_ok=True)
    cta = conf["llamada_accion"]
    for a in arts:
        utm = f"?utm_source=linkedin&utm_medium=newsletter&utm_campaign={a['slug'][:40]}"
        cuerpo = [a["titulo"], "", a["respuesta"], ""]
        for tipo, val in a["bloques"]:
            limpio = re.sub(r"<[^>]+>", "", val) if isinstance(val, str) else ""
            if tipo == "lista":
                cuerpo += [f"• {re.sub(r'<[^>]+>', '', x)}" for x in val]
            elif tipo in ("h2", "h3"):
                cuerpo += ["", limpio.upper() if tipo == "h2" else limpio, ""]
            else:
                cuerpo.append(limpio)
        cuerpo += ["", "—", f"{cta['texto']} {dom}{cta['ruta']}{utm}",
                   f"Lee este artículo en el sitio: {dom}{a['ruta']}{utm}"]
        open(os.path.join(carpeta_li, a["slug"] + ".txt"), "w", encoding="utf-8").write(html.unescape("\n".join(cuerpo)) + "\n")
    print(f"feed.xml y {len(arts)} versiones para LinkedIn listas")


if __name__ == "__main__":
    if len(sys.argv) < 2:
        sys.exit(__doc__)
    if sys.argv[1] == "preparar":
        preparar(*sys.argv[2:6])
    elif sys.argv[1] == "despues":
        despues(*sys.argv[2:6])
    else:
        sys.exit(__doc__)
