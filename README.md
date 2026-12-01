# Módulo de artículos v1.0 · ABCon generación 2027

Agrega una sección de artículos a cualquier sitio hecho con `build.py` (skill sitio-ia-construir).
El código vive aquí; los artículos, la configuración y el dominio viven en el repo de cada sitio.

## Cómo se usa en un sitio
1. En el repo del sitio: carpeta `fuente/` (sitio.json, estilo.css, build.py, img/), carpeta `articulos/` (un Word por artículo) y `articulos.json` (categorías, llamada a la acción, índice). Ver `ejemplo-sitio/`.
2. Copiar `ejemplo-sitio/.github/workflows/publicar.yml` al repo del sitio.
3. Cada artículo se escribe en `plantilla-articulo.docx`: tabla de ficha arriba y texto abajo. Solo se publican los que dicen Estado = Publicado.
4. Al subir un Word a `articulos/` en GitHub, Actions revisa la ficha, arma el sitio, genera feed.xml y la versión para LinkedIn, y (si existen los secretos FTP_SERVIDOR, FTP_USUARIO y FTP_CONTRASENA) lo sube al servidor.

## Qué genera
- `/articulos/` (índice), `/articulos/<categoria>/` y `/articulos/<articulo>/`
- En cada artículo: respuesta corta, texto, aviso si es caso ilustrativo, llamada al diagnóstico, página relacionada, autor, artículos relacionados y preguntas frecuentes, con datos estructurados (Article y FAQPage)
- `/articulos/feed.xml` y el sitemap actualizados
- `para-linkedin/<articulo>.txt` con los enlaces y etiquetas UTM

## Revisiones que detienen la publicación
Faltan título, pregunta, respuesta, categoría, tipo, fecha o estado; categoría o tipo no válidos; fecha mal escrita; página relacionada inexistente; dirección repetida; respuesta de más de 400 caracteres.

## Versiones
Cada sitio fija la versión del módulo en su flujo (`ref: v1.0`). Para cambiar de versión se cambia esa línea.
