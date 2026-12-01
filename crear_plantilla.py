"""Crea plantilla-articulo.docx (y, con --ejemplo, un artículo de prueba)."""
import sys, docx
from docx.shared import Pt
FICHA = [
 ("Título", "Título del artículo (historia o conflicto concreto)"),
 ("Pregunta", "La pregunta que alguien le haría a Google o a la IA sobre este tema"),
 ("Respuesta corta", "Respuesta directa en 2 o 3 oraciones (máx. 400 caracteres)"),
 ("Categoría", "Sucesión | Protocolo familiar | Consejo de familia | Patrimonio | Conflictos | Institucionalización"),
 ("Tipo", "Caso ilustrativo | Guía | Opinión"),
 ("Página relacionada", "/plan-de-sucesion/ (opcional; si se deja vacío usa la de la categoría)"),
 ("Fecha", "AAAA-MM-DD"),
 ("Autor", "Ricardo Bolaños"),
 ("Enlace de LinkedIn", "Liga de la edición en la newsletter (opcional)"),
 ("Estado", "Borrador | Publicado"),
 ("Dirección", "Opcional: palabras de la dirección; si se deja vacío sale del título"),
 ("Pregunta frecuente 1", ""), ("Respuesta 1", ""),
 ("Pregunta frecuente 2", ""), ("Respuesta 2", ""),
 ("Pregunta frecuente 3", ""), ("Respuesta 3", ""),
]
def hacer(ruta, valores=None, cuerpo=None):
    d = docx.Document()
    st = d.styles["Normal"]; st.font.name = "Arial"; st.font.size = Pt(11)
    t = d.add_table(rows=0, cols=2); t.style = "Table Grid"
    for k, v in FICHA:
        r = t.add_row().cells; r[0].text = k; r[1].text = (valores or {}).get(k, v)
        r[0].paragraphs[0].runs[0].bold = True
    d.add_paragraph("")
    if cuerpo:
        for tipo, txt in cuerpo:
            if tipo == "h2": d.add_heading(txt, level=2)
            elif tipo == "li": d.add_paragraph(txt, style="List Bullet")
            else: d.add_paragraph(txt)
    else:
        d.add_paragraph("Escribe aquí el texto del artículo. Usa «Título 2» (Heading 2) para los subtítulos y viñetas para las listas. Todo lo que esté debajo de la tabla es el cuerpo del artículo.")
    d.save(ruta)
if __name__ == "__main__":
    hacer("plantilla-articulo.docx")
    print("ok")
