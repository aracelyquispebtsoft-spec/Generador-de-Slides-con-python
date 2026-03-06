import os
import requests
from io import BytesIO
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.enum.shapes import MSO_SHAPE

# 1. Función de Web Scraping para obtener imágenes (API de Wikimedia)
def get_image_url(query):
    # Limpiamos la palabra (ej. "Stand (up)" -> "Stand")
    search_query = query.split('(')[0].strip()
    print(f"Buscando imagen para: {search_query}...")
    url = f"https://en.wikipedia.org/w/api.php?action=query&titles={search_query}&prop=pageimages&format=json&pithumbsize=500"
    try:
        response = requests.get(url, headers={"User-Agent": "Mozilla/5.0"})
        data = response.json()
        pages = data['query']['pages']
        for page_id in pages:
            if 'thumbnail' in pages[page_id]:
                return pages[page_id]['thumbnail']['source']
    except Exception as e:
        print(f"Error al buscar {search_query}: {e}")
    return None

def download_image(url):
    if not url: return None
    try:
        response = requests.get(url, headers={"User-Agent": "Mozilla/5.0"}, timeout=7)
        if response.status_code == 200:
            return BytesIO(response.content)
    except:
        pass
# =========================================================
# 2) DICCIONARIO - Lesson 1 (Book 2)
# =========================================================
vocabulario = {
    # Family & People
    "boy": "niño",
    "girl": "niña",
    "brother": "hermano",
    "sister": "hermana",
    "mother": "madre",
    "father": "padre",
    "parents": "padres",
    "family": "familia",
    "friend": "amigo/a",
    "son": "hijo",
    "daughter": "hija",
    "man": "hombre",
    "woman": "mujer",
    "child / children": "niño / niños",

    # Adjectives - Feelings & States
    "happy": "feliz",
    "sad": "triste",
    "angry": "enojado/a",
    "tired": "cansado/a",
    "sick": "enfermo/a",
    
    # Adjectives - Physical Descriptions & Others
    "old": "viejo/a",
    "young": "joven",
    "tall": "alto/a",
    "short": "bajo/a",
    "hot": "caliente / hace calor",
    "cold": "frío/a",

    # Greetings & Expressions
    "hi": "hola",
    "bye": "adiós",
    "let’s": "vamos a",

    # Titles
    "Mr.": "señor",
    "Mrs.": "señora",
    "Miss": "señorita",
    "Ms.": "señora (formal)"
}

# 3. Configuración de la presentación
prs = Presentation()
blue_bg = RGBColor(35, 75, 120)
gold_color = RGBColor(195, 155, 65)
white_color = RGBColor(255, 255, 255)
slide_layout = prs.slide_layouts[6]

def add_text(slide, text, top, size, color, bold=False, height=1):
    txBox = slide.shapes.add_textbox(Inches(0.5), Inches(top), Inches(9), Inches(height))
    tf = txBox.text_frame
    p = tf.paragraphs[0]
    p.text = text
    p.alignment = PP_ALIGN.CENTER
    p.font.name = 'Georgia'
    p.font.size = Pt(size)
    p.font.color.rgb = color
    p.font.bold = bold

# --- PORTADA ---
slide = prs.slides.add_slide(slide_layout)
slide.background.fill.solid()
slide.background.fill.fore_color.rgb = blue_bg

try:
    slide.shapes.add_picture('logo.png', Inches(8.3), Inches(0.2), width=Inches(1.2))
except:
    pass

add_text(slide, "BOLIVIAN NAVY", 1.2, 44, white_color)
add_text(slide, "Language School", 1.8, 32, white_color)
add_text(slide, "LESSON 1", 3.2, 36, gold_color, bold=True)
add_text(slide, "What's new in Lesson 1?", 4.0, 36, gold_color, bold=True)
add_text(slide, "Book 2 – Vocabulary", 6.0, 40, white_color, bold=True)

line = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(3), Inches(3.8), Inches(4), Inches(0.05))
line.fill.solid()
line.fill.fore_color.rgb = gold_color
line.line.color.rgb = gold_color

# --- SLIDES DE VOCABULARIO ---
for eng_word, esp_word in vocabulario.items():
    slide = prs.slides.add_slide(slide_layout)
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = blue_bg
    
    # Título en inglés
    add_text(slide, eng_word, 0.5, 60, white_color, bold=True)
    
    # Línea separadora
    line = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(2.5), Inches(1.8), Inches(5), Inches(0.05))
    line.fill.solid()
    line.fill.fore_color.rgb = gold_color
    line.line.color.rgb = gold_color
    
    # Lógica de la imagen
    img_url = get_image_url(eng_word)
    img_stream = download_image(img_url)
    
    if img_stream:
        try:
            slide.shapes.add_picture(img_stream, Inches(3), Inches(2.2), width=Inches(4))
        except:
            img_stream = None

    if not img_stream:
        # Si no hay imagen, texto gigante en el centro
        print(f"  -> Aplicando texto gigante para: {eng_word}")
        add_text(slide, eng_word, 3.0, 80, white_color, bold=True, height=2)
    
    # Traducción en español
    add_text(slide, esp_word, 5.8, 55, white_color)

# Guardar
output_filename = 'Lesson1_Book2_Vocabulary.pptx'
prs.save(output_filename)
print(f"\n¡Proceso terminado! Archivo guardado como: {output_filename}")