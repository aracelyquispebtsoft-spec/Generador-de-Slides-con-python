import re
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt

# =========================================================
# 1) CONTENIDO BRUTO (PRESENT PROGRESSIVE QUESTIONS WITH WHAT AND WHERE)
# =========================================================
contenido_bruto = """
Slide 1: Asking present progressive questions with What and Where – Book 2, Lesson 4

Slide 2: Descripción General del Tema
Concept: Esta sección amplía el uso del presente progresivo combinándolo con palabras interrogativas.\n\n• Asking present progressive questions with What: Enseña a preguntar qué acción específica realiza una persona en el momento utilizando "What" y el verbo BE (ej. "What's he doing?"). Se exploran formas completas y contraídas ("What's").\n\n• Asking present progressive questions with Where: Introduce cómo preguntar hacia dónde se dirige alguien o dónde ocurre una acción en curso (ej. "Where's Joe going?", "Where are you studying?"), enfatizando estructura adecuada y contracciones.
Formula: 
Examples: 

Slide 3: Grammar Overview: Asking present progressive questions with What – Book 2, Lesson 4
Concept: Produce oral and written what-questions and answers (in both full and contracted forms) in response to cues. Use present progressive to ask about what is happening now.
Formula: What + am / is / are + [Subject] + [verb+ing]?
Examples: What's he doing? Joe's eating his lunch in the dining hall.

Slide 4: Questions with "What is" and "What's" – Book 2, Lesson 4
Concept: Form what-questions for singular subjects using the full form or the contraction "What's".
Formula: What is / What's + he / she / it + [verb+ing]?
Examples: What's Joe doing? Joe's eating lunch. What's Joe eating? Joe's eating fish and salad. What's Joe drinking? Joe's drinking water.

Slide 5: Questions with "What are" – Book 2, Lesson 4
Concept: Form what-questions for plural subjects or "you" in the present progressive.
Formula: What + are + you / we / they + [verb+ing]?
Examples: What are they drinking? They're drinking milk.

Slide 6: Asking "What doing" questions – Book 2, Lesson 4
Concept: Use the verb "doing" to ask general questions about an action in progress.
Formula: What + [BE verb] + [Subject] + doing?
Examples: What is he doing? He's watching television. What are the people on TV doing? They are talking. What are the students learning? They are learning English.

Slide 7: Grammar Overview: Asking present progressive questions with Where – Book 2, Lesson 4
Concept: Produce oral and written where-questions (in both full and contracted forms) in response to cues. Use present progressive to ask about what is happening now.
Formula: Where + am / is / are + [Subject] + [verb+ing]?
Examples: Where's Joe going? He's going to his classroom.

Slide 8: Questions with "Where's" – Book 2, Lesson 4
Concept: Form where-questions for singular subjects using the contraction "Where's".
Formula: Where's + he / she / it + [verb+ing]?
Examples: Where's Andy going? He's going to the hospital. Where's Linda reading her book? She's reading in the library. Where's Tom doing homework? He's doing his homework in the library.

Slide 9: Questions with "Where are" – Book 2, Lesson 4
Concept: Form where-questions for plural subjects or "you" using "are".
Formula: Where + are + you / we / they / [plural noun] + [verb+ing]?
Examples: Where are you going? I'm going to the dispensary. Where are you and Mary going? We're going to a movie. Where are Joe and Tom going? They're going to the snack bar.

Slide 10: Asking about eating locations – Book 2, Lesson 4
Concept: Ask where someone is eating breakfast, lunch, or dinner.
Formula: Where + [BE verb] + [Subject] + eating [meal]?
Examples: Where's Bill eating breakfast? He's eating breakfast in the mess hall. Where are they eating dinner? They're eating dinner in the dining hall.

Slide 11: Changing statements to Where questions – Book 2, Lesson 4
Concept: Read a statement about an action in progress and write a question with Where.
Formula: [Subject] is / are [verb+ing]... -> Where is / are [Subject] [verb+ing]?
Examples: Jennifer is standing at the board. -> Where is Jennifer standing? Jim and Jill are doing homework in the library. -> Where are Jim and Jill doing their homework? George and I are sitting in the classroom. -> Where are you and George sitting?
"""

# =========================================================
# 2) PARSER ROBUSTO
# =========================================================
def extract_book_lesson(text: str):
    m = re.search(r'Book\s*(\d+)\s*,\s*Lesson\s*(\d+)', text, re.IGNORECASE)
    if not m:
        return None, None
    return m.group(1), m.group(2)

def clean_grammar_name_from_slide1(title: str):
    t = re.split(r'\s*\u2013\s*Book\s*\d+\s*,\s*Lesson\s*\d+\s*', title, flags=re.IGNORECASE)[0].strip()
    return t if t else "Grammar"

def clean_title(title: str):
    return re.split(r'\s*\u2013\s*Book\s*\d+\s*,\s*Lesson\s*\d+\s*', title, flags=re.IGNORECASE)[0].strip()

def split_examples(examples_raw: str):
    examples_raw = (examples_raw or "").strip()
    if not examples_raw:
        return []

    lines = [ln.strip() for ln in examples_raw.split("\n") if ln.strip()]
    if len(lines) > 1:
        return lines

    text = lines[0] if lines else examples_raw
    parts = re.split(r'(?<=[.!?])\s+(?=[A-Z0-9"\'])', text)
    parts = [p.strip() for p in parts if p.strip()]
    return parts if parts else [text]

slides_data = []
fragmentos = re.split(r'Slide\s+\d+\s*:\s*', contenido_bruto, flags=re.IGNORECASE)[1:]

for frag in fragmentos:
    frag = frag.strip()

    titulo_match = re.search(r'^(.*?)(?=\s*Concept:|\s*Formula:|\s*Examples:|$)', frag, re.DOTALL | re.IGNORECASE)
    titulo = titulo_match.group(1).strip() if titulo_match else "Title"

    concepto_match = re.search(r'Concept:\s*(.*?)(?=\s*Formula:|\s*Examples:|$)', frag, re.DOTALL | re.IGNORECASE)
    concepto = concepto_match.group(1).strip() if concepto_match else ""

    formula_match = re.search(r'Formula:\s*(.*?)(?=\s*Examples:|$)', frag, re.DOTALL | re.IGNORECASE)
    formula = formula_match.group(1).strip() if formula_match else ""

    ejemplos_match = re.search(r'Examples:\s*(.*)$', frag, re.DOTALL | re.IGNORECASE)
    ejemplos_raw = ejemplos_match.group(1).strip() if ejemplos_match else ""
    ejemplos = split_examples(ejemplos_raw)

    slides_data.append({
        "titulo": titulo,
        "concepto": concepto,
        "formula": formula,
        "ejemplos": ejemplos
    })

book_num, lesson_num = extract_book_lesson(contenido_bruto)
book_num = book_num or "1"
lesson_num = lesson_num or "1"

grammar_name = clean_grammar_name_from_slide1(slides_data[0]["titulo"] if slides_data else "Grammar")
grammar_name_safe = re.sub(r'[^A-Za-z0-9]+', '_', grammar_name).strip('_') or "Grammar"

# =========================================================
# 3) CONFIGURACIÓN DE PLANTILLA Y COLORES
# =========================================================
prs = Presentation()
prs.slide_width = Inches(10)
prs.slide_height = Inches(7.5)

blue_bg = RGBColor(35, 75, 120)
gold_color = RGBColor(195, 155, 65)
white_color = RGBColor(255, 255, 255)
dark_text = RGBColor(20, 40, 70)

slide_layout = prs.slide_layouts[6]

def set_background(slide):
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = blue_bg

def add_gold_line(slide, top_inch):
    line = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE,
        Inches(0.5),
        Inches(top_inch),
        Inches(9),
        Inches(0.05)
    )
    line.fill.solid()
    line.fill.fore_color.rgb = gold_color
    line.line.color.rgb = gold_color

# =========================================================
# 4) DIAPOSITIVA 1: PORTADA INSTITUCIONAL
# =========================================================
slide_portada = prs.slides.add_slide(slide_layout)
set_background(slide_portada)

try:
    slide_portada.shapes.add_picture('logo.png', Inches(8.3), Inches(0.2), width=Inches(1.2))
except:
    pass

tx_inst = slide_portada.shapes.add_textbox(Inches(0.5), Inches(1.0), Inches(9), Inches(1.2))
p_inst = tx_inst.text_frame.paragraphs[0]
p_inst.text = "BOLIVIAN NAVY\nLanguage School"
p_inst.alignment = PP_ALIGN.CENTER
p_inst.font.name = 'Georgia'
p_inst.font.size = Pt(38)
p_inst.font.color.rgb = white_color

add_gold_line(slide_portada, 2.5)

tx_main = slide_portada.shapes.add_textbox(Inches(0.5), Inches(3.2), Inches(9), Inches(3))
tf_main = tx_main.text_frame

p_less = tf_main.paragraphs[0]
p_less.text = f"Book {book_num} \u2013 LESSON {lesson_num}"
p_less.alignment = PP_ALIGN.CENTER
p_less.font.name = 'Georgia'
p_less.font.size = Pt(44)
p_less.font.bold = True
p_less.font.color.rgb = gold_color

p_topic = tf_main.add_paragraph()
p_topic.text = f"Grammar: {grammar_name}"
p_topic.alignment = PP_ALIGN.CENTER
p_topic.font.name = 'Georgia'
p_topic.font.size = Pt(32)
p_topic.font.bold = True
p_topic.font.color.rgb = white_color
p_topic.space_before = Pt(20)

# =========================================================
# 5) DIAPOSITIVAS 2+: CONTENIDO
# =========================================================
for data in slides_data:
    if not data["concepto"] and not data["formula"] and not data["ejemplos"]:
        continue
        
    slide = prs.slides.add_slide(slide_layout)
    set_background(slide)

    # --- TÍTULO ---
    tx_title = slide.shapes.add_textbox(Inches(0.5), Inches(0.2), Inches(9), Inches(0.8))
    p_title = tx_title.text_frame.paragraphs[0]
    p_title.text = clean_title(data["titulo"])
    p_title.alignment = PP_ALIGN.CENTER
    p_title.font.name = 'Georgia'
    p_title.font.size = Pt(28)
    p_title.font.bold = True
    p_title.font.color.rgb = gold_color

    add_gold_line(slide, 1.0)

    # Si NO hay fórmula ni ejemplos (es la diapositiva de Descripción General)
    if not data["formula"] and not data["ejemplos"]:
        box_concepto = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.5), Inches(1.3), Inches(9.0), Inches(5.5)
        )
        box_concepto.fill.solid()
        box_concepto.fill.fore_color.rgb = white_color
        box_concepto.line.color.rgb = gold_color

        tf_concepto = box_concepto.text_frame
        tf_concepto.word_wrap = True
        p_concepto = tf_concepto.paragraphs[0]
        p_concepto.text = data["concepto"]
        p_concepto.font.name = 'Georgia'
        p_concepto.font.size = Pt(22)
        p_concepto.font.color.rgb = dark_text
    
    # Si es una diapositiva normal (Concepto + Fórmula + Ejemplos)
    else:
        # --- CAJA 1: CONCEPTO ---
        box_concepto = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.5), Inches(1.2), Inches(9.0), Inches(1.3)
        )
        box_concepto.fill.solid()
        box_concepto.fill.fore_color.rgb = white_color
        box_concepto.line.color.rgb = gold_color

        tf_concepto = box_concepto.text_frame
        tf_concepto.word_wrap = True
        p_concepto = tf_concepto.paragraphs[0]
        p_concepto.text = "Concept: " + (data["concepto"] or "")
        p_concepto.font.name = 'Georgia'
        p_concepto.font.size = Pt(18)
        p_concepto.font.color.rgb = dark_text

        # --- CAJA 2: FÓRMULA ---
        box_formula = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.5), Inches(2.7), Inches(9.0), Inches(0.8)
        )
        box_formula.fill.solid()
        box_formula.fill.fore_color.rgb = gold_color
        box_formula.line.color.rgb = white_color

        tf_formula = box_formula.text_frame
        tf_formula.word_wrap = True
        p_formula = tf_formula.paragraphs[0]
        p_formula.text = "Formula: " + (data["formula"] or "")
        p_formula.font.name = 'Georgia'
        p_formula.font.size = Pt(18)
        p_formula.font.bold = True
        p_formula.font.color.rgb = dark_text

        # --- ZONA 3: EJEMPLOS ---
        tx_ejemplos_titulo = slide.shapes.add_textbox(Inches(0.4), Inches(3.7), Inches(9), Inches(0.4))
        p_ej_tit = tx_ejemplos_titulo.text_frame.paragraphs[0]
        p_ej_tit.text = "Examples:"
        p_ej_tit.font.name = 'Georgia'
        p_ej_tit.font.size = Pt(22)
        p_ej_tit.font.bold = True
        p_ej_tit.font.color.rgb = gold_color

        tx_ejemplos = slide.shapes.add_textbox(Inches(0.7), Inches(4.1), Inches(8.8), Inches(3.2))
        tf_ejemplos = tx_ejemplos.text_frame
        tf_ejemplos.word_wrap = True

        for idx, ejemplo in enumerate(data["ejemplos"]):
            p = tf_ejemplos.add_paragraph() if idx > 0 else tf_ejemplos.paragraphs[0]
            p.text = "- " + ejemplo
            p.font.name = 'Georgia'
            p.font.size = Pt(18)
            p.font.color.rgb = white_color
            p.space_after = Pt(6)

# =========================================================
# 6) GUARDAR PRESENTACIÓN
# =========================================================
output_filename = f"Lesson{lesson_num}_Book{book_num}_{grammar_name_safe}.pptx"
prs.save(output_filename)
print(f"¡Listo! Presentación guardada como: {output_filename}")