from docx import Document
from docx.shared import RGBColor

def remove_images(doc):
    # Usuwanie zdjęć (inline shapes)
    for shape in list(doc.inline_shapes):
        if shape.type == 3:  # 3 oznacza obraz
            inline_shape = shape._inline
            inline_shape.getparent().remove(inline_shape)

    # Usuwanie zdjęć w kształtach (floating images)
    for element in doc.element.body:
        if element.tag.endswith('p'):
            for run in element.xpath('.//w:drawing'):
                run.getparent().remove(run)

def remove_colored_text_and_highlighting(doc):
    # Usuwanie kolorowego tekstu i zakreśleń w całym dokumencie
    for paragraph in doc.paragraphs:
        for run in paragraph.runs:
            # Sprawdź, czy tekst ma kolor inny niż czarny
            if run.font.color.rgb is not None and run.font.color.rgb != RGBColor(0, 0, 0):
                run.text = ""  # Usuń tylko kolorowy tekst

            # Usuwanie zakreśleń
            if run.font.highlight_color:
                run.font.highlight_color = None  # Usuń kolor zakreślenia
    # Usuwanie kolorowego tekstu i zakreśleń w całym dokumencie
    for paragraph in doc.paragraphs:
        for run in paragraph.runs:
            # Sprawdź, czy tekst ma kolor inny niż czarny
            if run.font.color.rgb is not None and run.font.color.rgb != RGBColor(0, 0, 0):
                run.text = ""  # Usuń tylko kolorowy tekst

    # Usuwanie zakreśleń (highlighting) i podkreśleń
    for paragraph in doc.paragraphs:
        for run in paragraph.runs:
            if run.font.underline:
                run.font.underline = None  # Usuń podkreślenie
            if run.font.highlight_color:
                run.font.highlight_color = None  # Usuń kolor zakreślenia

    # Usuwanie kolorowego tekstu i zakreśleń w tabelach
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for paragraph in cell.paragraphs:
                    for run in paragraph.runs:
                        # Sprawdź, czy tekst ma kolor inny niż czarny
                        if run.font.color.rgb is not None and run.font.color.rgb != RGBColor(0, 0, 0):
                            run.text = ""  # Usuń tylko kolorowy tekst

                        # Usuwanie zakreśleń
                        if run.font.highlight_color:
                            run.font.highlight_color = None  # Usuń kolor zakreślenia
                            run.font.underline = None  # Usuń podkreślenie

def remove_formatting(doc):
    # Usuwanie formatowania list (punktów i podpunktów)
    for paragraph in doc.paragraphs:
        if paragraph._element.pPr is not None:  # Sprawdź, czy akapit ma formatowanie listy
            pPr = paragraph._element.pPr
            if pPr.numPr is not None:  # Usuń formatowanie listy
                pPr.remove(pPr.numPr)

def main(input_file, output_file):
    doc = Document(input_file)
    remove_images(doc)
    remove_colored_text_and_highlighting(doc)
    remove_formatting(doc)
    doc.save(output_file)

if __name__ == "__main__":
    input_file = "input.docx"  # Nazwa pliku wejściowego
    output_file = "output.docx"  # Nazwa pliku wyjściowego
    main(input_file, output_file)
