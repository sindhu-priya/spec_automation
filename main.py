import json
from docx import Document

INPUT_FILE = "input/sample_input.json"
TEMPLATE_FILE = "template/spec_template.docx"
OUTPUT_FILE = "output/generated_spec.docx"


def load_input(path):
    with open(path, "r") as f:
        return json.load(f)


def replace_excipient_name(doc, excipient_name):
    placeholder = "Insert name of excipient"

    # 1️⃣ Replace in body paragraphs
    for paragraph in doc.paragraphs:
        if placeholder in paragraph.text:
            paragraph.text = paragraph.text.replace(placeholder, excipient_name)

    # 2️⃣ Replace in tables
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for paragraph in cell.paragraphs:
                    if placeholder in paragraph.text:
                        paragraph.text = paragraph.text.replace(placeholder, excipient_name)

    # 3️⃣ Replace in headers (just in case)
    for section in doc.sections:
        for paragraph in section.header.paragraphs:
            if placeholder in paragraph.text:
                paragraph.text = paragraph.text.replace(placeholder, excipient_name)



def main():
    data = load_input(INPUT_FILE)

    doc = Document(TEMPLATE_FILE)

    replace_excipient_name(doc, data["excipient_name"])

    doc.save(OUTPUT_FILE)

    print("Specification document generated successfully!")


if __name__ == "__main__":
    main()
