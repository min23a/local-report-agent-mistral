import os
import fitz  # PyMuPDF for PDFs
import docx
import openpyxl
import ollama


def extract_text_from_pdf(path):
    doc = fitz.open(path)
    return "\n".join([page.get_text() for page in doc])


def extract_text_from_docx(path):
    doc = docx.Document(path)
    return "\n".join([para.text for para in doc.paragraphs])


def extract_text_from_xlsx(path):
    wb = openpyxl.load_workbook(path)
    all_text = []
    for sheet in wb.worksheets:
        for row in sheet.iter_rows(values_only=True):
            row_text = " | ".join([str(cell) for cell in row if cell])
            all_text.append(row_text)
    return "\n".join(all_text)


def extract_text_from_txt(path):
    with open(path, 'r', encoding='utf-8') as f:
        return f.read()


def extract_text(path):
    ext = os.path.splitext(path)[-1].lower()
    if ext == '.pdf':
        return extract_text_from_pdf(path)
    elif ext == '.docx':
        return extract_text_from_docx(path)
    elif ext == '.xlsx':
        return extract_text_from_xlsx(path)
    elif ext == '.txt':
        return extract_text_from_txt(path)
    else:
        return ""


def summarize_with_ollama(full_text):
    print("Summarizing via local model (Mistral)...")
    response = ollama.chat(
        model="mistral",
        messages=[
            {"role": "system",
             "content": "You are an expert report analyst. Read the following input and produce a concise, well-structured summary report."},
            {"role": "user", "content": full_text}
        ]
    )
    return response['message']['content']


def main():
    folder = input("📁 Enter folder path with reports: ").strip()
    if not os.path.exists(folder):
        print("❌ Folder does not exist.")
        return

    all_text = ""
    for file in os.listdir(folder):
        path = os.path.join(folder, file)
        if os.path.isfile(path):
            print(f"📄 Reading: {file}")
            extracted = extract_text(path)
            if extracted:
                all_text += f"\n\n--- FILE: {file} ---\n{extracted}"

    if not all_text:
        print("❌ No readable content found.")
        return

    summary = summarize_with_ollama(all_text)

    output_path = os.path.join(folder, "summary_report.txt")
    with open(output_path, "w", encoding="utf-8") as f:
        f.write(summary)

    print(f"\n✅ Summary saved to: {output_path}")


if __name__ == "__main__":
    main()
