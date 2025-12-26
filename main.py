
from automation.word_controller import WordController
from services.document_builder import DocumentBuilder

def main():
    sections = [
        "BAB I PENDAHULUAN",
        "BAB II PEMBAHASAN",
        "BAB III PENUTUP"
    ]

    word = WordController(visible=True)
    builder = DocumentBuilder(word)

    builder.create_document(
        title="CONTOH LAPORAN OTOMATIS",
        sections=sections,
        output_path="laporan_otomatis.docx"
    )

    print("Dokumen berhasil dibuat.")

if __name__ == "__main__":
    main()
