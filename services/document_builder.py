
class DocumentBuilder:
    def __init__(self, word_controller):
        self.word = word_controller

    def create_document(self, title, sections, output_path):
        self.word.set_page_setup()
        self.word.set_default_font()

        # Title
        self.word.add_heading(title, level=1)
        self.word.add_paragraph("")

        # Table of Contents
        self.word.add_heading("DAFTAR ISI", level=1)
        self.word.add_table_of_contents()

        # Sections
        for section in sections:
            self.word.add_heading(section, level=1)
            self.word.add_paragraph("[Tuliskan isi " + section + " di sini]")

        self.word.save(output_path)
