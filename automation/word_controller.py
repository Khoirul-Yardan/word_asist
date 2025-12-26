import win32com.client

class WordController:
    def __init__(self, visible=True):
        self.word = win32com.client.Dispatch("Word.Application")
        self.word.Visible = visible
        self.doc = self.word.Documents.Add()

    def set_page_setup(self, top=4, bottom=3, left=4, right=3):
        setup = self.doc.PageSetup
        cm_to_points = 28.35

        setup.TopMargin = top * cm_to_points
        setup.BottomMargin = bottom * cm_to_points
        setup.LeftMargin = left * cm_to_points
        setup.RightMargin = right * cm_to_points

    def set_default_font(self, name="Times New Roman", size=12):
        style = self.doc.Styles("Normal")
        style.Font.Name = name
        style.Font.Size = size

    def set_spacing(self, spacing=1.5):
        for p in self.doc.Paragraphs:
            p.LineSpacingRule = 1
            p.LineSpacing = spacing * 12

    def add_heading(self, text, level=1):
        rng = self.doc.Content
        rng.Collapse(0)
        rng.InsertAfter(text + "\n")
        rng.Style = f"Heading {level}"

    def add_paragraph(self, text):
        rng = self.doc.Content
        rng.Collapse(0)
        rng.InsertAfter(text + "\n\n")

    def add_table_of_contents(self):
        toc_range = self.doc.Range(0, 0)
        self.doc.TablesOfContents.Add(
            Range=toc_range,
            UseHeadingStyles=True,
            UpperHeadingLevel=1,
            LowerHeadingLevel=3
        )
        self.add_paragraph("")

    def save(self, path):
        self.doc.SaveAs(path)
