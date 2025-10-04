from docx import Document
from docx.shared import Pt, Length, RGBColor
from docx.enum.text import WD_PARAGRAPH_ALIGNMENT


class RunData:
    def __init__(self, runtext, bold, italic, underline, superscript, subscript, font_name, font_size, color):
        self.runtext = runtext
        self.bold = bold
        self.italic = italic
        self.underline = underline
        self.superscript = superscript
        self.subscript = subscript
        self.font_name = font_name
        self.font_size = font_size
        self.color = color

    @property
    def runlen(self):
        return len(self.runtext)

    def __repr__(self):
        return f"RunData({self.runtext!r}({self.runtext.runlen}), bold={self.bold}, ital={self.italic}, font={self.font_name}, fsz={self.font_size}, col={self.color})"


class ParagraphFormatData:
    def __init__(self, alignment, left_indent, right_indent, first_line_indent, line_spacing, space_before, space_after):
        self.alignment = alignment
        self.left_indent = left_indent
        self.right_indent = right_indent
        self.first_line_indent = first_line_indent
        self.line_spacing = line_spacing
        self.space_before = space_before
        self.space_after = space_after

    def __repr__(self):
        return f"ParagraphFormatData(align={self.alignment}, leftInd={self.left_indent}, rightInd={self.right_indent}, firstInd={self.first_line_indent}, lineSpc={self.line_spacing}, spcBef={self.space_before}, spcAft={self.space_after})"


class ParagraphData:
    def __init__(self, paratext, style_name, paragraph_format, runs):
        self.paratext = paratext
        self.style_name = style_name
        self.paragraph_format = paragraph_format
        self.runs = runs

    def __repr__(self):
        return f"ParagraphData({self.paratext!r}, style={self.style_name}, runs={len(self.runs)})"

class DocxReader:
    ALIGN_MAP = {
        WD_PARAGRAPH_ALIGNMENT.LEFT: "left",
        WD_PARAGRAPH_ALIGNMENT.CENTER: "center",
        WD_PARAGRAPH_ALIGNMENT.RIGHT: "right",
        WD_PARAGRAPH_ALIGNMENT.JUSTIFY: "justify",
        WD_PARAGRAPH_ALIGNMENT.DISTRIBUTE: "distribute",
        WD_PARAGRAPH_ALIGNMENT.JUSTIFY_MED: "justify_med",
        WD_PARAGRAPH_ALIGNMENT.JUSTIFY_HI: "justify_hi",
        WD_PARAGRAPH_ALIGNMENT.JUSTIFY_LOW: "justify_low",
        None: "left"
    }

    def __init__(self, filepath):
        self.doc = Document(filepath)


    @staticmethod
    def length_to_pt(length, default=None):
        if length is None:
            return default
        if isinstance(length, Length):
            return length.pt
        return float(length)


    @staticmethod
    def resolve_style_font(style):
        font = {}
        while style is not None:
            if hasattr(style, "font"):
                sfont = style.font
                if font.get("bold") is None: font["bold"] = sfont.bold
                if font.get("italic") is None: font["italic"] = sfont.italic
                if font.get("underline") is None: font["underline"] = sfont.underline
                if font.get("superscript") is None: font["superscript"] = sfont.superscript
                if font.get("subscript") is None: font["subscript"] = sfont.subscript
                if font.get("name") is None: font["name"] = sfont.name
                if font.get("size") is None: font["size"] = sfont.size
            style = getattr(style, "base_style", None)
        return font


    @staticmethod
    def effective_run_style(run, paragraph=None):
        runfont = RunData(
            bold= run.font.bold,
            italic= run.font.italic,
            underline= run.font.underline,
            superscript= run.font.superscript,
            subscript= run.font.subscript,
            font_name= run.font.name,
            font_size= run.font.size,
            color= None,
            runtext= run.text
        )

        # Character style inheritance
        if run.style is not None and run.style.type == 2:  # 2 = character style
            char_font = DocxReader.resolve_style_font(run.style)
            for k, v in char_font.items():
                if hasattr(runfont, k) is None:
                    setattr(runfont, k, v)

            # Resolve color from char style if available
            if hasattr(run.style.font, "color") and run.style.font.color is not None:
                c = run.style.font.color.rgb
                if c is not None:
                    runfont.color = f"#{c}"

        # Paragraph style inheritance
        if paragraph and paragraph.style is not None:
            para_font = DocxReader.resolve_style_font(paragraph.style)
            for k, v in para_font.items():
                if hasattr(runfont, k) is None:
                    setattr(runfont, k, v)
            if hasattr(paragraph.style.font, "color") and paragraph.style.font.color is not None:
                c = paragraph.style.font.color.rgb
                if c is not None and runfont.color is None:
                    runfont.color = f"#{c}"

        # Run direct color
        if run.font.color is not None and run.font.color.rgb is not None:
            runfont.color = f"#{run.font.color.rgb}"

        # Defaults
        if runfont.bold is None: runfont.bold = False
        if runfont.italic is None: runfont.italic = False
        if runfont.underline is None: runfont.underline = False
        if runfont.superscript is None: runfont.superscript = False
        if runfont.subscript is None: runfont.subscript = False
        if runfont.font_size is None: runfont.font_size = Pt(11)
        if runfont.font_name is None: runfont.font_name = "Calibri"
        if runfont.color is None: runfont.color = "#000000"  # default black
        runfont.font_size = DocxReader.length_to_pt(runfont.font_size, 11.0)
        return runfont

    @staticmethod
    def resolve_paragraph_format(style):
        fmt = {}
        while style is not None:
            if hasattr(style, "paragraph_format"):
                pf = style.paragraph_format
                if fmt.get("alignment") is None: fmt["alignment"] = pf.alignment
                if fmt.get("left_indent") is None: fmt["left_indent"] = pf.left_indent
                if fmt.get("right_indent") is None: fmt["right_indent"] = pf.right_indent
                if fmt.get("first_line_indent") is None: fmt["first_line_indent"] = pf.first_line_indent
                if fmt.get("line_spacing") is None: fmt["line_spacing"] = pf.line_spacing
                if fmt.get("space_before") is None: fmt["space_before"] = pf.space_before
                if fmt.get("space_after") is None: fmt["space_after"] = pf.space_after
            style = getattr(style, "base_style", None)
        return fmt


    @staticmethod
    def effective_paragraph_format(paragraph):
        pf = ParagraphFormatData(
            alignment= paragraph.paragraph_format.alignment,
            left_indent= paragraph.paragraph_format.left_indent,
            right_indent= paragraph.paragraph_format.right_indent,
            first_line_indent= paragraph.paragraph_format.first_line_indent,
            line_spacing= paragraph.paragraph_format.line_spacing,
            space_before= paragraph.paragraph_format.space_before,
            space_after= paragraph.paragraph_format.space_after
        )

        if paragraph.style is not None:
            style_fmt = DocxReader.resolve_paragraph_format(paragraph.style)
            for k, v in style_fmt.items():
                if hasattr(pf, k) and getattr(pf, k) is None:
                    setattr(pf, k, v)

        for k in ["left_indent", "right_indent", "first_line_indent",
                  "space_before", "space_after"]:
            setattr(pf, k, DocxReader.length_to_pt(getattr(pf, k), 0.0))

        pf.line_spacing = DocxReader.length_to_pt(pf.line_spacing, 1.0)
        pf.alignment = DocxReader.ALIGN_MAP.get(pf.alignment, "left")
        return pf


    def iter_paragraphs(self):
        for para in self.doc.paragraphs:
            run_objs = [self.effective_run_style(run, paragraph=para) for run in para.runs]
            para_obj = ParagraphData(
                paratext=para.text,
                style_name=para.style.name if para.style else "(none)",
                paragraph_format=self.effective_paragraph_format(para),
                runs=run_objs
            )
            yield para_obj

