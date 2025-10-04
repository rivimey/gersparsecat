#!/Users/ruth/gerparsecat/venv/bin/python3
import re
from docxreader import DocxReader

class S:
    INIT = 0
    NEWRECORD = 1
    ENDRECORD = 2
    GENTEXT = 3
    BOXNO = 4
    ACREF = 5
    DONOR = 6
    DESCTEXT = 7
    EOP = 8
    ITEMNUM = 9

    @staticmethod
    def show_state(stateid: int) -> str:
        states = {
            S.INIT : "INIT",
            S.NEWRECORD : "NEWRECORD",
            S.ENDRECORD : "ENDRECORD",
            S.GENTEXT : "GENTEXT",
            S.BOXNO : "BOXNO",
            S.ACREF : "ACREF",
            S.DONOR : "DONOR",
            S.DESCTEXT : "DESCTEXT",
            S.EOP : "EOP",
            S.ITEMNUM : "ITEMNUM",
        }
        return states[stateid]

class T:
    NONE =      0b00000000000
    TEXT =      0b00000000001
    BOLD =      0b00000000010
    SMALL =     0b00000000100
    RED =       0b00000001000
    YELLOW =    0b00000010000
    TAB =       0b00000100000
    SUPER =     0b00001000000
    SUB =       0b00010000000
    ITAL =      0b00100000000

    @staticmethod
    def oneof_style(styleid: int, styleset: int) -> bool:
        return (styleid & styleset) != 0

    @staticmethod
    def allof_style(styleid: int, styleset: int) -> bool:
        return (styleid & styleset) == styleset

    @staticmethod
    def noneof_style(styleid: int, styleset: int) -> bool:
        return (styleid & styleset) == 0

    @staticmethod
    def show_style(styleid: int) -> str:
        styles = {
            T.TEXT : "TEXT",
            T.BOLD : "BOLD",
            T.SMALL : "SMALL",
            T.RED : "RED",
            T.YELLOW : "YELLOW",
            T.TAB : "TAB",
            T.SUPER : "SUPER",
            T.SUB : "SUB",
        }
        style = [v for k, v in styles.items() if styleid & k != 0]
        return "<" + ",".join(style) + ">"

FONT_SIZE = 10.0
FONT_SIZE_SMALL = 9.0

def gersparse(file: str):
    # print(f"Parsing {file}...")
    document = DocxReader(file)
    for token in gersparsecat(document):
        id,text = token
        (style,text) = text
        print(f"Token {S.show_state(id):12}| {T.show_style(style):16} {text}")


def gersparsecat(document: DocxReader):
    # print(f"Parsing {file}...")
    # in INIT state only at start of file
    state = S.INIT
    acref_save = ""
    for paragraph in document.iter_paragraphs():
        # signal this is the first run in a paragraph.
        startOfParagraph = True

        # print(paragraph.paratext)
        # print(paragraph.paragraph_format)

        for run in paragraph.runs:
            if run.runlen == 0:
                continue

            style = T.TEXT
            if run.bold:
                style += T.BOLD
            if run.italic:
                style += T.ITAL
            if run.superscript:
                style += T.SUPER
            if run.subscript:
                style += T.SUB
            if run.font_size == FONT_SIZE_SMALL:
                style += T.SMALL
            if run.color == "#FF0000":
                style += T.RED
            if run.color == "#FFC000":
                style += T.YELLOW

            # debug: show what we found:
            # print(T.show_style(style), state)

            detab_text = style, run.runtext[1:] if run.runtext.startswith("\t") else run.runtext

            # Tokenise the input: use context to determine what we got.
            if startOfParagraph and T.oneof_style(style, T.RED|T.YELLOW) and run.runtext.startswith("E"):
                if state != S.INIT:
                    yield S.ENDRECORD, (T.NONE, "")
                acref_save = ""
                yield S.NEWRECORD, (T.NONE, "")

                state = S.BOXNO
                yield state, detab_text
                continue

            if state == S.BOXNO and T.allof_style(style, T.BOLD):
                state = S.ACREF
                (_, acref_save) = detab_text
                yield state, detab_text
                continue

            if state in [S.ACREF, S.DESCTEXT] and T.noneof_style(style, T.RED|T.YELLOW):
                state = S.DESCTEXT
                # if match(r"^\d+\.\d+$", detab_text):
                pat = r"^" + acref_save + r"\.\d+$"
                if re.match(pat, detab_text[1]):
                    yield S.ITEMNUM, detab_text
                else:
                    yield state, detab_text
                continue

            if state == S.DESCTEXT and T.allof_style(style, T.SMALL | T.BOLD):
                state = S.DONOR
                yield state, detab_text
                continue

            # Shouldn't be happening, shout!
            print(f"Error: Ignored text: {run.runtext}")
            startOfParagraph = False

        yield S.EOP, (T.NONE, "")

def parseargs():
    import argparse

    args = argparse.ArgumentParser(description="Parse a .docx file and output info about it")
    args.add_argument("file", help="The .docx file (or a directory containing expanded docx constituent files) to parse.")
    args = args.parse_args()
    return args.file


if __name__ == "__main__":
    try:
        file = parseargs()
        gersparse(file)
    except KeyboardInterrupt:
        print("\nInterrupted.")
