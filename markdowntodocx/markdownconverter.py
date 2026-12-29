import base64
import os
import re
import io
import tempfile
import requests
import docx
from pygments import highlight
from pygments.lexers import guess_lexer, guess_lexer_for_filename, get_lexer_by_name
from pygments.formatters.rtf import RtfFormatter
from pygments.util import ClassNotFound
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.opc.constants import CONTENT_TYPE as CT
import random
from docx.shared import Cm
from docx.enum.table import WD_ALIGN_VERTICAL # pylint: disable=no-name-in-module
from docx.enum.text import WD_BREAK, WD_COLOR_INDEX
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.parser import OxmlElement
from docx.exceptions import InvalidXmlError
from docx.oxml.ns import nsdecls
from docx.oxml import parse_xml
from docx.text.paragraph import Paragraph
from docx.text.run import Run
from docx.oxml.text.run import CT_R
from docx.oxml.text.hyperlink import CT_Hyperlink
#### Code rewritten and adapted to handle footnotes from baloo-docx ####
from docx.opc.part import PartFactory
from docx.opc.packuri import PackURI
from docx.opc.part import XmlPart
from docx.shared import RGBColor
from docx.oxml.simpletypes import ST_DecimalNumber, ST_String
from docx.opc.constants import NAMESPACE
from docx.oxml.xmlchemy import (
    BaseOxmlElement, RequiredAttribute, ZeroOrMore, ZeroOrOne
)
from docx.shared import Parented
import subprocess
import logging

# Configure basic console logging
logger = logging.getLogger(__name__)


LIMITE_ITERATIONS=10

class Footnote(Parented):
    def __init__(self, f, parent):
        super().__init__(parent)
        self._fn = self._element = self.element = f

class CT_Footnotes(BaseOxmlElement):
    """
    A ``<w:footnotes>`` element, a container for Footnotes properties 
    """

    footnote = ZeroOrMore ('w:footnote', successors=('w:footnotes',))

    @property
    def _next_id(self):
        ids = self.xpath('./w:footnote/@w:id')

        return int(ids[-1]) + 1
    
    def add_footnote(self):
        _next_id = self._next_id
        footnote = CT_Footnote.new(_next_id)
        footnote = self._insert_footnote(footnote)
        return footnote

    def get_footnote_by_id(self, _id):
        namesapce = NAMESPACE().WML_MAIN
        for fn in self.findall('.//w:footnote', {'w':namesapce}):
            if fn._id == _id:
                return fn
        return None
        
class CT_Footnote(BaseOxmlElement):
    """
    A ``<w:footnote>`` element, a container for Footnote properties 
    """
    _id = RequiredAttribute('w:id', ST_DecimalNumber)
    p = ZeroOrOne('w:p', successors=('w:footnote',))

    @classmethod
    def new(cls, _id):
        footnote = OxmlElement('w:footnote')
        footnote._id = _id
        return footnote
    
    def _add_p(self, text):
        _p = OxmlElement('w:p')
        pPr = _p.get_or_add_pPr()
        rstyle = pPr.get_or_add_pStyle()
        rstyle.val = 'FootnoteText'
        
        _r = _p.add_r()
        rPr = _r.get_or_add_rPr()
        rstyle = rPr.get_or_add_rStyle()
        rstyle.val = 'FootnoteReference'
        ref = OxmlElement('w:footnoteRef')
        _r.append(ref)
        _r = _p.add_r()
        ref = OxmlElement('w:footnoteRef')
        _r.append(ref)
        
        run = Run(_r, self)
        run.text = text
        
        self._insert_p(_p)
        return _p


    def _add_p_with_paragraph(self, para):
        _p = para._p
        # paragraph footnote style
        pPr = _p.get_or_add_pPr()
        rstyle = pPr.get_or_add_pStyle()
        rstyle.val = 'FootnoteText'
        para.style = styles["footnote text"]
        # run style (with id of run)
        new_run_element = _p._new_r()
        para.all_runs[0]._element.addprevious(new_run_element)
        rPr = new_run_element.get_or_add_rPr()
        rstyle = rPr.get_or_add_rStyle()
        rstyle.val = 'FootnoteReference'
        r = Run(new_run_element, para)
        r.style = styles["footnote reference"]
        ref = OxmlElement('w:footnoteRef')
        new_run_element.append(ref)
        self._insert_p(_p)
        return _p
    
    @property
    def paragraph(self):
        return DocxParagraph(self.p, self)
    
class CT_FNR(BaseOxmlElement):
    _id = RequiredAttribute('w:id', ST_DecimalNumber)

    @classmethod
    def new (cls, _id):
        footnoteReference = OxmlElement('w:footnoteReference')
        footnoteReference._id = _id
        return footnoteReference

# class CT_Hyperlink(BaseOxmlElement):
#     @classmethod
#     def new (cls):
#         ref = OxmlElement('w:hyperlink')
#         return ref      

class CT_FootnoteRef (BaseOxmlElement):
    @classmethod
    def new (cls):
        ref = OxmlElement('w:footnoteRef')
        return ref       
class FootnotesPart(XmlPart):
    """
    Definition of Footnotes Part
    """
    @classmethod
    def default(cls, package):
        partname = PackURI("/word/footnotes.xml")
        content_type = CT.WML_FOOTNOTES
        element = parse_xml(cls._default_footnotes_xml())
        return cls(partname, content_type, element, package)


docx.oxml.register_element_cls('w:footnotes', CT_Footnotes)
docx.oxml.register_element_cls('w:footnote', CT_Footnote)
docx.oxml.register_element_cls('w:footnoteReference', CT_FNR)
docx.oxml.register_element_cls('w:footnoteRef', CT_FootnoteRef)
#docx.oxml.register_element_cls('w:hyperlink', CT_Hyperlink)
PartFactory.part_type_for[CT.WML_FOOTNOTES] = FootnotesPart
##### END OF FOOTNOTES CODE ####
#### EXTEND PARAGRAPH TO BE ABLE TO READ HYPERLINKS ####
class DocxParagraph(docx.text.paragraph.Paragraph):
    def __init__(self, *args, **kwargs):
        super().__init__( *args, **kwargs)
    
    def remove(self, element):
        try:
            self._p.remove(element)
        except ValueError:
            for elem in self._p:
                if isinstance(elem, CT_Hyperlink):
                    try:
                        elem.remove(element)
                    except ValueError:
                        pass

    def index(self, element):
        try:
            return self._p.index(element)
        except ValueError:
            for i, elem in enumerate(self._p):
                if isinstance(elem, CT_Hyperlink):
                    if element in elem:
                        return i

    def get_all_text(self):
        """
        String formed by concatenating the text of each run in the paragraph.
        Tabs and line breaks in the XML are mapped to ``\\t`` and ``\\n``
        characters respectively.

        Assigning text to this property causes all existing paragraph content
        to be replaced with a single run containing the assigned text.
        A ``\\t`` character in the text is mapped to a ``<w:tab/>`` element
        and each ``\\n`` or ``\\r`` character is mapped to a line break.
        Paragraph-level formatting, such as style, is preserved. All
        run-level formatting, such as bold or italic, is removed.
        """
        text = ''
        for run in self.all_runs:
            text += run.text
        return text

    @property
    def all_runs(self):
        runs = []
        for _elem in self._p:
            if isinstance(_elem, CT_R):
                runs.append(Run(_elem, self))
            if isinstance(_elem, CT_Hyperlink):
                for _r in _elem:
                    runs.append(Run(_r, _elem))
        return runs
####
footnotes = {}
default_styles_names = {
        "Hyperlink": ("Hyperlink",),
        "Code": ("Code", "macro"),
        "Code Car": ("CodeStyle", "Code Car", "Macro Text Char"),
        "BulletList": ("BulletList", "List Paragraph"),
        "Cell": ("Cell", "No Spacing"),
        "Header1": ("Heading 1", "Header"),
        "Header2": ("Heading 2", "Header"),
        "Header3": ("Heading 3", "Header"),
        "Header4": ("Heading 4", "Header"),
        "Header5": ("Heading 5", "Header"),
        "Header6": ("Heading 6", "Header"),
        "Table": ("Table", "Table Grid"),
    }
styles = {}
code_style = None
hyperlink_style = None
mermaid_server = None
latestColorMatched = None

def convertMarkdownInFile(infile, outfile, styles_names=None, mermaid_server_link=None, mermaid_cli=None, image_modifier=None):
    global default_styles_names
    global styles
    global mermaid_server
    if mermaid_cli is not None:
        mermaid_server = "exec://"+mermaid_cli
    elif mermaid_server_link is not None:
        mermaid_server = mermaid_server_link
    else:
        mermaid_server = "https://mermaid.ink/img/"
    if styles_names:
        for key, val in styles_names.items():
            default_styles_names[key] = val
    document = docx.Document(infile)
    for style in document.styles:
        styles[style.name] = style
    for key, style_name in default_styles_names.items():
        if isinstance(style_name, tuple):
            found = False
            for name in style_name:
                if name in styles:
                    default_styles_names[key] = name
                    found = True
                    break
            if not found and name != "Hyperlink":
                return False, "Error in template. There is no "+str(name)+ " style in the doc. Searched for : "+str(key)
        else:
            if style_name not in styles and name != "Hyperlink":
                return False, "Error in template. There is a style missing : "+str(style_name)
    global code_style
    global hyperlink_style
    code_style = styles.get(default_styles_names.get("Code Car", "Code Car"), "macro")
    hyperlink_style = styles.get(default_styles_names.get("Hyperlink", "Hyperlink"), None)
    markdownToWordInDocument(document)
    if image_modifier is not None:
        modifyAllImagesInDocument(document, image_modifier)
    document.save(outfile)
    return True, outfile


def modifyAllImagesInDocument(document, image_modifier):
    for paragraph in getParagraphs(document):
        if paragraph.style.name == "ImageModifier":
            shape_properties = paragraph._p.xpath(".//w:drawing//pic:pic/pic:spPr")
            for spPr in shape_properties:
                for modifier in image_modifier:
                    if spPr.find(".//a:effectLst", namespaces=spPr.nsmap) is None:
                        effectLst = OxmlElement("a:effectLst")
                        spPr.append(effectLst)
                    else:
                        effectLst = spPr.find(".//a:effectLst", namespaces=spPr.nsmap)
                    # Ensure the modifier XML string declares the 'a' namespace if needed
                    mod = modifier
                    if 'xmlns:a' not in mod and 'a:' in mod:
                        import re as _re
                        ns = spPr.nsmap.get('a', 'http://schemas.openxmlformats.org/drawingml/2006/main')
                        def _add_ns(m):
                            return m.group(1) + ' xmlns:a="%s"' % ns
                        mod = _re.sub(r'(<\s*a:[^>\s/]+)', _add_ns, mod, count=1)
                    effectLst.append(parse_xml(mod))

            

def markdownToWordInDocument(document):
    ps = [ps for ps in getParagraphs(document)]
    state = "normal"
    paragraph_i = 0
    while paragraph_i < len(ps):
        paragraph = ps[paragraph_i]
        state, deleted_count = markdownToWordInParagraph(document, paragraph, state)
        if deleted_count > 0:
            paragraph_i += deleted_count
        paragraph_i += 1
    ps = getParagraphs(document)
    for paragraph in ps:
        state = markdownToWordInParagraphCar(document, paragraph, state)
    

def markdownToWordFromString(string, outfile):
    document = docx.Document()
    paragraphs = string.replace("\r","").split("\n")
    for para in paragraphs:
        document.add_paragraph(para)
    document.save(outfile)
    return convertMarkdownInFile(outfile, outfile)
    
def getParagraphs(document):
    """ Retourne un generateur pour tous les paragraphes du document.
        La page d'entête n'étant pas incluse dans documents.paragraphs."""
    body = document._body._body # pylint: disable=protected-access
    ps = body.xpath('//w:p')
    for p in ps:
        yield DocxParagraph(p, document._body) # pylint: disable=protected-access

def split_run_in_two(paragraph, run, split_index):
    index_in_paragraph = paragraph.index(run.element) # pylint: disable=protected-access
    text_before_split = run.text[0:split_index]
    text_after_split = run.text[split_index:]
    run.text = text_before_split
    new_run = paragraph.add_run(text_after_split)
    copy_format_manual(run, new_run)
    paragraph._p[index_in_paragraph+1:index_in_paragraph+1] = [new_run.element] # pylint: disable=protected-access
    return [run, new_run]

def split_run_in_three(paragraph, run, split_start, split_end):
    first_split = split_run_in_two(paragraph, run, split_end)
    second_split = split_run_in_two(paragraph, run, split_start)
    return second_split + [first_split[-1]]

def copy_format_manual(runA, runB):
    fontB = runB.font
    fontA = runA.font
    fontB.bold = fontA.bold
    fontB.italic = fontA.italic
    fontB.underline = fontA.underline
    fontB.strike = fontA.strike
    fontB.subscript = fontA.subscript
    fontB.superscript = fontA.superscript
    fontB.size = fontA.size
    try:
        fontB.highlight_color = fontA.highlight_color
    except InvalidXmlError as e:
        pass
    except ValueError as e:
        pass
    fontB.color.rgb = fontA.color.rgb

def get_next_paragraph(paragraph):
    try:
        return DocxParagraph(paragraph._p.getnext(), paragraph._parent) # pylint: disable=protected-access
    except AttributeError:
        return None


def markdownArrayToWordList(document, paragraph, state):
    if paragraph.text.strip() == "":
        return state, 0
    table_line_regex = re.compile(r"^\s*(?:\|[^|\n]*)+$", re.MULTILINE)
    next_para = get_next_paragraph(paragraph)
    matched = []
    matched_para = []
    matched_line = re.findall(table_line_regex, paragraph.text)
    if matched_line:
        matched_para.append(paragraph)
    while matched_line:
        matched.extend(matched_line)
        if next_para is None:
            break
        matched_line = re.findall(table_line_regex, next_para.text)
        if matched_line:
            matched_para.append(next_para)
        next_para = get_next_paragraph(next_para)
        
        if next_para is None or next_para.text is None or next_para.text.strip() == "":
            if matched_line:
                matched.extend(matched_line)
            break
    if len(matched) == 0:
        return state, 0
    
    nb_columns = len([x.strip() for x in matched[0].strip().split("|") if x.strip() != ""])
    if nb_columns < 1 or len(matched) < 3:
        return state, 0
    
    array = document.add_table(rows=len(matched) - 1, cols=nb_columns) # remove header/body line separator
    try:
        array.style = styles[default_styles_names.get("Table", None)]
    except KeyError:
        pass
    horizontal_alignment = [None] * nb_columns
    for i_row, match in enumerate(matched):
        line = match.strip()
        columns = [x.strip() for x in line.split("|") if x.strip() != ""]
        # if len(columns) != nb_columns:
        #     raise ValueError("The array with following headers : "+str(matched[0])+" is supposed to have "+str(nb_columns)+ \
        #                         " columns but the line "+str(line)+" has "+str(len(columns))+" columns")
        for i_column, column in enumerate(columns):
            if i_column >= nb_columns:
                break
            if i_row == 1:
                if column.strip().startswith(":") and not column.strip().endswith(":"):
                    horizontal_alignment[i_column] = WD_ALIGN_PARAGRAPH.LEFT
                elif not column.strip().startswith(":") and column.strip().endswith(":"):
                    horizontal_alignment[i_column] = WD_ALIGN_PARAGRAPH.RIGHT
                elif column.strip().startswith(":") and column.strip().endswith(":"):
                    horizontal_alignment[i_column] = WD_ALIGN_PARAGRAPH.CENTER
            else:
                cell = array.cell(0 if i_row == 0 else i_row-1, i_column)
                fill_cell(document, cell, column, horizontal_align=horizontal_alignment[i_column])
    move_table_after(array, paragraph)
    for para in matched_para:
        delete_paragraph(para)
    #delete_paragraph(paragraph)
    return state, len(matched_para)

def markdownUnorderedListToWordList(paragraph, style, state):
    regex = re.compile(r"^\s*[\*|\-|\+]\s([^\n]+)", re.MULTILINE)
    matched = re.findall(regex, paragraph.text)
    if len(matched) > 0:
        start = paragraph.text.index(matched[0])
        try:
            end = paragraph.text.index(matched[-1], start+len(matched[0]))+len(matched[-1])
            text_end = paragraph.text[end:]
        except ValueError:
            text_end = ""
        paragraph.text = paragraph.text[:start-2].strip() # -2 for list marker + space
        new_p = paragraph # init for loop
        for match in matched:
            new_p = insert_paragraph_after(new_p)
            new_p.style = styles[default_styles_names.get("BulletList","BulletList")]
            r = new_p.add_run()
            r.add_text(match)
        if text_end.strip() != "":
            insert_paragraph_after(new_p, text_end)
        if paragraph.text.strip() == "":
            delete_paragraph(paragraph)
    return state

def markdownMermaidToImage(document, paragraph, state):
    if state == "normal" and "```mermaid" in paragraph.text:
        graph = ""
        deleted_count = 0
        paragraph.text = paragraph.text.replace("```mermaid","").strip()
        while "```" not in paragraph.text:
            graph += paragraph.text + "\n"
            next_para = get_next_paragraph(paragraph)
            delete_paragraph(paragraph)
            deleted_count += 1
            if next_para is None:
                break
            paragraph = next_para
        if paragraph is not None and "```" in paragraph.text:
            graph += paragraph.text.replace("```","").strip()
            paragraph.text = ""
        if graph.strip() != "":
            if mermaid_server.startswith("exec://"):
                img_data = None
                with tempfile.NamedTemporaryFile(delete=False, suffix=".mmd", mode="w", encoding="utf8") as f:
                    f.write(graph)
                    graph_file = f.name
                    mermaid_cli = mermaid_server.replace("exec://","").strip()
                    cmd = mermaid_cli + " -i "+graph_file+" -o "+os.path.splitext(graph_file)[0]+".png"
                    f.close()
                    result = subprocess.run(cmd, shell=True, text=True)
                    if result.returncode != 0:
                        raise ValueError("Error executing mermaid CLI: "+str(result.returncode) + ":"+ str(result.stderr))
                    os.remove(graph_file)
                    img_data = io.BytesIO(open(os.path.splitext(graph_file)[0]+".png", "rb").read())
            else:
                graphbytes = graph.encode("utf8")
                base64_bytes = base64.urlsafe_b64encode(graphbytes)
                base64_string = base64_bytes.decode("ascii")
                link = mermaid_server+base64_string
                img_data = downloadImgData(link)
            if img_data is not None:
                r = paragraph.add_run()
                r.add_picture(img_data, width=Cm(17.19))
                paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        return "normal", deleted_count
    return state, 0

def apply_syntax_highlighting(paragraph, code_text, lexer, code_style):
    """Apply syntax highlighting to code text using Pygments."""
    from pygments.token import Token
    # Color mapping for different token types
    color_map = {
        Token.Keyword: RGBColor(0xAC,0x7C, 0x8A),       # pink for keywords
        Token.Keyword.Constant: RGBColor(0, 0, 255),   # Blue for constants
        Token.Keyword.Declaration: RGBColor(0, 0, 255), # Blue for declarations
        Token.Keyword.Namespace: RGBColor(0, 0, 255),   # Blue for namespace
        Token.Keyword.Pseudo: RGBColor(0, 0, 255),      # Blue for pseudo keywords
        Token.Keyword.Reserved: RGBColor(0, 0, 255),    # Blue for reserved words
        Token.Keyword.Type: RGBColor(43, 145, 175),     # Teal for types
        
        Token.String: RGBColor(163, 21, 21),           # Dark red for strings
        Token.String.Char: RGBColor(163, 21, 21),      # Dark red for chars
        Token.String.Doc: RGBColor(163, 21, 21),       # Dark red for doc strings
        Token.String.Double: RGBColor(163, 21, 21),    # Dark red for double quoted
        Token.String.Single: RGBColor(163, 21, 21),    # Dark red for single quoted
        Token.String.Heredoc: RGBColor(163, 21, 21),   # Dark red for heredoc
        Token.String.Interpol: RGBColor(163, 21, 21),  # Dark red for interpolated
        Token.String.Regex: RGBColor(163, 21, 21),     # Dark red for regex
        
        Token.Comment: RGBColor(0, 128, 0),            # Green for comments
        Token.Comment.Single: RGBColor(0, 128, 0),     # Green for single line comments
        Token.Comment.Multiline: RGBColor(0, 128, 0),  # Green for multi-line comments
        Token.Comment.Preproc: RGBColor(0, 128, 0),    # Green for preprocessor comments
        
        Token.Number: RGBColor(181, 137, 0),           # Orange for numbers
        Token.Number.Integer: RGBColor(181, 137, 0),   # Orange for integers
        Token.Number.Float: RGBColor(181, 137, 0),     # Orange for floats
        Token.Number.Hex: RGBColor(181, 137, 0),       # Orange for hex numbers
        Token.Number.Oct: RGBColor(181, 137, 0),       # Orange for octal numbers
        
        Token.Operator: RGBColor(128, 128, 128),       # Gray for operators
        Token.Operator.Word: RGBColor(0, 0, 255),      # Blue for word operators (and, or, etc.)
        
        Token.Name.Function: RGBColor(255, 127, 0),    # Orange for function names
        Token.Name.Class: RGBColor(43, 145, 175),      # Teal for class names
        Token.Name.Variable: RGBColor(0, 0, 0),        # Black for variables
        Token.Name.Constant: RGBColor(128, 0, 128),    # Purple for constants
        Token.Name.Decorator: RGBColor(128, 128, 0),   # Olive for decorators
        Token.Name.Builtin: RGBColor(0, 0, 255),       # Blue for built-ins
        
        Token.Punctuation: RGBColor(0, 0, 0),          # Black for punctuation
        Token.Text: RGBColor(0, 0, 0),                 # Black for regular text
    }
    
    # Clear existing text
    
    if lexer is None:
        return
    paragraph.clear()
    
    # Tokenize the code
    try:
        tokens = list(lexer.get_tokens(code_text))
        
        for token_type, text in tokens:
            if text.strip():  # Skip empty tokens
                text = text.rstrip("\n")
                run = paragraph.add_run(text)
                # Apply color based on token type
                # Check for exact match first, then parent types
                color = None
                current_type = token_type
                
                while current_type and color is None:
                    color = color_map.get(current_type)
                    if color is None:
                        # Try parent type
                        parent = getattr(current_type, 'parent', None)
                        if parent == current_type:  # Avoid infinite loop
                            break
                        current_type = parent
                
                if color:
                    run.font.color.rgb = color
                    
            elif (token_type is Token.Text.Whitespace or token_type.Whitespace is Token.Text.Whitespace) and text != "\n":
                paragraph.add_run(text)
                
                
    except Exception as e:
        # If syntax highlighting fails, fall back to plain text
        run = paragraph.add_run(code_text)
    paragraph.style = code_style

# Global variable to store current lexer for code blocks
current_code_lexer = None

def do_merge_runs(paragraph, pos1, pos2):
    run1 = paragraph.all_runs[pos1]
    run2 = paragraph.all_runs[pos2]
    run1.text += run2.text
    copy_format_manual(run2, run1)
    paragraph._p.remove(run2.element) # pylint: disable=protected-access

def mardownCodeBlockToWordStyle(paragraph, code_style, state):
    global current_code_lexer
    if state == "code_block":
        paragraph.style = code_style
        # Apply syntax highlighting if we have a stored lexer
        if current_code_lexer and paragraph.text.strip():
            apply_syntax_highlighting(paragraph, paragraph.text, current_code_lexer, code_style)
    
    if paragraph.text.strip().startswith("```") and state != "code_block" and paragraph.text[3:].strip().endswith("```"):
        # inline as block
        code_content = paragraph.text.strip()[3:-3]
        paragraph.style = code_style
        paragraph.text = code_content
        return state

    if "```" in paragraph.text and state != "code_block":
        lexer = None
        try:
            code_language = paragraph.text.replace("```","").strip().lower().split(" ")[0]
            if code_language:  # Only try to get lexer if language is specified
                lexer = get_lexer_by_name(code_language)
        except IndexError:
            lexer = None
        except ClassNotFound:
            lexer = None

        # Store lexer for future use in code block
        current_code_lexer = lexer
        state = "code_block"
        
        text_bits = paragraph.text.split("```")
        paragraph.text = text_bits[0].strip()
        if paragraph.text.strip() == "": # don't insert empty paragraph if code block is not started on the same paragraph
            delete_paragraph(paragraph)
        start_code_block = "```".join(text_bits[1:])
        if start_code_block.strip() == "": # don't insert empty paragraph if code block is not started on the same paragraph
            return state
        new_paragraph = insert_paragraph_after(paragraph, start_code_block, code_style)
        # Apply syntax highlighting to the new paragraph
        if start_code_block.strip():
            apply_syntax_highlighting(new_paragraph, start_code_block, current_code_lexer, code_style)
        return state
    
    if "```" in paragraph.text and state == "code_block":
        text_bits = paragraph.text.split("```")
        code_content = text_bits[0].strip()
        
        if code_content:
            # Apply syntax highlighting to current paragraph before ending code block
            apply_syntax_highlighting(paragraph, code_content, current_code_lexer, code_style)
        else:
            delete_paragraph(paragraph)
            
        # Reset lexer and state
        current_code_lexer = None
        state = "normal"
        
        remained = "```".join(text_bits[1:])
        if remained.strip() != "": # don't insert empty paragraph if code block is not ended on the same paragraph
            insert_paragraph_after(paragraph, remained)
        
    return state

def markdownToWordInParagraph(document, paragraph, state):
    deleted_count = 0
    state, deleted_count = markdownArrayToWordList(document, paragraph, state)
    state = markdownUnorderedListToWordList(paragraph, styles[default_styles_names.get("BulletList","BulletList")], state)
    
    state, deleted_count_2 = markdownMermaidToImage(document, paragraph, state)
    state = mardownCodeBlockToWordStyle(paragraph, styles.get(default_styles_names.get("Code","Code"), "Macro Text"), state)
    return state, deleted_count + deleted_count_2

def setColorMatched(paragraph, run, match):
    splitted = match.group(2).split(">")
    if len(splitted) != 2:
        raise ValueError("Color match regex should have exactly 2 groups separated by >. Found : "+str(splitted))
    global latestColorMatched
    if splitted[0].startswith("rgb("):
        r,g,b = splitted[0][4:-1].split(",")
        b = b.split(")")[0]
        try:
            latestColorMatched = RGBColor(int(r.strip()), int(g.strip()), int(b.strip()))
        except ValueError:
            pass
    else:
        color_string = splitted[0]
        color_string = color_string.strip().replace("#", "")
        if len(color_string) != 6:
            raise ValueError("RGB hex string must be exactly 6 characters long")
        latestColorMatched = RGBColor.from_string(color_string)
    deleted_count = len(run.text)
    run.text = ""
    return deleted_count, False, "normal"


def setColor(paragraph, run, match):
    global latestColorMatched
    if latestColorMatched is None:
        raise ValueError("setColor should be called after setColorMatched and before any other color change")
    run.font.color.rgb = latestColorMatched
    return 0, False, "normal"

def markdownToWordInParagraphCar(document, paragraph, state):
    if paragraph.style.name == code_style.name or paragraph.style.name == "Code":
        return state
    for i in range(LIMITE_ITERATIONS):
        original_text = paragraph.text
        markdownHeaderToWordStyle(paragraph)

        transform_marker(paragraph, "`", setCode)
        transform_regex(paragraph, r"(<color:#?)([a-fA-F0-9]+>)(.*?)(</color>)", (delCar, setColorMatched, setColor, delCar))
        transform_regex(paragraph, r"(<span\s+style=\"color: )([a-fA-F0-9]+>)(.*?)(</span>)", (delCar, setColorMatched, setColor, delCar))

        #bookmarks [#bookmark]
        lambda_book = lambda para, run, match: setBookmark(document, para, run, match)
        transform_regex(paragraph, r"(\[#)([^\]\n]*)(\])(?!\w)", (delCar, lambda_book, delCar), merge_runs=True)
        # markdown hyper link in the format [text to display](link)
        transform_regex(paragraph, r"(?<!\!)(\[)([^\]|^\n]+)(\]\()([^\)|^\n]+)(\))", (delCar, setHyperlink, delCar, delCar, delCar), merge_runs=True)
        # markdown image hyper link to incorporate in the format ![alt text to display](link)
        transform_regex(paragraph, r"(\!\[)([^\]|^\n]+)(\]\()([^\)|^\n]+\.(?:png|jpg|jpeg|gif))(\))", (delCar, linkImageToImage, delCar, delCar, delCar))
        # just make left hyperlinks clickable
        #LAST IS footnotes BECAUSE THE PARAGRAPH IS MOVED
        #inline footnotes ^[footnote text]
        
        lambda_foot = lambda para, run, match: setInlineFootnote(document, para, run, match)
        transform_regex(paragraph, r"(\^\[)([^\]\n]*)(\])(?!\w)", (delCar, lambda_foot, delCar))
        # footnotes insertion [^footnote id name]
        lambda_declare_foot = lambda para, run, match: declareFootnote(document, para, run, match)
        transform_regex(paragraph, r"(\[\^)([^\]\n]*)(\])(?!\w|:)", (delCar, lambda_declare_foot, delCar))
        # footnotes text description [^footnote id name]: indented text with possibly many paragraphs
        if state.startswith("inFootnoteDefinition:"):
            if paragraph.text.strip() == "":
                state = "normal"
            else:
                footnote_id = state.split(":")[1]
                footnote = footnotes[footnote_id]
                pPr = paragraph._p.get_or_add_pPr()
                rstyle = pPr.get_or_add_pStyle()
                rstyle.val = 'FootnoteText'
                paragraph.style = styles["footnote text"]
                footnote._fn._insert_p(paragraph._p)
        else:
            state = transform_regex(paragraph, r"^(\[\^)([^\]\n]*)(\]:)(?!\w)(.+(?:\n[ \t]+.+)*)", (delCar, delCar, delCar, defineFootnote))
        # hyperlinks
        if state.startswith("inFootnoteDefinition"):
            footnote_id = state.split(":")[1]
            footnote = footnotes[footnote_id]
            paragraph = DocxParagraph(paragraph._p, footnote)
            lambda_sethyperlink_footnote = lambda para, run, match: setHyperlink(para, run, match, document=document, is_footnote=True)
            transform_regex(paragraph, r"(https?:\/\/(?:www\.)?[-a-zA-Z0-9@:%._\+~#=]{1,256}\.[a-zA-Z0-9()]{1,6}\b(?:[-a-zA-Z0-9()@:%_\+\*.~#?&//=]*[-a-zA-Z0-9@:%_\+\*~#?&//=]))", (lambda_sethyperlink_footnote,), merge_runs=True)
        else:
            transform_regex(paragraph, r"(https?:\/\/(?:www\.)?[-a-zA-Z0-9@:%._\+~#=]{1,256}\.[a-zA-Z0-9()]{1,6}\b(?:[-a-zA-Z0-9()@:%_\+\*.~#?&//=]*[-a-zA-Z0-9@:%_\+\*~#?&//=]))", (setHyperlink,), merge_runs=True)
        transform_marker(paragraph, "==", setHighlight)
        transform_marker(paragraph, "**", setBold)
        transform_marker(paragraph, "__", setBold)
        transform_marker(paragraph, "*", setItalic)
        transform_marker(paragraph, "_", setItalic)
        transform_marker(paragraph, "~~", setStrike)
        
        if original_text == paragraph.text:
            break
        else:
            continue
    return state

def setHyperlink(paragraph, run, match, **kwargs):
    # Handle if already a link
    if hasattr(run._parent,"tag") and run._parent.tag.endswith("hyperlink"):
        return 0, False, "normal"
    if run.style.style_id == code_style.style_id:
        return 0, False, "normal"
    run.font.underline = True
    if hyperlink_style is not None:
        run.style = hyperlink_style
    else:
        run.font.color.rgb = RGBColor.from_string("0000FF")
    # link are not counted as deleted anymore // deletedCars = len(run.text)
    try:
        link_text = match.group(2)
        link_url = match.group(4)
    except:
        link_text = kwargs.get("text", match.group(0))
        link_url = kwargs.get("url", match.group(0))

    hyperlink = docx.oxml.shared.OxmlElement('w:hyperlink')
    external =  link_url.startswith("http")
    if external:
        part = paragraph.part
        if kwargs.get("is_footnote", False):
            part = _footnotes_part = kwargs["document"]._part.part_related_by(RT.FOOTNOTES)
        r_id = part.relate_to(link_url, docx.opc.constants.RELATIONSHIP_TYPE.HYPERLINK, is_external=True)
        hyperlink.set(docx.oxml.shared.qn('r:id'), r_id)
    else:
        hyperlink.set(docx.oxml.shared.qn('w:anchor'), link_url)
    index_in_paragraph = paragraph._p.index(run.element)
    run.element.text = link_text
    hyperlink.append(run.element)
    paragraph._p[index_in_paragraph:index_in_paragraph] = [hyperlink]
    # Delete this if using a template that has the hyperlink style in it
     # link are not counted as deleted anymore //return 0, True, "normal"
    return 0, False, "normal"

def add_footnote(document):
    _footnotes_part = document._part.part_related_by(RT.FOOTNOTES)
    footnotes_part = _footnotes_part.element
    footnote = footnotes_part.add_footnote()

    footnote = Footnote(footnote, document._part)
    return footnote

def add_footnote_reference(run, footnote_element):
    rPr = run._r.get_or_add_rPr()
    rstyle = rPr.get_or_add_rStyle()
    rstyle.val = 'FootnoteReference'
    run.style = styles["footnote reference"]
    reference = OxmlElement('w:footnoteReference')
    reference._id = footnote_element._id
    run._r.append(reference)

def setInlineFootnote(document, paragraph, run, match):
    """Set the inline footnote.
    run: document run that will be transformed to a footnote."""
    deletedCars = len(run.text)
    run.text= "" # Run text is removed to be placed inside the footnote paragraph
    #footnotes
    footnote = add_footnote(document) # create the footnote section for the document (empty)
    gr = re.search(r"(https?:\/\/(?:www\.)?[-a-zA-Z0-9@:%._\+~#=]{1,256}\.[a-zA-Z0-9()]{1,6}\b(?:[-a-zA-Z0-9()@:%_\+\*.~#?&//=]*[-a-zA-Z0-9@:%_\+\*~#?&//=]))", match.group(2))
    _p = footnote._fn._add_p(" ") # create a paragraph with a run containing a space to separate the footnote id from the text
    para = DocxParagraph(_p, footnote)
    para.style = styles["footnote text"] # set footnote style
    para.add_run(str(match.group(2)))   # put match text inside the footnotes
    if gr is not None: # is link
        h_deletedCars, h_deletedRun, h_state = setHyperlink(para, para.all_runs[-1], gr, text=str(match.group(2)), is_footnote=True, document=document)

    para.all_runs[0].style = styles["footnote reference"] # set footnote id style
    # footnotes reference
    add_footnote_reference(run, footnote._fn)
    
    return deletedCars, False, "normal"

def declareFootnote(document, paragraph, run, match):
    deletedCars = len(run.text)
    run.text = ""
    #footnotes
    footnote = add_footnote(document)
    
    global footnotes
    footnotes[match.group(2)] = footnote
    add_footnote_reference(run, footnote._fn)

    return deletedCars, False, "normal"

def defineFootnote(paragraph, run, match):
    #footnotes
    footnote_id = match.group(2)
    footnote = footnotes[footnote_id]
    
    _p = footnote._fn._add_p_with_paragraph(paragraph)
    return 0, False, "inFootnoteDefinition:"+str(footnote_id)


def setBookmark(document, paragraph, run, match):
    """Set the bookmark
    function adapted from https://stackoverflow.com/questions/57586400/how-to-create-bookmarks-in-a-word-document-then-create-internal-hyperlinks-to-t
    """
    tag = run._r
    deleted = len(run.text)
    run.text = ""
    body = document._body._body
    ids = body.xpath('//w:bookmarkStart/@w:id')
    if ids:
        id = int(ids[-1]) + 1
    else:
        id = 1
    start = docx.oxml.shared.OxmlElement('w:bookmarkStart')
    start.set(docx.oxml.ns.qn('w:id'), str(id))
    start.set(docx.oxml.ns.qn('w:name'), match.group(2))
    tag.append(start)
    end = docx.oxml.shared.OxmlElement('w:bookmarkEnd')
    end.set(docx.oxml.ns.qn('w:id'), str(id))
    end.set(docx.oxml.ns.qn('w:name'), match.group(2))
    tag.append(end)
    return deleted, False, "normal"

def linkImageToImage(para, run, match):
    link_url = match.group(4)
    if link_url.strip().startswith("file://"):
        path = link_url.strip()[7:]
        try:
            with open(path, "rb") as f:
                data = io.BytesIO(f.read())
        except Exception as e:
            print("Error opening file: ", e)
            data = None
    else:
        data = downloadImgData(link_url)
    if data is not None:
        text_len = len(run.text)
        run.text = ""
        run.add_picture(data, width=Cm(17.19))
        return text_len, False, "normal"
    return 0, False, "normal"

def setHighlight(para, run, match):
    run.font.highlight_color = WD_COLOR_INDEX.YELLOW
    return 0, False, "normal"

def setBold(para, run, match):
    run.bold = True
    return 0, False, "normal"

def setItalic(para, run, match):
    run.italic = True
    return 0, False, "normal"

def setStrike(para, run, match):
    run.font.strike = True
    return 0, False, "normal"

def setCode(para, run, match):
    try:
        run.style = code_style
    except ValueError as e:
        raise ValueError(f"Style for code is {code_style.name} and is of type PARAGRAPH WHERE A CHARACTER STYLE IS NEEDED") from e
    except AttributeError as e:
        raise ValueError(f"Style for code is {code_style.name} and is of type PARAGRAPH WHERE A CHARACTER STYLE IS NEEDED") from e
    
    return 0, False, "normal"

def delCar(para, run, match):
    ret = len(run.text)
    run.text = ""
    para.remove(run.element)
    return ret, True, "normal"

def transform_marker(paragraph, marker, func, content_regex=None):
    if content_regex is None:
        content_regex = r"[^"+re.escape(marker[0])+r"\n]*"
    marker = re.escape(marker)
    
    regex = r"(?<!\w)"+"("+marker+")("+content_regex+")("+marker+")"+r"(?!\w)"
    return transform_regex(paragraph, regex, (delCar, func, delCar))


def transform_regex(paragraph, regex, funcs, merge_runs=False):
    deletedCars = 0
    state = "normal"
    matched = False
    regex = re.compile(regex, re.MULTILINE)
    originalText = paragraph.text
    # find every iteration of marker+content+marker in paragraph
    for match in regex.finditer(paragraph.text):
        # get starting marker run index and ending marker run index
        matched = True
        positions = []
        core_pos = [x[0]-deletedCars for x in match.regs[1:]]
        end_pos = match.regs[-1][1]-deletedCars-1
        positions += core_pos # Get starting pos of match of each group
        positions.append(match.regs[0][1]-deletedCars)
        runs = getRunsIndexFromPositions(paragraph, positions)
        # find marker position in run and split (if needed) runs to have markers isolated in their own runs
        for run_pos in runs[::-1]:
            if run_pos is None:
                continue
            # Split runs if regex matched in the middle of a run
            run = paragraph.all_runs[run_pos[0]]
            if run_pos[1] != 0: # if not at the beginning of the run
                split_run_in_two(paragraph, run, run_pos[1])
        # merge runs if needed (for example for hyperlinks that can be split into many runs because of the markers)
        if merge_runs:
            # The end of a group is exclusive and may be past the last run.
            # Locate its last character instead of merging in the following text.
            starts = getRunsIndexFromPositions(paragraph, core_pos)
            last_chars = [end - deletedCars - 1 for _, end in match.regs[1:]]
            ends = getRunsIndexFromPositions(paragraph, last_chars)
            for start, end in zip(reversed(starts), reversed(ends)):
                if start is None or end is None or start[0] >= end[0]:
                    continue
                group = paragraph.all_runs[start[0]:end[0]+1]
                if any(isinstance(run.element.getparent(), CT_Hyperlink) for run in group):
                    continue
                for i in range(end[0], start[0], -1):
                    do_merge_runs(paragraph, i-1, i)

        runs_delimiters = [x[0] for x in getRunsIndexFromPositions(paragraph, core_pos) if x is not None] # recalculate runs index after splits
        last_run = getRunsIndexFromPositions(paragraph, [end_pos])[0]
        if last_run is not None:
            index_max_run = last_run[0]
        else:
            index_max_run = len(paragraph.all_runs)-1
                
        # apply transformation func on all runs found
        index_min_run = min(runs_delimiters) # run index of first marker matched
        #index_max_run = max(runs_delimiters) # run index of last marker matched
        runs_iterator = index_min_run
        initial_run_counter = runs_iterator
        current_core_pos = 0
        while initial_run_counter <= index_max_run:
            run = paragraph.all_runs[runs_iterator]
            func = funcs[current_core_pos]
            deleted_count, deleted_run, state = func(paragraph, run, match)
            if deleted_run:
                runs_iterator -= 1
            runs_iterator += 1
            initial_run_counter += 1
            deletedCars += deleted_count
            current_core_pos = runs_delimiters.index(initial_run_counter) if initial_run_counter in runs_delimiters else current_core_pos
    if matched:
        logger.debug(f"transform_regex: regex '{regex.pattern}' applied with funcs {funcs} on paragraph \n '-->{originalText}'\n<--{paragraph.text}'")        
    return state

def markdownHeaderToWordStyle(paragraph):
    for match in re.finditer(r"^[ \t]*(#{1,6}) (.+)\s*", paragraph.text, re.MULTILINE):
        rest = paragraph.text.replace(match.group(0), "").strip()
        if rest != "":
            insert_paragraph_after(paragraph, rest)
        paragraph.text = re.sub(r"^[ \t]*#{1,6} (.+)\s*", r"\1", match.group(0)).strip()
        headersize = len(match.group(1))
        header_style = styles.get(default_styles_names.get("Header"+str(headersize), "Heading "+str(headersize)), None)
        if header_style is not None:
            paragraph.style = header_style
        

def getRunsIndexFromPositions(paragraph, positions):
    r"""
    Returns a list of tuples (runIndex, positionInRun) for each caracter position in the list positions
    example:
        paragraph.text is "This is an *example* of a paragraph"
        runs look like this:
            [
                "This is an *e",
                "xample",
                "* of a pa",
                "ragraph"
            ]
        regex match on paragraph for \*example\* is (11, 20) 
        we want to know which run contains the 11th caracter  and the 20th caracter
        the 11th is in the run 0 at position 11 and the 20th is in the run 2 at position 1 (it's the space)
        so we return [(0,11), (2, 1)],
        2nd example:
        paragraph.text is "**This is bold text**"
        we want to match **.+**
        runs look like this:
        [
            "**This is bold text**"
        ]
        returns [(0, 0), (0, 20)]
        """
    countedLetters = 0
    prevCountedLetters = 0
    ret = [None] * len(positions)
    for i, run in enumerate(paragraph.all_runs):
        prevCountedLetters = countedLetters
        countedLetters += len(run.text)
        for j, pos in enumerate(positions):
            if prevCountedLetters <= pos and pos < countedLetters:
                ret[j] = (i,pos-prevCountedLetters)
    return ret

def fill_cell(document, cell, text, font_color=None, bg_color=None, bold=False, horizontal_align=None):
    """
    Fill a table's cell's background with a background color, a text and a font_color for this text
    Also sets the vertical alignement of every cell as centered.
        Args:
            cell: the cell we want to fill
            text: the text to be written inside the cell
        Optional Args:
            font_color: a new font color to use for this text at RGB format (docx rgb). Default is None
            bg_color: A backgroud color to use for the cell at hexa rgb format (FFFFFF is white) default is None.
                        The color is written in xml directly as python-docx does not give a function to do that.
    """
    while len(cell.paragraphs) > 0:
        delete_paragraph(cell.paragraphs[0])
    p = cell.add_paragraph(text)
    p = DocxParagraph(p._element, cell) # pylint: disable=protected-access
    p.style = styles["Cell"]
    cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    p.alignment = horizontal_align
    if p.all_runs:
        p.all_runs[0].bold = bold
        if font_color is not None:
            p.all_runs[0].font.color.rgb = font_color
    if bg_color is not None:
        shading_elm_1 = parse_xml((r'<w:shd {} w:fill="'+bg_color+r'"/>').format(nsdecls('w')))
        cell._tc.get_or_add_tcPr().append(shading_elm_1)  # pylint: disable=protected-access


def insertPageBreak(paragraph):
    run = paragraph.add_run()
    run.add_break(WD_BREAK.PAGE)

def move_table_after(table, paragraph):
    """
    Move a given table after a given paragraph
        Args:
            table: the table to move
            paragraph: the paragraph to put the table after.
    """
    tbl, p = table._tbl, paragraph._p  # pylint: disable=protected-access
    p.addnext(tbl)

def delete_paragraph(paragraph):
    """
    Delete a paragraph.
        Args:
            paragraph: the paragraph object to delete.
    """
    p = paragraph._element  # pylint: disable=protected-access
    try:
        p.getparent().remove(p)
    except Exception: # pylint: disable=broad-except
        print("No parent found for element "+str(p))
    p._p = p._element = None  # pylint: disable=protected-access


def downloadImgData(url):
    try:
        data = requests.get(url, timeout=3)
        if data.status_code != 200:
            return None
    except Exception as e:
        return None
    data = data.content
    data = io.BytesIO(data)
    return data


def set_hyperlink(paragraph, run, url, text, style):
    # This gets access to the document.xml.rels file and gets a new relation id value
    run.font.underline = True
    if style is not None:
        run.style = style
    else:
        run.font.color.rgb = RGBColor(0, 0, 255)
    part = paragraph.part
    r_id = part.relate_to(url, docx.opc.constants.RELATIONSHIP_TYPE.HYPERLINK, is_external=True)
    index_in_paragraph = paragraph._p.index(run.element)
    # Create the w:hyperlink tag and add needed values
    hyperlink = docx.oxml.shared.OxmlElement('w:hyperlink')
    hyperlink.set(docx.oxml.shared.qn('r:id'), r_id, )
    run.element.text = text
    hyperlink.append(run.element)
    paragraph._p[index_in_paragraph:index_in_paragraph] = [hyperlink]
    # Delete this if using a template that has the hyperlink style in it
    return hyperlink

def insert_paragraph_after(paragraph, text=None, style=None):
    """
    Insert a new paragraph after the given paragraph.
        Args:
            paragraph: the paragraph object after which the new paragraph will be created
        
        Optional Args:
            text: a string of text to write in the new paragraph, Default = None
            style: a style to be applied on the new paragraph, Default = None

        Returns:
            Returns a paragraph object for the new added paragraph
    """
    new_p = OxmlElement("w:p")
    paragraph._p.addnext(new_p)  # pylint: disable=protected-access
    new_para = DocxParagraph(new_p, paragraph._parent)  # pylint: disable=protected-access
    if text is not None:
        new_para.add_run(text)
    if style is not None:
        new_para.style = style
    return new_para


if __name__ == '__main__':
    res, msg = convertMarkdownInFile("examples/in_document.docx", "examples/out_document.docx" , {"Header":"Header"}, 
                                     image_modifier=['''<a:outerShdw blurRad="63500" sx="102000" sy="102000"
                                                algn="ctr" rotWithShape="0">
                                                <a:prstClr val="black">
                                                    <a:alpha val="40000" />
                                                </a:prstClr>
                                            </a:outerShdw>'''])
#     res, msg = markdownToWordFromString("""# H1 Header: Welcome to My Markdown Guide!

# ## H2 Header: Quick Overview
# Markdown is a lightweight markup language that you can use to add formatting elements to plaintext text documents. Created by John Gruber in 2004, Markdown is now one of the world’s most popular markup languages.

# ### H3 Header: What Markdown Can Do

# #### H4 Header: Formatting Text
# You can do numerous things with Markdown format, including:

# - **Bold** text
# - *Italic* text
# - **_Combined emphasis_**

# > **Note:** Markdown is not the same as Markup. They’re different, remember!

# #### H4 Header: Creating Lists

# ##### H5 Header: Unordered Lists
# - Item one
# - Item two
#   - Sub Item one
#   - Sub Item two

# ##### H5 Header: Ordered Lists
# 1. First item
# 2. Second item
#     1. Subitem
#     2. Subitem

# #### H4 Header: Adding Links and Images

# Here is a clickable link to [OpenAI](https://www.openai.com), the organization behind Assistant.

# Here is an image:

# [Alt text for image](https://via.placeholder.com/150)

# #### H4 Header: Inserting Code

# ```python
# # This is some Python code
# def say_hello(name):
#     print("Hello, " + name)
# ```

# ##### H5 Header: Inline Code
# You can also use inline `code` within your text.

# ### H3 Header: Using Blockquotes

# > Markdown uses email-style > characters for blockquoting.
# > It’s very handy for email mimicking."""
# , "examples/out_string.docx")
    if res:
        print("Success : output document path is "+msg)
    else:
        print("Error in document : "+msg)