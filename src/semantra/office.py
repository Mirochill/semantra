import re
import zipfile
import xml.etree.ElementTree as ET


class OfficeContent:
    def __init__(self, rawtext, filename):
        self.rawtext = rawtext
        self.filename = filename
        self.filetype = "text"


def get_office_content(filename):
    if filename.endswith(".docx"):
        rawtext = get_docx_text(filename)
    elif filename.endswith(".pptx"):
        rawtext = get_pptx_text(filename)
    else:
        raise ValueError(f"Unsupported Office file: {filename}")
    return OfficeContent(rawtext, filename)


def get_docx_text(filename):
    with zipfile.ZipFile(filename) as docx:
        return get_xml_text(docx.read("word/document.xml"))


def get_pptx_text(filename):
    with zipfile.ZipFile(filename) as pptx:
        slide_names = [
            name
            for name in pptx.namelist()
            if re.match(r"ppt/slides/slide[0-9]+\.xml$", name)
        ]
        slide_names.sort(key=slide_sort_key)
        return "\n\n".join(get_xml_text(pptx.read(name)) for name in slide_names)


def slide_sort_key(name):
    return int(re.search(r"slide([0-9]+)\.xml$", name).group(1))


def get_xml_text(xml_bytes):
    root = ET.fromstring(xml_bytes)
    paragraphs = []
    for paragraph in root.iter():
        if get_local_name(paragraph.tag) != "p":
            continue
        text = "".join(
            node.text or ""
            for node in paragraph.iter()
            if get_local_name(node.tag) == "t"
        )
        if text.strip():
            paragraphs.append(text)
    return "\n".join(paragraphs)


def get_local_name(tag):
    return tag.rsplit("}", 1)[-1]
