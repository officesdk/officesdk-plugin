"""Add initial plain-text paragraphs to the chosen new-document template."""
import io
import sys
import zipfile
from xml.dom import Node, minidom

WORD = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
XML = "http://www.w3.org/XML/1998/namespace"
PART = "word/document.xml"


def direct_elements(parent, name):
    return [item for item in parent.childNodes
            if item.nodeType == Node.ELEMENT_NODE and item.namespaceURI == WORD
            and item.localName == name]


def new_document(source, content):
    output = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(source)) as template, zipfile.ZipFile(output, "w") as target:
        xml = minidom.parseString(template.read(PART))
        body = xml.getElementsByTagNameNS(WORD, "body").item(0)
        if body is None:
            raise ValueError("The selected template has no Word document body.")
        prefix = body.prefix + ":" if body.prefix else ""
        section = next(iter(direct_elements(body, "sectPr")), None)
        children = [node for node in body.childNodes if node.nodeType == Node.ELEMENT_NODE and node != section]
        reusable = None
        if len(children) == 1 and children[0] in direct_elements(body, "p"):
            if all(node.nodeType != Node.ELEMENT_NODE or node in direct_elements(children[0], "pPr")
                   for node in children[0].childNodes):
                reusable = children[0]
        paragraphs = content.split("\n")
        for index, line in enumerate(paragraphs):
            paragraph = reusable if index == 0 and reusable is not None else xml.createElementNS(WORD, prefix + "p")
            if paragraph.parentNode is None:
                body.insertBefore(paragraph, section)
            run = xml.createElementNS(WORD, prefix + "r")
            text = xml.createElementNS(WORD, prefix + "t")
            text.setAttributeNS(XML, "xml:space", "preserve")
            text.appendChild(xml.createTextNode(line))
            run.appendChild(text)
            paragraph.appendChild(run)
        for entry in template.infolist():
            target.writestr(entry, xml.toxml(encoding="UTF-8") if entry.filename == PART else template.read(entry))
        target.comment = template.comment
    data = output.getvalue()
    with zipfile.ZipFile(io.BytesIO(data)) as verified:
        if verified.testzip() is not None:
            raise ValueError("The generated Word file failed its archive check.")
        doc = minidom.parseString(verified.read(PART))
        body = doc.getElementsByTagNameNS(WORD, "body").item(0)
        actual = ["".join(n.data for value in p.getElementsByTagNameNS(WORD, "t")
                          for n in value.childNodes if n.nodeType == Node.TEXT_NODE)
                  for p in direct_elements(body, "p")]
        if actual[-len(paragraphs):] != paragraphs:
            raise ValueError("The initial paragraphs failed verification.")
    return data


if __name__ == "__main__":
    if sys.argv[1:2] == ["--verify"]:
        expected = sys.stdin.buffer.read().decode("utf-8")
        with zipfile.ZipFile(sys.argv[2]) as saved:
            body = minidom.parseString(saved.read(PART)).getElementsByTagNameNS(WORD, "body").item(0)
            actual = ["".join("".join(n.data for n in run.childNodes if n.nodeType == Node.TEXT_NODE)
                              if run.localName == "t" else "\t"
                              for run in p.getElementsByTagName("*")
                              if run.namespaceURI == WORD and run.localName in ("t", "tab"))
                      for p in direct_elements(body, "p")]
        lines = expected.split("\n") if expected else []
        if expected and not any(actual[i:i + len(lines)] == lines for i in range(len(actual) - len(lines) + 1)):
            sys.exit(1)
        sys.exit(0)
    size = int.from_bytes(sys.stdin.buffer.read(4), "big")
    if not 0 < size <= 1048576:
        raise ValueError("Unsupported initial content size.")
    text = sys.stdin.buffer.read(size).decode("utf-8", errors="strict")
    sys.stdout.buffer.write(new_document(sys.stdin.buffer.read(), text))
