# 作者：FanZhen Meng(Ivan)  mail: yzmeng1688@gmail.com
# 代码功能：在独立进程中生成、读取和验证 Office 文档与 PDF，不接收项目路径。
# 开发时间：2026-12-24
# 更新时间：2026-12-24
import base64
from copy import deepcopy
import io
import json
import re
import sys
import zipfile


def replace_office_text(kind, stream, before, content):
    """只改匹配的 XML 部件，保留未选中的包成员、关系和格式。"""
    from lxml import etree
    patterns = {"docx": r"word/document\.xml", "pptx": r"ppt/slides/slide[0-9]+\.xml",
                "xlsx": r"xl/worksheets/sheet[0-9]+\.xml"}
    parser = etree.XMLParser(resolve_entities=False, no_network=True)
    matches = []
    with zipfile.ZipFile(stream) as package:
        names = package.namelist()
        if len(names) != len(set(names)) or not before:
            raise ValueError()
        shared = []
        if kind == "xlsx" and "xl/sharedStrings.xml" in names:
            table = etree.fromstring(package.read("xl/sharedStrings.xml"), parser)
            shared = list(table)
        for name in names:
            if not re.fullmatch(patterns[kind], name):
                continue
            root = etree.fromstring(package.read(name), parser)
            if kind == "xlsx":
                for cell in root.iterfind(".//{*}c"):
                    if cell.find("{*}f") is not None:
                        continue
                    if cell.get("t") == "s":
                        index = int(cell.findtext("{*}v"))
                        if index < 0 or index >= len(shared):
                            raise ValueError()
                        # 转成仅该单元格使用的内联富文本，其他引用同一共享串的单元格保持原样。
                        entry = deepcopy(shared[index])
                        for node in entry.iterfind(".//{*}t"):
                            if before in (node.text or ""):
                                matches.append((name, root, node, node.text, (cell, entry)))
                    else:
                        for node in cell.iterfind(".//{*}t"):
                            if before in (node.text or ""):
                                matches.append((name, root, node, node.text, False))
            else:
                for node in root.iterfind(".//{*}t"):
                    if before in (node.text or ""):
                        matches.append((name, root, node, node.text, False))
        if len(matches) != 1 or matches[0][3].count(before) != 1:
            raise ValueError()
        name, root, node, value, shared_cell = matches[0]
        if shared_cell:
            cell, entry = shared_cell
            cell.remove(cell.find("{*}v"))
            cell.set("t", "inlineStr")
            entry.tag = "{%s}is" % etree.QName(cell).namespace
            cell.append(entry)
        node.text = value.replace(before, content)
        node.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        output = io.BytesIO()
        with zipfile.ZipFile(output, "w") as edited:
            edited.comment = package.comment
            for entry in package.infolist():
                edited.writestr(entry, etree.tostring(root, encoding="UTF-8")
                                if entry.filename == name else package.read(entry))
        return output.getvalue()


def render(kind, source, action, content, before):
    """按文档类型选择编辑对象，更新前校验唯一命中的旧内容。"""
    stream = io.BytesIO(source)
    output = io.BytesIO()
    if source and kind != "pdf":
        with zipfile.ZipFile(stream) as package:
            if sum(entry.file_size for entry in package.infolist()) > 32 << 20:
                raise ValueError()
        stream.seek(0)
        if action == "update":
            return replace_office_text(kind, stream, before, content)
    if kind == "pdf":
        if action == "read":
            from pypdf import PdfReader
            return "\n".join(page.extract_text() for page in PdfReader(stream).pages)
        from reportlab.pdfbase import pdfmetrics
        from reportlab.pdfbase.cidfonts import UnicodeCIDFont
        from reportlab.pdfgen.canvas import Canvas
        pdfmetrics.registerFont(UnicodeCIDFont("STSong-Light"))
        canvas = Canvas(output, pagesize=(595, 842))
        y = 795
        for line in content.split("\n"):
            segment = ""
            for char in line:
                if pdfmetrics.stringWidth(segment + char, "STSong-Light", 12) > 505:
                    canvas.setFont("STSong-Light", 12)
                    canvas.drawString(44, y, segment)
                    y -= 18
                    if y < 44:
                        canvas.showPage()
                        y = 795
                    segment = ""
                segment += char
            canvas.setFont("STSong-Light", 12)
            canvas.drawString(44, y, segment)
            y -= 18
            if y < 44:
                canvas.showPage()
                y = 795
        canvas.save()
        return output.getvalue()
    if kind == "docx":
        from docx import Document
        doc = Document(stream) if source else Document()
        if action == "create":
            for line in content.split("\n"):
                doc.add_paragraph(line)
        paragraphs = list(doc.paragraphs)
        for table in doc.tables:
            for row in table.rows:
                for cell in row.cells:
                    paragraphs.extend(cell.paragraphs)
        objects = [run for p in paragraphs for run in p.runs]
    elif kind == "pptx":
        from pptx import Presentation
        doc = Presentation(stream) if source else Presentation()
        if action == "create":
            slide = doc.slides.add_slide(doc.slide_layouts[1])
            title, _, body = content.partition("\n")
            slide.shapes.title.text = title
            slide.placeholders[1].text = body
        objects = [run for slide in doc.slides for shape in slide.shapes if shape.has_text_frame
                   for p in shape.text_frame.paragraphs for run in p.runs]
    elif kind == "xlsx":
        from openpyxl import Workbook, load_workbook
        doc = load_workbook(stream) if source else Workbook()
        if action == "create":
            for row, line in enumerate(content.split("\n"), 1):
                for column, value in enumerate(line.split("\t"), 1):
                    cell = doc.active.cell(row, column, value)
                    cell.data_type = "s"
        objects = []
        for sheet in doc.worksheets:
            if sheet.max_row * sheet.max_column > 100000:
                raise ValueError()
            objects.extend(cell for row in sheet.iter_rows() for cell in row if cell.value is not None)
    else:
        raise ValueError()
    field = "value" if kind == "xlsx" else "text"
    if action == "read":
        return "\n".join(str(getattr(obj, field)) for obj in objects)
    doc.save(output)
    return output.getvalue()


def main():
    # Qt 管道固定传递 UTF-8，Windows 控制台代码页不参与解码。
    request = json.load(sys.stdin.buffer)
    source = base64.b64decode(request["source"], validate=True)
    kind, action = request["kind"], request["action"]
    result = render(kind, source, action, request["content"], request["before"])
    if isinstance(result, bytes):
        if not result or len(result) > 2 << 20:
            raise ValueError()
        # 写入之前用对应阅读接口重新打开，确认文件结构有效。
        render(kind, result, "read", "", "")
        result = base64.b64encode(result).decode("ascii")
    elif len(result) > 60000:
        raise ValueError()
    print(json.dumps(result))


if __name__ == "__main__":
    try:
        main()
    except ImportError:
        sys.exit(2)
    except Exception:
        sys.exit(3)
