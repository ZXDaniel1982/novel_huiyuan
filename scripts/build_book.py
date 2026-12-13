#!/usr/bin/env python3
"""把 chapters/ 下的章节按顺序合并成适合微信发送的成品。

输出：
  output/侯府回元_全本.txt    通用纯文本（任何设备都能打开）
  output/侯府回元_全本.docx   微信内可直接预览、可调字号
  output/侯府回元_全本.pdf    排版固定，长辈手机上阅读体验最好

用法：
  python3 scripts/build_book.py

生成 PDF 需要 WeasyPrint（pip install weasyprint）。
"""

from __future__ import annotations

import html
import re
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
CHAPTER_DIR = ROOT / "chapters"
OUT_DIR = ROOT / "output"

BOOK_TITLE = "侯府回元"
VOLUME_LABEL = "全本"

CN_DIGITS = {"零": 0, "一": 1, "二": 2, "两": 2, "三": 3, "四": 4,
             "五": 5, "六": 6, "七": 7, "八": 8, "九": 9}
CN_UNITS = {"十": 10, "百": 100, "千": 1000}


def cn_to_int(text: str) -> int:
    """把 一 / 十一 / 二十三 / 一百零五 这类中文数字转成整数。"""
    total, current = 0, 0
    for ch in text:
        if ch in CN_DIGITS:
            current = CN_DIGITS[ch]
        elif ch in CN_UNITS:
            unit = CN_UNITS[ch]
            if current == 0:
                current = 1
            total += current * unit
            current = 0
        else:
            raise ValueError(f"无法识别的中文数字: {text!r}")
    return total + current


def normalize_quotes(text: str) -> str:
    """把半角引号成对替换成中文全角引号，提升阅读观感。"""
    for straight, (opening, closing) in {'"': ("“", "”"), "'": ("‘", "’")}.items():
        out, is_open = [], True
        for ch in text:
            if ch == straight:
                out.append(opening if is_open else closing)
                is_open = not is_open
            else:
                out.append(ch)
        text = "".join(out)
    return text


def load_chapters() -> list[dict]:
    chapters = []
    for path in CHAPTER_DIR.glob("*.md"):
        m = re.match(r"^第(.+?)章\.md$", path.name)
        if not m:
            continue
        num = cn_to_int(m.group(1))
        text = path.read_text(encoding="utf-8").strip()
        lines = text.splitlines()
        title_line = lines[0].lstrip("#").strip()
        body = "\n".join(lines[1:]).strip()
        paragraphs = [normalize_quotes(p.strip()) for p in re.split(r"\n\s*\n", body) if p.strip()]
        chapters.append({
            "num": num,
            "title": title_line,          # 例如 “第一章 初入侯府”
            "paragraphs": paragraphs,
        })
    chapters.sort(key=lambda c: c["num"])
    if not chapters:
        raise SystemExit("没有找到任何章节")
    nums = [c["num"] for c in chapters]
    missing = sorted(set(range(1, max(nums) + 1)) - set(nums))
    if missing:
        print(f"提示：缺少第 {missing} 章")
    return chapters


def total_chars(chapters) -> int:
    return sum(len(p) for c in chapters for p in c["paragraphs"])


# ---------------------------------------------------------------- 纯文本

def build_txt(chapters, out: Path) -> None:
    chars = total_chars(chapters)
    buf = [BOOK_TITLE, "", f"第 1—{chapters[-1]['num']} 章", f"共 {len(chapters)} 章，约 {chars / 10000:.1f} 万字", ""]
    buf.append("目  录")
    buf.append("")
    for c in chapters:
        buf.append(f"  {c['title']}")
    buf.append("")
    for c in chapters:
        buf.append("")
        buf.append("=" * 24)
        buf.append("")
        buf.append(c["title"])
        buf.append("")
        for p in c["paragraphs"]:
            buf.append("　　" + p)
            buf.append("")
    out.write_text("\n".join(buf), encoding="utf-8")


# ---------------------------------------------------------------- DOCX（仅用标准库）

DOCX_CONTENT_TYPES = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
  <Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
</Types>"""

DOCX_RELS = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>
</Relationships>"""

DOCX_DOC_RELS = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>"""

DOCX_STYLES = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:docDefaults>
    <w:rPrDefault><w:rPr>
      <w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:eastAsia="宋体"/>
      <w:sz w:val="24"/><w:szCs w:val="24"/>
    </w:rPr></w:rPrDefault>
    <w:pPrDefault><w:pPr>
      <w:spacing w:line="360" w:lineRule="auto"/>
    </w:pPr></w:pPrDefault>
  </w:docDefaults>
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal">
    <w:name w:val="Normal"/><w:qFormat/>
  </w:style>
  <w:style w:type="paragraph" w:styleId="BookTitle">
    <w:name w:val="Book Title"/><w:basedOn w:val="Normal"/><w:qFormat/>
    <w:pPr><w:jc w:val="center"/><w:spacing w:before="3600" w:after="480"/></w:pPr>
    <w:rPr><w:rFonts w:eastAsia="黑体"/><w:b/><w:sz w:val="52"/></w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Subtitle">
    <w:name w:val="Subtitle"/><w:basedOn w:val="Normal"/><w:qFormat/>
    <w:pPr><w:jc w:val="center"/><w:spacing w:after="240"/></w:pPr>
    <w:rPr><w:sz w:val="28"/></w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Heading1">
    <w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/>
    <w:pPr><w:pageBreakBefore/><w:jc w:val="center"/>
      <w:spacing w:before="1200" w:after="720"/><w:outlineLvl w:val="0"/></w:pPr>
    <w:rPr><w:rFonts w:eastAsia="黑体"/><w:b/><w:sz w:val="36"/></w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="BodyText">
    <w:name w:val="Body Text"/><w:basedOn w:val="Normal"/><w:qFormat/>
    <w:pPr>
      <w:ind w:firstLineChars="200" w:firstLine="480"/>
      <w:spacing w:line="400" w:lineRule="auto" w:after="0"/>
      <w:jc w:val="both"/>
    </w:pPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="TocLine">
    <w:name w:val="TOC Line"/><w:basedOn w:val="Normal"/><w:qFormat/>
    <w:pPr><w:spacing w:line="360" w:lineRule="auto"/></w:pPr>
  </w:style>
</w:styles>"""

DOCX_CORE = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties"
 xmlns:dc="http://purl.org/dc/elements/1.1/">
  <dc:title>{html.escape(BOOK_TITLE)}</dc:title>
</cp:coreProperties>"""


def docx_para(text: str, style: str) -> str:
    return (f'<w:p><w:pPr><w:pStyle w:val="{style}"/></w:pPr>'
            f'<w:r><w:t xml:space="preserve">{html.escape(text)}</w:t></w:r></w:p>')


def build_docx(chapters, out: Path) -> None:
    chars = total_chars(chapters)
    body = [
        docx_para(BOOK_TITLE, "BookTitle"),
        docx_para(f"第 1—{chapters[-1]['num']} 章", "Subtitle"),
        docx_para(f"共 {len(chapters)} 章 · 约 {chars / 10000:.1f} 万字", "Subtitle"),
        docx_para("目  录", "Heading1"),
    ]
    for c in chapters:
        body.append(docx_para(c["title"], "TocLine"))
    for c in chapters:
        body.append(docx_para(c["title"], "Heading1"))
        for p in c["paragraphs"]:
            body.append(docx_para(p, "BodyText"))

    document = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        "<w:body>" + "".join(body) +
        '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/>'
        '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" '
        'w:header="851" w:footer="992" w:gutter="0"/></w:sectPr>'
        "</w:body></w:document>"
    )

    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", DOCX_CONTENT_TYPES)
        z.writestr("_rels/.rels", DOCX_RELS)
        z.writestr("word/document.xml", document)
        z.writestr("word/_rels/document.xml.rels", DOCX_DOC_RELS)
        z.writestr("word/styles.xml", DOCX_STYLES)
        z.writestr("docProps/core.xml", DOCX_CORE)


# ---------------------------------------------------------------- PDF / HTML

PAGE_CSS = """
@page {
  size: A5;
  margin: 17mm 16mm 17mm;
  @bottom-center {
    content: counter(page);
    font-family: "Noto Serif CJK SC", serif;
    font-size: 8.5pt;
    color: #888;
  }
}
@page cover {
  margin: 0;
  @bottom-center { content: none; }
}
@page toc {
  @bottom-center { content: none; }
}
html { font-family: "Noto Serif CJK SC", "Songti SC", serif; }
body { margin: 0; color: #111; }
.cover {
  page: cover;
  height: 210mm;
  padding-top: 62mm;
  box-sizing: border-box;
  text-align: center;
  page-break-after: always;
}
.cover .book-title {
  font-size: 30pt;
  font-weight: 700;
  letter-spacing: 0.06em;
  margin: 0 0 10mm;
  bookmark-level: none;
}
.cover .meta { font-size: 11pt; color: #555; margin: 2mm 0; }
.toc {
  page: toc;
  page-break-after: always;
}
.toc h1 {
  font-size: 18pt;
  text-align: center;
  margin: 3mm 0 6mm;
  font-weight: 700;
  bookmark-level: none;
}
.toc ul {
  list-style: none;
  margin: 0;
  padding: 0;
  columns: 2;
  column-gap: 8mm;
  font-size: 9pt;
  line-height: 1.7;
}
.toc li { margin: 0; break-inside: avoid; }
.toc a { color: #111; text-decoration: none; }
.toc a::after {
  content: leader('.') target-counter(attr(href), page);
  color: #666;
}
.chapter { page-break-before: always; }
.chapter h1 {
  font-size: 17pt;
  font-weight: 700;
  text-align: center;
  margin: 28mm 0 9mm;
  bookmark-level: 1;
}
.chapter p {
  font-size: 10.5pt;
  line-height: 1.78;
  text-align: justify;
  text-indent: 2em;
  margin: 0 0 0.45em;
  orphans: 2;
  widows: 2;
  hyphens: none;
}
"""


def build_html(chapters) -> str:
    chars = total_chars(chapters)
    parts = [
        '<!DOCTYPE html><html lang="zh-CN"><head><meta charset="utf-8">',
        f"<title>{html.escape(BOOK_TITLE)}</title>",
        f"<style>{PAGE_CSS}</style></head><body>",
        '<section class="cover">',
        f'<h1 class="book-title">{html.escape(BOOK_TITLE)}</h1>',
        f'<p class="meta">第 1—{chapters[-1]["num"]} 章</p>',
        f'<p class="meta">共 {len(chapters)} 章 · 约 {chars / 10000:.1f} 万字</p>',
        "</section>",
        '<section class="toc"><h1>目　录</h1><ul>',
    ]
    for c in chapters:
        parts.append(
            f'<li><a href="#ch{c["num"]}">{html.escape(c["title"])}</a></li>'
        )
    parts.append("</ul></section>")
    for c in chapters:
        parts.append(f'<section class="chapter" id="ch{c["num"]}">')
        parts.append(f'<h1>{html.escape(c["title"])}</h1>')
        for p in c["paragraphs"]:
            parts.append(f"<p>{html.escape(p)}</p>")
        parts.append("</section>")
    parts.append("</body></html>")
    return "".join(parts)


def build_pdf(chapters, out: Path) -> None:
    from weasyprint import HTML

    document = HTML(string=build_html(chapters), base_url=str(ROOT)).render()
    document.write_pdf(str(out))


def main() -> None:
    OUT_DIR.mkdir(exist_ok=True)
    chapters = load_chapters()
    print(f"共 {len(chapters)} 章，{total_chars(chapters)} 字")

    txt_path = OUT_DIR / f"{BOOK_TITLE}_{VOLUME_LABEL}.txt"
    build_txt(chapters, txt_path)
    print("已生成", txt_path.relative_to(ROOT))

    docx_path = OUT_DIR / f"{BOOK_TITLE}_{VOLUME_LABEL}.docx"
    build_docx(chapters, docx_path)
    print("已生成", docx_path.relative_to(ROOT))

    pdf_path = OUT_DIR / f"{BOOK_TITLE}_{VOLUME_LABEL}.pdf"
    build_pdf(chapters, pdf_path)
    print("已生成", pdf_path.relative_to(ROOT))


if __name__ == "__main__":
    main()
