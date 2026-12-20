"""Build a reading outline from PowerPoint or PDF."""
from pathlib import Path
import argparse
import json
import re


def powerpoint(path, hidden, notes, assets):
    from pptx import Presentation
    from pptx.enum.shapes import MSO_SHAPE_TYPE as Shape

    deck = Presentation(path)
    sections = {}
    for node in deck.part._element.xpath(".//*[local-name()='section']"):
        for item in node.xpath(".//*[local-name()='sldId']"):
            sections[item.get("id")] = node.get("name")

    def shapes(group):
        for shape in group:
            if shape.shape_type == Shape.GROUP:
                yield from shapes(shape.shapes)
            else:
                yield shape

    section = None
    for page, slide in enumerate(deck.slides, 1):
        private = slide._element.get("show") in {"0", "false", "off"}
        title = slide.shapes.title
        heading = title.text.strip() if title is not None else ""
        if re.search(r"section|章节|节标题", slide.slide_layout.name, re.I) and heading:
            section = heading
        current = sections.get(str(slide.slide_id), section)
        if private and not hidden:
            continue
        result = dict(page=page, title=heading, section=current, hidden=private,
                      paragraphs=[], tables=[], charts=[], images=[])
        for j, shape in enumerate(shapes(slide.shapes), 1):
            if title is not None and title.shape_id == shape.shape_id:
                continue
            if shape.has_text_frame and shape.text.strip():
                result["paragraphs"].append(shape.text.strip())
            if shape.has_table:
                result["tables"].append([[c.text for c in r.cells] for r in shape.table.rows])
            if shape.has_chart:
                chart = shape.chart
                result["charts"].append(dict(
                    title=chart.chart_title.text_frame.text if chart.has_title and chart.chart_title.has_text_frame else "",
                    series=[dict(name=s.name, values=list(s.values) if hasattr(s, "values") else None)
                            for s in chart.series]))
            if shape.shape_type == Shape.PICTURE:
                image = shape.image
                name = f"slide-{page}-{j}." + re.sub("[^a-z0-9]", "", image.ext.lower())
                if assets:
                    with (assets / name).open("xb") as f:
                        f.write(image.blob)
                result["images"].append(name)
        if notes and slide.has_notes_slide:
            field = slide.notes_slide.notes_text_frame
            result["notes"] = field.text if field else ""
        yield result


def pdf(path):
    from pypdf import PdfReader
    for i, page in enumerate(PdfReader(path).pages, 1):
        lines = [s.strip() for s in page.extract_text().splitlines() if s.strip()]
        yield dict(page=i, title=lines[0] if lines else "", paragraphs=lines[1:],
                   needs_review=not lines, title_source="first text line" if lines else None)


def parse(path, hidden=False, notes=False, assets=None):
    path = Path(path)
    suffix = path.suffix.lower()
    if suffix == ".pdf":
        pages = list(pdf(path))
    elif suffix == ".pptx":
        if assets:
            assets.mkdir(parents=True, exist_ok=True)
        pages = list(powerpoint(path, hidden, notes, assets))
    else:
        raise ValueError("Choose a PDF or PPTX file")
    return dict(file=path.name, count=len(pages), pages=pages)


def markdown(deck):
    from html import escape
    def plain(text):
        return re.sub(r'([\\*#_\[\]!|<>\x60])', r'\\\1', escape(text, quote=False))
    lines = ["# " + plain(deck["file"])]
    for p in deck["pages"]:
        label = p["title"] or ("Check source image" if p.get("needs_review") else "Untitled")
        lines.append(f"## {p['page']} · " + plain(label))
        if p.get("section"):
            lines.append("Section · " + plain(p["section"]))
        lines.extend(map(plain, p["paragraphs"]))
        for table in p.get("tables", []):
            lines.append("\n".join(" · ".join(map(plain, r)) for r in table))
        for chart in p.get("charts", []):
            lines.append(plain(json.dumps(chart, ensure_ascii=False)))
        lines.extend(map(plain, p.get("images", [])))
        if p.get("notes"):
            lines.append("**Notes** " + plain(p["notes"]))
    return "\n\n".join(lines)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("deck", type=Path)
    parser.add_argument("--format", choices=["json", "md"], default="json")
    parser.add_argument("--hidden", action="store_true", help="Include hidden PPTX slides")
    parser.add_argument("--notes", action="store_true", help="Include speaker notes")
    parser.add_argument("--assets", type=Path, help="Extract PPTX pictures to this folder")
    parser.add_argument("--compare", type=Path, help="Compare visible page titles with another deck")
    args = parser.parse_args()
    doc = parse(args.deck, args.hidden, args.notes, args.assets)
    if args.compare:
        from itertools import zip_longest
        from difflib import SequenceMatcher
        other = parse(args.compare, args.hidden)
        for a, b in zip_longest(doc["pages"], other["pages"], fillvalue={}):
            x, y = [s.get("title", "").strip().casefold() for s in (a, b)]
            print(json.dumps([a.get("page"), b.get("page"),
                              round(SequenceMatcher(None, x, y).ratio(), 3) if x and y else None]))
    else:
        print(markdown(doc) if args.format == "md" else json.dumps(doc, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
