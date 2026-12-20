# DeckParse

A local Python CLI for turning PPTX and PDF files into a reading outline. Built around a rehearsal question: **which slide does the speaker actually see after a hidden slide?**

[Sample deck](examples/garden.pptx) · [Matching PDF](examples/parallel.pdf) · [Parsed JSON](examples/outline.json)

## Run

```sh
python3 -m venv .venv
source .venv/bin/activate
python -m pip install .
deckparse examples/garden.pptx --format md
deckparse examples/garden.pptx --notes --hidden --assets extracted
deckparse examples/garden.pptx --compare examples/parallel.pdf
python -m unittest -v
```

The comparison prints one JSON tuple per visible pair. The sample returns [1,1,1.0], [3,2,1.0] and [4,3,1.0]. The first number is the original slide position, the second the PDF page and the third a case-insensitive title similarity from zero to one. A missing title yields null. The comparison follows visible order, so an insertion shifts later pairs.

## Design

- PPTX preserves source numbering. Named sections use slide IDs. A section-header layout provides a fallback. The walker descends into grouped shapes and records text, tables, embedded picture names and supported chart series.
- Hidden slides and speaker notes are opt-in. Review the output before sharing, especially original embedded pictures which may extend beyond visible crops. Use an empty directory for extraction. Existing files are never overwritten.
- PDF uses the first extracted line as a candidate title. Scanned pages with no text get a review flag. PDF layout, embedded assets and OCR are outside this reader.
- JSON preserves structure. Markdown is a reading view. The sample deck and short PDF are synthetic. Rebuild them with make_sample.py after installing reportlab.

Requires Python 3.10+. Uses python-pptx, including internal XML access for section metadata, and pypdf. Test with trusted local documents.
