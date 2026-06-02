# epub2docx

Turn an EPUB into a Word document a student can read and annotate. The script runs the EPUB through `pandoc`, then post-processes the DOCX with `python-docx` to add real heading styles, line numbers, mirror margins with room for marginalia, page breaks at every chapter, and a per-chapter split.

## Why

Pandoc on its own produces a DOCX that's mostly text on a page. A teacher hands that to a class and the students have nothing to anchor citations against, no margin to write in, and no way to assign "read chapters 4 to 6 by Tuesday" without flipping through 200 pages of unbroken text. This script fixes all of that, and also splits the book into one DOCX per chapter so individual readings can be distributed without hand-editing.

## Requirements

- `pandoc` (`brew install pandoc`)
- `uv` (`brew install uv`). The Python dependencies are declared inline in the script via PEP 723 metadata, so `uv` resolves them on first run. Nothing else to install.

## Usage

```bash
# single book
./convert.py -i "1984 (George Orwell).epub"

# whole library, recursing into subfolders, skipping any already converted
./convert.py -i "~/Literature/"

# force a redo
./convert.py -i "1984.epub" --force

# bigger body type for younger readers
./convert.py -i book.epub --size 14
```

For each EPUB, the script produces:

1. `BookName.docx`, the full book.
2. `BookName - chapters/`, a folder with one DOCX per chapter and an `index.md` listing chapter titles with word counts and rough reading times.

Outputs land next to the source EPUB by default. Use `-o` to send them elsewhere.

## What ends up in the output

- **Real heading styles.** InDesign-generated EPUBs (the most common kind for trade-published novels) use `<p class="Heading-1">` instead of real `<h1>` tags. The script rewrites those before handing the EPUB to `pandoc`, so the resulting DOCX has a proper navigation pane, a working Word TOC, and chapters that the rest of the pipeline can act on.
- **Line numbers, every 5 lines, restarting at each chapter.** A whole-book counter would run into the tens of thousands and be useless for citing passages. Per-chapter counters let a student say "Part Two, Chapter 3, line 12" without ambiguity.
- **Mirror margins.** 1 inch on the inside (binding) and 1.75 inches on the outside. Printed double-sided, the wide margin is always on the outer edge of each page, regardless of side. Pass `--no-mirror-margins` for a flat layout instead.
- **Page break before every Part and Chapter.** Each chapter starts on a fresh page with line numbers reset to 1.
- **Running header.** A centered header at the top of each page shows the current Part and Chapter, populated by Word's `STYLEREF` field so it updates as the reader scrolls.
- **Roman page numbers on front matter, arabic from the first chapter.** The title page and TOC are paginated i, ii, iii; the body restarts at 1.
- **Per-chapter files named with word count.** `04 Part One - Chapter 4 (3,460 words, 14 min).docx`. The leading number keeps Finder sort order correct; the word count and reading time help with assigning reading by length.
- **Cleanups.** InDesign drop-cap `<span>` wrappers are unwrapped so the first word reads as one piece. Pandoc's cover-image paragraph and leading blank paragraphs get stripped. Word's "this document contains fields that may refer to other files" prompt is suppressed, so the file opens silently.

## Flags

```
-i, --input             one or more EPUB files, or directories of EPUBs (recursive)
-o, --output            output directory; defaults to writing next to each EPUB
    --font              serif font (default: Georgia)
    --size              body font size in points (default: 12)
    --chapter-level     force section breaks at heading levels 1, 2, or 3
    --no-mirror-margins use flat margins (1.25" left, 1.75" right)
    --force             reconvert even if the output DOCX is newer than the EPUB
```

## License

MIT. See [LICENSE](LICENSE).
