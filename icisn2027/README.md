# ICISN 2027 paper (Springer LNNS)

The English paper for ICISN 2027 (7th International Conference on Intelligent Systems and
Networks, Hải Phòng, 20–21 March 2027; proceedings in Springer's Lecture Notes in Networks and
Systems). It is built as a Word file on the teacher's version, so it keeps that file's Springer
proceedings layout: A4 with a 12.2 × 19.3 cm text area, Times New Roman, the LNCS styles and the
equations. Figure 1 and the tables' rules, alignment and spacing follow Springer's author guidelines.

| Path | What it is |
|---|---|
| `template/teacher_vi.docx` | The teacher's Vietnamese version, unchanged. Every build starts from it. |
| `src/paper_vi.txt` | The teacher's text as a block source, written from the template by `docx_to_source.py`. |
| `src/paper_en.txt` | The English paper, put into English block by block from the teacher's text. |
| `figures/` | Figure 1 as `fig1.svg` and, for older programs, `fig1.png` (1200 dpi), both drawn by `make_figure1.py`. |
| `make.py` | Builds everything with one command. `requirements.txt` lists the two Python packages it needs. |
| `tools/` | The build and the checks (below); `compare_docx.py` checks two Word files element by element. |
| `build/` | Generated `.docx` and `.pdf` files (not committed). |

## Build it

You need Python 3.9 or later and git. The commands are the same on Windows, macOS and Linux (type
`python3` where `python` is not found).

    git clone -b main_ICISN2027 https://github.com/phananh85327/paper_v2.git
    cd paper_v2
    python -m pip install -r icisn2027/requirements.txt
    python icisn2027/make.py

`make.py` builds `icisn2027/build/paper_en.docx`, checks that every number in the text has a value,
and makes the PDF:

- **On Windows with Word**, Word itself makes the PDF, and the page count shown is Word's own.
- **Elsewhere**, LibreOffice makes it. On Debian or Ubuntu, install these packages once:
  `sudo apt-get install --no-install-recommends libreoffice-writer libreoffice-math hyphen-en-us`.
  Without `libreoffice-math` the PDF shows no equations. Without `hyphen-en-us` the text runs about
  13 lines longer than in Word.
- **With neither**, the Word file is still built. Open it and save it as PDF.

Close `paper_en.docx` and `paper_en.pdf` before building again, as Windows locks open files.

## Single tools (run from the repository root)

    python icisn2027/tools/build_docx.py icisn2027/src/paper_en.txt icisn2027/build/paper_en.docx --ties --page-numbers --numbers numbers.tex numbers_check.tex numbers_v3.tex
    python icisn2027/tools/to_pdf.py icisn2027/build/paper_en.docx
    python icisn2027/tools/check_numbers.py icisn2027/src/paper_en.txt --numbers numbers.tex numbers_check.tex numbers_v3.tex
    python icisn2027/tools/progress.py icisn2027/src/paper_en.txt

`build_docx.py` replaces the template's body block by block and sets the file's title and author from
the source. With `--ties` it also keeps names and numbers such as "HAN + LMSPS", "*M* = 4" and
"Table 2" on one line. `check_numbers.py` checks that every number placeholder exists and lists every
number typed into the text with the values it matches. `progress.py` lists any block still in
Vietnamese. `docx_to_source.py` writes a Word file as a block source, for a new version from the
teacher.

Only when Figure 1 changes (needs `fonttools`, `Pillow`, and Liberation Sans or Arial):

    python icisn2027/tools/make_figure1.py --numbers numbers.tex numbers_check.tex numbers_v3.tex

## Source format

Each block starts with `::<style>`, the Word style of the template (`papertitle`, `author`,
`address`, `abstract`, `keywords`, `heading1`, `heading2`, `p1a`, `Normal`, `figurecaption`,
`tablecaption`, `acknowlegments`, `referenceitem`), and its text follows on the next lines.
Figures, equations and tables are `::figure copy=N`, `::equation copy=N` and `::table copy=N`,
followed by one line per table row with cells separated by ` | `. `::figure image=P` puts in a new
figure, and `align=` gives a table Springer's three rules. Inline: `**bold**`, `*italic*`, `^{sup}`, `_{sub}`.
`tools/docxsrc.py` describes every option.

Numbers are never typed into the English text: `{v:key}` prints the value of `key` from the
numbers files (`numbers.tex`, `numbers_check.tex`, `numbers_v3.tex`, the ones paper_v2 uses) and
`{vt:key}` prints it without trailing zeros.

## Rules for this build

- The teacher's structure and framing stay; the English wording follows paper_v2 wherever a
  passage matches, and every number comes from the numbers files.
- As the teacher asked on 23 December 2026, headings are in sentence case, the running text has no
  bold and every page has a number at its foot. Springer corrects the capitals of headings and sets
  the final page numbers itself.
- ICISN accepts at most 10 pages. The longer text from before the final cuts is in commit ef2dcce.
- `build_docx.py` on `src/paper_vi.txt` reproduces the teacher's file exactly (checked element by
  element and page by page), so any change in the English build comes from the English source and
  the layout options set in it.
