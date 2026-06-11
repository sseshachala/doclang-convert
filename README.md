# doclang-convert

Convert DOCX, PDF, and Markdown files to/from [DocLang](https://github.com/doclang-project/doclang) (`.dclg.xml`) format.

## Install

```bash
pip install doclang-convert
```

## Usage

```bash
# TO doclang
doclang-convert report.docx          # → report.dclg.xml
doclang-convert report.pdf           # → report.dclg.xml
doclang-convert notes.md             # → notes.dclg.xml

# FROM doclang
doclang-convert doc.dclg.xml --to md    # → doc.md
doclang-convert doc.dclg.xml --to docx  # → doc.docx

# Custom output path
doclang-convert input.pdf -o output/result.dclg.xml
```

## Python API

```python
from doclang_convert import from_markdown, doclang_to_markdown

root = from_markdown(open("notes.md").read())
md = doclang_to_markdown(root)
```

## License

Apache 2.0
