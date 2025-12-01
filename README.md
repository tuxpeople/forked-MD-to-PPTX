# Markdown to PowerPoint Converter

A Python tool to convert Markdown files into PowerPoint (PPTX) presentations with full formatting support.

## Features

### Core Functionality
- Convert Markdown files to PowerPoint presentations
- PowerPoint template support (.pptx and .potx files)
- Automatic template extension detection (.potx → .pptx fallback)
- Custom output file naming
- Automatic slide creation based on content structure
- Template slide removal (removes first slide from templates)
- Blank slide skipping for cleaner presentations

### Text Formatting
- **Bold text** (`**text**` or `__text__`)
- *Italic text* (`*text*` or `_text_`)
- ***Bold and italic*** (`***text***`)
- `Inline code` with monospace font and colored background
- [Hyperlinks](url) with clickable URLs
- Multiple formatting styles in the same paragraph

### Content Elements
- Headings (H1, H2, H3) with appropriate sizing and styling
- Bullet lists with proper indentation
- Numbered lists with automatic numbering
- Text paragraphs with smart indentation after H3 headers
- Block quotes (indented, italic, gray styling)
- Code blocks with Cascadia Mono font and line joining
- Images (centered on slides)
- Tables (converted to PowerPoint tables)
- Callout boxes with color-coded styling (warning, info, tip, note)

### Smart Formatting
- Text following H3 headers automatically indents to level 1
- Text starting with → symbol automatically indents
- Bullets and numbered lists remain at level 0
- Proper margins and hanging indents for all list types
- Bold and size formatting preserved for H3 subheadings

## Installation

1. Install Python dependencies:

```bash
pip install -r requirements.txt
```

## Usage

### Basic Usage

Convert a Markdown file to PowerPoint:

```bash
python md_to_pptx.py input.md
```

This will create `input.pptx` in the same directory.

### Specify Output File

```bash
python md_to_pptx.py input.md -o output.pptx
```

### Use a Template

Use a PowerPoint template (.pptx):

```bash
python md_to_pptx.py input.md -t MyTemplate.pptx
```

Use a PowerPoint template file (.potx):

```bash
python md_to_pptx.py input.md -t MyTemplate.potx
```

Template without extension (automatically searches for .potx first, then .pptx):

```bash
python md_to_pptx.py input.md -t MyTemplate
```

### Complete Example

```bash
python md_to_pptx.py session1_outline.md -o session1_final.pptx -t Template-Blue
```

### Python API

You can also use it as a Python module:

```python
from md_to_pptx import MarkdownToPowerPoint

# Basic conversion
converter = MarkdownToPowerPoint()
converter.convert('presentation.md', 'output.pptx')

# With template
converter = MarkdownToPowerPoint(template_path='MyTemplate.pptx')
converter.convert('presentation.md', 'output.pptx')

# Template file will be automatically detected (.potx or .pptx)
converter = MarkdownToPowerPoint(template_path='MyTemplate')
converter.convert('presentation.md', 'output.pptx')
```

## Markdown Syntax

### Slide Delimiters

Create new slides using:
- Horizontal rules: `---`
- H1 headers: `# Slide Title`

### Supported Elements

#### Title Slide
```markdown
# Main Title
This is the subtitle or description
```

#### Inline Text Formatting

**Bold Text:**
```markdown
**bold text** or __bold text__
```

**Italic Text:**
```markdown
*italic text* or _italic text_
```

**Bold and Italic:**
```markdown
***bold italic text***
```

**Inline Code:**
```markdown
Use `code` for commands, variables, or technical terms
```

**Hyperlinks:**
```markdown
[Link text](https://example.com)
```

#### Block Quotes

```markdown
> This is a blockquote
> It can span multiple lines
> Great for emphasis or callouts
```

#### Callout Boxes

Special colored boxes for warnings, notes, and tips:

```markdown
!!! warning
This is a warning message with colored formatting

!!! info
This is an informational note

!!! tip
This is a helpful tip or success message

!!! note
General note with blue styling
```

Supported callout types:
- `warning`, `caution`, `danger` - Red styling with ⚠️
- `info`, `note` - Blue styling with ℹ️
- `tip`, `success` - Green styling
- Any other type - Gray styling

#### Images

```markdown
![Alt text description](path/to/image.png)
```

#### Code Blocks

Code blocks are rendered with Cascadia Mono font and line joining:

```markdown
```python
def hello_world():
    print("Hello, World!")
```
```

#### Tables

Tables are converted to PowerPoint tables:

```markdown
| Column 1 | Column 2 | Column 3 |
|----------|----------|----------|
| Data 1   | Data 2   | Data 3   |
| Data 4   | Data 5   | Data 6   |
```

#### Content Slides
```markdown
# Slide Title

## Section Heading
- Bullet point 1
- Bullet point 2
- Bullet point 3

### Subsection
Regular text content (automatically indented under H3)

1. Numbered item 1
2. Numbered item 2
```

### Complete Example

```markdown
# Welcome to My Presentation
An introduction to our project

---

# Overview

## What We'll Cover
- Introduction
- Main features
- Benefits
  - Cost savings
  - Time efficiency
- Conclusion

---

# Key Features

### Feature 1
Description of the first feature

### Feature 2
Description of the second feature

1. Step one
2. Step two
3. Step three

---

# Thank You
Questions?
```

## Markdown Structure

### Slide Elements
- `#` (H1) - Creates slide title or new slide
- `---` - Slide separator (horizontal rule)

### Content Elements
- `##` (H2) - Section heading within slide (bold, larger font)
- `###` (H3) - Subsection heading (bold, 20pt font, level 0)
- Regular text - Body text (level 0, or level 1 if after H3)
- `→` prefix - Text starting with arrow automatically indents to level 1

### Lists
- `-` or `*` - Bullet points (always level 0)
- `1.`, `2.`, etc. - Numbered lists (always level 0)
- Note: Lists do not auto-indent when following headers

### Text Formatting
- `**text**` or `__text__` - Bold text
- `*text*` or `_text_` - Italic text
- `***text***` - Bold and italic text
- `` `code` `` - Inline code (monospace, colored background)
- `[text](url)` - Hyperlinks (clickable)

### Special Elements
- `> quote` - Block quotes (indented, italic, gray)
- `!!! type` - Colored callout boxes (warning, info, tip, note, success, danger, caution)
- ` ```language ` - Code blocks (Cascadia Mono font, 16pt)
- `![alt](path)` - Images (centered, scaled to fit)
- `| col | col |` - Tables (converted to PowerPoint tables)

## Tips

1. **Title Slides**: Use H1 with only text content (no bullets or lists) for title slides
2. **Content Slides**: Use H1 for title and add bullets, lists, or text below
3. **Multiple Slides**: Separate slides with `---` or start a new H1 section
4. **Organization**: Use H2 and H3 for organizing content within slides
5. **Text Indentation**: Text following H3 headers automatically indents to level 1
6. **Arrow Text**: Lines starting with → automatically indent to level 1
7. **Lists**: Bullets and numbered lists always stay at level 0 (no auto-indenting)
8. **Emphasis**: Use **bold** for key terms, *italic* for subtle emphasis
9. **Technical Terms**: Use `inline code` for commands, variables, or technical terms
10. **Links**: Add [hyperlinks](url) for references and resources
11. **Callouts**: Use `!!! warning`, `!!! info`, `!!! tip`, or `!!! note` for important messages
12. **Images**: Add images with `![description](path)` - they'll be centered on slides
13. **Quotes**: Use `>` for blockquotes to highlight important statements
14. **Code Blocks**: Use triple backticks with optional language for syntax highlighting
15. **Tables**: Create tables with `|` separators - they convert to PowerPoint tables
16. **Templates**: Use `.potx` or `.pptx` templates, or omit extension for auto-detection
17. **Mix Formatting**: Combine **bold**, *italic*, and `code` in the same text

## Technical Details

### Indentation Rules
- **H3 Headers**: Always at level 0, bold, 20pt font
- **Text after H3**: Automatically indented to level 1
- **Arrow text (→)**: Automatically indented to level 1
- **Bullets**: Always level 0 (margins: marL=342900, indent=-342900)
- **Numbered lists**: Always level 0 (margins: marL=457200, indent=-457200)

### Template Support
- Supports both .pptx and .potx template files
- .potx files are automatically converted by modifying `[Content_Types].xml`
- Auto-detection: if no extension provided, checks .potx first, then .pptx
- Template's first slide is automatically removed
- Blank slides are skipped during generation

### Code Formatting
- Code blocks use Cascadia Mono font at 16pt
- Lines within code blocks are joined without extra spacing
- Inline code uses monospace font with colored background

## Requirements

- Python 3.6+
- python-pptx (>=0.6.21)

## License

MIT License - Feel free to use and modify as needed.
