#!/usr/bin/env python3
"""
Markdown to PowerPoint Converter
Converts Markdown files to PowerPoint PPTX presentations.
"""

import re
import argparse
import zipfile
import tempfile
from pathlib import Path
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN, MSO_AUTO_SIZE
from pptx.dml.color import RGBColor
from pptx.oxml.xmlchemy import OxmlElement


class MarkdownToPPTX:
    def __init__(self, template_path='DefaultTemplate.potx'):
        if template_path:
            template_file = Path(template_path)
            
            # If no extension provided, try .potx first, then .pptx
            if not template_file.suffix:
                potx_file = template_file.with_suffix('.potx')
                pptx_file = template_file.with_suffix('.pptx')
                
                if potx_file.exists():
                    template_file = potx_file
                elif pptx_file.exists():
                    template_file = pptx_file
                # If neither exists, keep original (will fail gracefully later)
            
            if template_file.exists():
                # Handle .potx files by converting content type
                if template_file.suffix.lower() == '.potx':
                    # Create a temporary .pptx file with modified content type
                    temp_pptx = Path(tempfile.gettempdir()) / f"{template_file.stem}_temp.pptx"
                    
                    # Read the .potx as a zip and modify the [Content_Types].xml
                    with zipfile.ZipFile(template_file, 'r') as zip_in:
                        with zipfile.ZipFile(temp_pptx, 'w', zipfile.ZIP_DEFLATED) as zip_out:
                            for item in zip_in.infolist():
                                data = zip_in.read(item.filename)
                                # Modify content types to change template to presentation
                                if item.filename == '[Content_Types].xml':
                                    data = data.replace(
                                        b'application/vnd.openxmlformats-officedocument.presentationml.template.main+xml',
                                        b'application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml'
                                    )
                                zip_out.writestr(item, data)
                    
                    self.prs = Presentation(str(temp_pptx))
                    # Clean up temp file
                    try:
                        temp_pptx.unlink()
                    except:
                        pass
                else:
                    self.prs = Presentation(str(template_file))
                
                # Remove any existing slides from the template
                while len(self.prs.slides) > 0:
                    rId = self.prs.slides._sldIdLst[0].rId
                    self.prs.part.drop_rel(rId)
                    del self.prs.slides._sldIdLst[0]
            else:
                self.prs = Presentation()
                # Set to widescreen 16:9 format
                self.prs.slide_width = Inches(13.333)
                self.prs.slide_height = Inches(7.5)
        else:
            self.prs = Presentation()
            # Set to widescreen 16:9 format
            self.prs.slide_width = Inches(13.333)
            self.prs.slide_height = Inches(7.5)
    
    def _add_hyperlink(self, run, url):
        """Add a hyperlink to a text run."""
        # Get the run's parent paragraph
        p = run._r.getparent()
        # Create hyperlink element
        rPr = OxmlElement('a:rPr')
        hlinkClick = OxmlElement('a:hlinkClick')
        hlinkClick.set('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id', 
                       self._get_or_create_relationship(p, url))
        rPr.append(hlinkClick)
        run._r.append(rPr)
        return run
    
    def _get_or_create_relationship(self, element, url):
        """Create a relationship for hyperlink."""
        # This is a simplified version - proper implementation would track relationships
        return 'rId1'
    
    def _parse_inline_formatting(self, text):
        """Parse inline formatting like bold, italic, code, and links.
        Returns a list of tuples: (text, format_dict)
        """
        if not text:
            return [(text, {})]
        
        result = []
        pos = 0
        
        # Pattern to match: links [text](url), code `text`, bold **text** or __text__, 
        # italic *text* or _text_, bold-italic ***text***
        pattern = r'(\[([^\]]+)\]\(([^\)]+)\)|`([^`]+)`|\*\*\*([^\*]+)\*\*\*|\*\*([^\*]+)\*\*|__([^_]+)__|(?<!\*)\*(?!\*)([^\*]+)\*(?!\*)|(?<!_)_(?!_)([^_]+)_(?!_))'
        
        last_end = 0
        for match in re.finditer(pattern, text):
            # Add any plain text before this match
            if match.start() > last_end:
                plain_text = text[last_end:match.start()]
                if plain_text:
                    result.append((plain_text, {}))
            
            # Determine the format type
            if match.group(2) and match.group(3):  # Link [text](url)
                result.append((match.group(2), {'link': match.group(3)}))
            elif match.group(4):  # Code `text`
                result.append((match.group(4), {'code': True}))
            elif match.group(5):  # Bold-italic ***text***
                result.append((match.group(5), {'bold': True, 'italic': True}))
            elif match.group(6):  # Bold **text**
                result.append((match.group(6), {'bold': True}))
            elif match.group(7):  # Bold __text__
                result.append((match.group(7), {'bold': True}))
            elif match.group(8):  # Italic *text*
                result.append((match.group(8), {'italic': True}))
            elif match.group(9):  # Italic _text_
                result.append((match.group(9), {'italic': True}))
            
            last_end = match.end()
        
        # Add any remaining plain text
        if last_end < len(text):
            remaining = text[last_end:]
            if remaining:
                result.append((remaining, {}))
        
        return result if result else [(text, {})]
    
    def _apply_text_formatting(self, run, format_dict):
        """Apply formatting to a text run."""
        if format_dict.get('bold'):
            run.font.bold = True
        if format_dict.get('italic'):
            run.font.italic = True
        if format_dict.get('code'):
            run.font.name = 'Courier New'
            run.font.size = Pt(10)
            run.font.color.rgb = RGBColor(220, 50, 47)  # Red color for code
        if format_dict.get('link'):
            run.font.color.rgb = RGBColor(0, 0, 255)  # Blue for links
            run.font.underline = True
    
    def parse_markdown(self, md_content):
        """Parse markdown content into slides."""
        # Split by slide delimiters (---) or by h1 headers
        slides_raw = re.split(r'\n---\n|\n(?=^# )', md_content, flags=re.MULTILINE)
        
        slides = []
        for slide_content in slides_raw:
            slide_content = slide_content.strip()
            if slide_content:
                slides.append(self._parse_slide_content(slide_content))
        
        return slides
    
    def _parse_slide_content(self, content):
        """Parse individual slide content."""
        lines = content.split('\n')
        slide_data = {
            'title': '',
            'content': [],
            'type': 'content',
            'notes': ''  # Speaker notes from HTML comments
        }
        
        i = 0
        while i < len(lines):
            line = lines[i].rstrip()
            
            # Title (h1)
            if line.startswith('# '):
                slide_data['title'] = line[2:].strip()
                if not slide_data['content']:
                    slide_data['type'] = 'title'
            
            # Subtitle (h2) 
            elif line.startswith('## '):
                if not slide_data['title']:
                    slide_data['title'] = line[3:].strip()
                else:
                    slide_data['content'].append(('heading', line[3:].strip()))
            
            # h3 headers
            elif line.startswith('### '):
                slide_data['content'].append(('subheading', line[4:].strip()))
            
            # Block quotes
            elif line.startswith('> '):
                quote_lines = [line[2:].strip()]
                i += 1
                while i < len(lines) and lines[i].startswith('> '):
                    quote_lines.append(lines[i][2:].strip())
                    i += 1
                i -= 1  # Back up one since we'll increment at the end
                slide_data['content'].append(('blockquote', '\n'.join(quote_lines)))
            
            # Warning/Info callout boxes (custom syntax: !!! warning/info/note)
            elif line.startswith('!!! '):
                callout_type = line[4:].strip().lower()
                callout_lines = []
                i += 1
                while i < len(lines) and lines[i].strip() and not lines[i].startswith(('# ', '## ', '### ', '- ', '* ', '> ', '!!! ')):
                    callout_lines.append(lines[i].strip())
                    i += 1
                i -= 1
                slide_data['content'].append(('callout', callout_type, '\n'.join(callout_lines)))
            
            # Images
            elif line.startswith('!['):
                match = re.match(r'!\[([^\]]*)\]\(([^\)]+)\)', line)
                if match:
                    alt_text = match.group(1)
                    image_path = match.group(2)
                    slide_data['content'].append(('image', image_path, alt_text))
            
            # Fenced code blocks (```)
            elif line.startswith('```'):
                code_lines = []
                i += 1
                # Collect all lines until closing fence
                while i < len(lines) and not lines[i].startswith('```'):
                    code_lines.append(lines[i].rstrip('\n'))
                    i += 1
                # Skip closing fence line
                if i < len(lines) and lines[i].startswith('```'):
                    i += 1
                i -= 1  # Back up one since we'll increment at the end
                
                # Join continuation lines (lines that don't end sentences or are blank)
                joined_lines = []
                current_line = ''
                for code_line in code_lines:
                    if code_line == '':
                        # Empty line - preserve as paragraph break
                        if current_line:
                            joined_lines.append(current_line)
                            current_line = ''
                        joined_lines.append('')
                    elif current_line and not current_line.endswith(('.', ':', ',', '!', '?')):
                        # Continuation line - join with space
                        current_line += ' ' + code_line
                    else:
                        # Start of new line
                        if current_line:
                            joined_lines.append(current_line)
                        current_line = code_line
                # Add final line
                if current_line:
                    joined_lines.append(current_line)
                
                slide_data['content'].append(('codeblock', joined_lines))
            
            # Tables
            elif line.startswith('|') and '|' in line:
                table_lines = [line]
                i += 1
                # Collect all consecutive table lines
                while i < len(lines) and lines[i].strip().startswith('|'):
                    table_lines.append(lines[i].rstrip())
                    i += 1
                i -= 1  # Back up one since we'll increment at the end
                slide_data['content'].append(('table', table_lines))
            
            # Bullet points
            elif line.startswith('- ') or line.startswith('* '):
                text = line[2:].strip()
                slide_data['content'].append(('bullet', text, 0))
            
            # Nested bullets (2 spaces or tab)
            elif re.match(r'^  - |^  \* |^\t- |^\t\* ', line):
                text = re.sub(r'^[\s\t]+[-\*] ', '', line)
                slide_data['content'].append(('bullet', text, 1))
            
            # Numbered lists (e.g., 1. Item)
            elif re.match(r'^\d+\. ', line):
                m = re.match(r'^(\d+)\.\s+(.*)$', line)
                if m:
                    num = int(m.group(1))
                    text = m.group(2).strip()
                    slide_data['content'].append(('numbered', text, num))
                else:
                    # Fallback: strip leading number
                    text = re.sub(r'^\d+\. ', '', line)
                    slide_data['content'].append(('numbered', text, 1))
            
            # HTML comments (speaker notes)
            elif line.strip().startswith('<!--'):
                comment_lines = []
                # Collect all lines until closing -->
                while i < len(lines):
                    comment_lines.append(lines[i])
                    if '-->' in lines[i]:
                        break
                    i += 1

                # Parse speaker notes
                comment_text = '\n'.join(comment_lines)
                if 'SPEAKER NOTES:' in comment_text.upper():
                    # Extract notes (remove <!-- --> and "SPEAKER NOTES:")
                    notes = re.sub(r'<!--\s*', '', comment_text, flags=re.IGNORECASE)
                    notes = re.sub(r'-->', '', notes)
                    notes = re.sub(r'SPEAKER NOTES:\s*', '', notes, flags=re.IGNORECASE)
                    slide_data['notes'] = notes.strip()

            # Regular text
            elif line and not line.startswith('#'):
                slide_data['content'].append(('text', line))

            i += 1

        return slide_data
    
    def create_presentation(self, slides_data):
        """Create PowerPoint presentation from parsed slides."""
        for slide_data in slides_data:
            # Skip slides with no content (empty slides)
            if not slide_data['content'] and not slide_data['title']:
                continue
            # Skip slides with only a title but no content items
            if slide_data['title'] and not slide_data['content']:
                continue
            
            if slide_data['type'] == 'title':
                self._add_title_slide(slide_data)
            else:
                self._add_content_slide(slide_data)
    
    def _add_title_slide(self, slide_data):
        """Add a title slide."""
        slide_layout = self.prs.slide_layouts[0]  # Title slide layout
        slide = self.prs.slides.add_slide(slide_layout)
        
        title = slide.shapes.title
        subtitle = slide.placeholders[1]
        
        title.text = slide_data['title']
        
        # Add subtitle if there's content
        if slide_data['content']:
            subtitle_text = '\n'.join([item[1] for item in slide_data['content'] if item[0] == 'text'])
            if subtitle_text:
                subtitle.text = subtitle_text

        # Add speaker notes if present
        if slide_data.get('notes'):
            notes_slide = slide.notes_slide
            text_frame = notes_slide.notes_text_frame
            text_frame.text = slide_data['notes']

    def _add_content_slide(self, slide_data):
        """Add a content slide with title and body."""
        slide_layout = self.prs.slide_layouts[1]  # Title and content layout
        slide = self.prs.slides.add_slide(slide_layout)
        
        title = slide.shapes.title
        title.text = slide_data['title'] if slide_data['title'] else 'Slide'
        
        # Add content to body
        body_shape = slide.placeholders[1]
        text_frame = body_shape.text_frame
        text_frame.clear()
        text_frame.word_wrap = True
        
        # Set to shrink text on overflow
        text_frame.auto_size = MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE
        
        for i, item in enumerate(slide_data['content']):
            item_type = item[0]
            
            if item_type == 'heading':
                p = text_frame.paragraphs[0] if i == 0 else text_frame.add_paragraph()
                self._add_formatted_text(p, item[1])
                p.level = 0
                # Set font properties for all runs
                for run in p.runs:
                    run.font.bold = True
                    run.font.size = Pt(24)
                # Remove bullet from heading
                if hasattr(p, '_element') and hasattr(p._element, 'get_or_add_pPr'):
                    pPr = p._element.get_or_add_pPr()
                    buNone = OxmlElement('a:buNone')
                    pPr.insert(0, buNone)
            
            elif item_type == 'subheading':
                p = text_frame.paragraphs[0] if i == 0 else text_frame.add_paragraph()
                self._add_formatted_text(p, item[1])
                p.level = 0
                # Set font properties for the paragraph and all runs
                for run in p.runs:
                    run.font.bold = True
                    run.font.size = Pt(20)
                # Remove bullet from subheading
                if hasattr(p, '_element') and hasattr(p._element, 'get_or_add_pPr'):
                    pPr = p._element.get_or_add_pPr()
                    buNone = OxmlElement('a:buNone')
                    pPr.insert(0, buNone)
            
            elif item_type == 'blockquote':
                p = text_frame.paragraphs[0] if i == 0 else text_frame.add_paragraph()
                self._add_formatted_text(p, item[1])
                p.level = 1
                p.font.italic = True
                p.font.color.rgb = RGBColor(100, 100, 100)  # Gray color
            
            elif item_type == 'callout':
                # Add colored callout box
                callout_type = item[1]
                callout_text = item[2]
                
                # Determine color based on type
                if callout_type in ('warning', 'caution', 'danger'):
                    bg_color = RGBColor(255, 240, 240)  # Light red
                    text_color = RGBColor(139, 0, 0)  # Dark red
                elif callout_type in ('info', 'note'):
                    bg_color = RGBColor(240, 248, 255)  # Light blue
                    text_color = RGBColor(0, 0, 139)  # Dark blue
                elif callout_type in ('success', 'tip'):
                    bg_color = RGBColor(240, 255, 240)  # Light green
                    text_color = RGBColor(0, 100, 0)  # Dark green
                else:
                    bg_color = RGBColor(245, 245, 245)  # Light gray
                    text_color = RGBColor(50, 50, 50)  # Dark gray
                
                # Add as indented paragraph with color
                p = text_frame.paragraphs[0] if i == 0 else text_frame.add_paragraph()
                prefix = f"⚠️ " if callout_type in ('warning', 'caution') else f"ℹ️ " if callout_type in ('info', 'note') else ""
                self._add_formatted_text(p, prefix + callout_text)
                p.level = 1
                p.font.bold = True
                p.font.color.rgb = text_color
            
            elif item_type == 'table':
                # Parse and add table as formatted text with visual separation
                table_lines = item[1]
                self._add_table_as_text(table_lines, text_frame, i == 0)
            
            elif item_type == 'codeblock':
                # Add fenced code block with Cascadia Mono formatting
                code_lines = item[1]
                for line_idx, code_line in enumerate(code_lines):
                    # Skip empty lines (they were already used as separators during parsing)
                    if code_line == '':
                        continue
                    
                    p = text_frame.paragraphs[0] if i == 0 and line_idx == 0 else text_frame.add_paragraph()
                    p.text = code_line
                    p.level = 0
                    
                    # Set line spacing to 100% (tight)
                    if hasattr(p, '_element') and hasattr(p._element, 'get_or_add_pPr'):
                        pPr = p._element.get_or_add_pPr()
                        
                        # Add line spacing
                        lnSpc = OxmlElement('a:lnSpc')
                        spcPct = OxmlElement('a:spcPct')
                        spcPct.set('val', '100000')  # 100%
                        lnSpc.append(spcPct)
                        pPr.insert(0, lnSpc)
                        
                        # Remove bullets
                        buNone = OxmlElement('a:buNone')
                        pPr.append(buNone)
                    
                    # Apply Cascadia Mono font formatting to all runs
                    for run in p.runs:
                        run.font.name = 'Cascadia Mono'
                        # Set font size directly in XML to 1600 (16pt in OOXML)
                        if hasattr(run, '_r') and hasattr(run._r, 'rPr'):
                            rPr = run._r.get_or_add_rPr()
                            rPr.set('sz', '1600')
            
            elif item_type == 'bullet':
                p = text_frame.paragraphs[0] if i == 0 else text_frame.add_paragraph()
                self._add_formatted_text(p, item[1])
                
                # Bullets are always level 0 (top-level bullets)
                # This matches PowerPoint's standard behavior where bullets don't auto-indent
                bullet_level = 0
                
                p.level = bullet_level
                
                # Apply bullet formatting with proper margins
                if hasattr(p, '_element') and hasattr(p._element, 'get_or_add_pPr'):
                    pPr = p._element.get_or_add_pPr()
                    
                    # Set margins and indent based on level
                    if bullet_level == 0:
                        pPr.set('marL', '342900')  # Left margin for level 0
                        pPr.set('indent', '-342900')  # Hanging indent for level 0
                    else:  # level 1
                        pPr.set('marL', '800100')  # Left margin for level 1
                        pPr.set('indent', '-342900')  # Hanging indent for level 1
                    
                    # Set bullet character
                    buChar = OxmlElement('a:buChar')
                    buChar.set('char', '•')
                    pPr.insert(0, buChar)
            
            elif item_type == 'numbered':
                p = text_frame.paragraphs[0] if i == 0 else text_frame.add_paragraph()
                self._add_formatted_text(p, item[1])
                
                # Numbered lists are always level 0 (top-level)
                # This matches PowerPoint's standard behavior
                numbered_level = 0
                
                p.level = numbered_level
                
                # Apply automatic numbering using oXML
                if hasattr(p, '_element') and hasattr(p._element, 'get_or_add_pPr'):
                    pPr = p._element.get_or_add_pPr()
                    
                    # Set margins and indent based on level
                    if numbered_level == 0:
                        pPr.set('marL', '457200')  # Left margin for level 0
                        pPr.set('indent', '-457200')  # Hanging indent for level 0
                    else:  # level 1
                        pPr.set('marL', '914400')  # Left margin for level 1
                        pPr.set('indent', '-457200')  # Hanging indent for level 1
                    
                    # Set bullet font
                    buFont = OxmlElement('a:buFont')
                    buFont.set('typeface', '+mj-lt')
                    pPr.insert(0, buFont)
                    
                    # Determine if this starts a new numbering sequence
                    starts_sequence = (i == 0 or slide_data['content'][i-1][0] != 'numbered')
                    buAutoNum = OxmlElement('a:buAutoNum')
                    buAutoNum.set('type', 'arabicPeriod')  # 1. 2. 3.
                    # If first item number is not 1, set startAt
                    if starts_sequence and len(item) > 2 and item[2] != 1:
                        buAutoNum.set('startAt', str(item[2]))
                    # Insert after buFont
                    pPr.insert(1, buAutoNum)
            
            elif item_type == 'text':
                p = text_frame.paragraphs[0] if i == 0 else text_frame.add_paragraph()
                self._add_formatted_text(p, item[1])
                
                # Determine text level based on previous item or text content
                text_level = 0  # Default: not indented
                
                # Check if previous item was a subheading (H3)
                if i > 0:
                    prev_item_type = slide_data['content'][i-1][0]
                    if prev_item_type == 'subheading':
                        text_level = 1  # Indented when following H3
                
                # Also check if text starts with → (arrow indicating sub-point)
                text_content = item[1]
                if isinstance(text_content, str) and text_content.strip().startswith('→'):
                    text_level = 1
                
                p.level = text_level
                
                # Remove bullet for regular text paragraphs
                if hasattr(p, '_element') and hasattr(p._element, 'get_or_add_pPr'):
                    pPr = p._element.get_or_add_pPr()
                    # Remove bullet by setting bullet char to none
                    buNone = OxmlElement('a:buNone')
                    pPr.insert(0, buNone)
            
            elif item_type == 'image':
                # Add image to slide
                try:
                    image_path = item[1]
                    if Path(image_path).exists():
                        left = Inches(2)
                        top = Inches(3)
                        slide.shapes.add_picture(str(image_path), left, top, height=Inches(2))
                except Exception as e:
                    # If image fails, add a text note
                    p = text_frame.paragraphs[0] if i == 0 else text_frame.add_paragraph()
                    p.text = f"[Image: {item[2] if len(item) > 2 else 'Image'}]"
                    p.font.italic = True

        # Add speaker notes if present
        if slide_data.get('notes'):
            notes_slide = slide.notes_slide
            text_frame = notes_slide.notes_text_frame
            text_frame.text = slide_data['notes']

    def _add_formatted_text(self, paragraph, text):
        """Add text with inline formatting to a paragraph."""
        formatted_parts = self._parse_inline_formatting(text)
        
        for idx, (text_part, format_dict) in enumerate(formatted_parts):
            if idx == 0:
                # Use the existing run for first part
                run = paragraph.runs[0] if paragraph.runs else paragraph.add_run()
                run.text = text_part
            else:
                # Add new runs for subsequent parts
                run = paragraph.add_run()
                run.text = text_part
            
            # Apply formatting
            self._apply_text_formatting(run, format_dict)
    
    def _add_table_as_text(self, table_lines, text_frame, is_first):
        """Add a markdown table as formatted text within the text flow."""
        # Parse table rows
        rows = []
        for line in table_lines:
            # Skip separator lines (e.g., |---|---|)
            if re.match(r'^\|[\s\-:]+\|$', line):
                continue
            # Split by pipe and clean up
            cells = [cell.strip() for cell in line.split('|')]
            # Remove empty first/last cells from leading/trailing pipes
            if cells and not cells[0]:
                cells = cells[1:]
            if cells and not cells[-1]:
                cells = cells[:-1]
            if cells:
                rows.append(cells)
        
        if not rows:
            return
        
        # Add each row as a formatted line with spacing
        for row_idx, row in enumerate(rows):
            # Calculate column widths for alignment
            if row_idx == 0:
                col_widths = [max(15, len(cell)) for cell in row]
            
            # Format each cell with padding
            formatted_row = []
            for col_idx, cell in enumerate(row):
                if col_idx < len(col_widths):
                    formatted_row.append(cell.ljust(col_widths[col_idx]))
                else:
                    formatted_row.append(cell)
            
            row_text = "  |  ".join(formatted_row)
            p = text_frame.paragraphs[0] if is_first and row_idx == 0 else text_frame.add_paragraph()
            self._add_formatted_text(p, row_text)
            p.level = 0
            
            # Format header row
            if row_idx == 0:
                for run in p.runs:
                    run.font.bold = True
                    run.font.size = Pt(18)
                    run.font.color.rgb = RGBColor(68, 114, 196)  # Blue color
            else:
                for run in p.runs:
                    run.font.size = Pt(16)
            
            # Remove bullets
            if hasattr(p, '_element') and hasattr(p._element, 'get_or_add_pPr'):
                pPr = p._element.get_or_add_pPr()
                buNone = OxmlElement('a:buNone')
                pPr.insert(0, buNone)
    
    def _add_table_to_slide(self, slide, table_lines, text_frame, is_first):
        """Add a markdown table to the slide."""
        # Parse table rows
        rows = []
        for line in table_lines:
            # Skip separator lines (e.g., |---|---|)
            if re.match(r'^\|[\s\-:]+\|$', line):
                continue
            # Split by pipe and clean up
            cells = [cell.strip() for cell in line.split('|')]
            # Remove empty first/last cells from leading/trailing pipes
            if cells and not cells[0]:
                cells = cells[1:]
            if cells and not cells[-1]:
                cells = cells[:-1]
            if cells:
                rows.append(cells)
        
        if not rows:
            return
        
        # Calculate number of columns
        num_cols = max(len(row) for row in rows)
        num_rows = len(rows)
        
        # Create actual PowerPoint table
        left = Inches(1.5)
        top = Inches(2.5)
        width = Inches(10)
        height = Inches(0.5 * num_rows)
        
        # Add table shape
        table_shape = slide.shapes.add_table(num_rows, num_cols, left, top, width, height)
        table = table_shape.table
        
        # Fill table with data
        for row_idx, row_data in enumerate(rows):
            for col_idx, cell_text in enumerate(row_data):
                cell = table.cell(row_idx, col_idx)
                cell.text = cell_text
                
                # Format header row
                if row_idx == 0:
                    cell.text_frame.paragraphs[0].font.bold = True
                    cell.text_frame.paragraphs[0].font.size = Pt(18)
                    cell.fill.solid()
                    cell.fill.fore_color.rgb = RGBColor(68, 114, 196)  # Blue header
                    cell.text_frame.paragraphs[0].font.color.rgb = RGBColor(255, 255, 255)  # White text
                else:
                    cell.text_frame.paragraphs[0].font.size = Pt(16)
                
                # Center align text
                cell.text_frame.paragraphs[0].alignment = PP_ALIGN.CENTER
                cell.vertical_anchor = 1  # Middle vertical alignment
    
    def save(self, output_path):
        """Save the presentation to a file."""
        self.prs.save(output_path)
        print(f"Presentation saved to: {output_path}")


def convert_md_to_pptx(input_file, output_file=None, template_file=None):
    """Convert a Markdown file to PowerPoint PPTX."""
    input_path = Path(input_file)
    
    if not input_path.exists():
        raise FileNotFoundError(f"Input file not found: {input_file}")
    
    if output_file is None:
        output_file = input_path.with_suffix('.pptx')
    
    output_path = Path(output_file)
    
    # Read markdown content
    with open(input_path, 'r', encoding='utf-8') as f:
        md_content = f.read()
    
    # Convert to PPTX
    converter = MarkdownToPPTX(template_path=template_file)
    slides_data = converter.parse_markdown(md_content)
    converter.create_presentation(slides_data)
    converter.save(output_path)
    
    return output_path


def main():
    parser = argparse.ArgumentParser(
        description='Convert Markdown files to PowerPoint PPTX presentations.'
    )
    parser.add_argument(
        'input',
        help='Input Markdown file (.md)'
    )
    parser.add_argument(
        '-o', '--output',
        help='Output PowerPoint file (.pptx). Defaults to input filename with .pptx extension',
        default=None
    )
    parser.add_argument(
        '-t', '--template',
        help='Template PowerPoint file (.potx or .pptx) to use for formatting. If no extension provided, searches for .potx first, then .pptx (default: DefaultTemplate)',
        default='DefaultTemplate'
    )
    
    args = parser.parse_args()
    
    try:
        output_path = convert_md_to_pptx(args.input, args.output, args.template)
        print(f"✓ Successfully converted {args.input} to {output_path}")
    except Exception as e:
        print(f"✗ Error: {e}")
        return 1
    
    return 0


if __name__ == '__main__':
    exit(main())
