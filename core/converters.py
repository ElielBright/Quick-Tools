import os
from pathlib import Path
from typing import List, Optional


class ConversionError(Exception):
    pass


# ---------------------------------------------------------------------------
# Helper: font / colour
# ---------------------------------------------------------------------------

def _clean_font(name: str) -> str:
    name = name.replace('MT', '').replace('-', ' ').strip()
    return name if name else 'Calibri'


def _span_color(color_val):
    if color_val and isinstance(color_val, int):
        r = (color_val >> 16) & 0xFF
        g = (color_val >> 8) & 0xFF
        b = color_val & 0xFF
        if r or g or b:
            return (r, g, b)
    return None


# ---------------------------------------------------------------------------
# PDF → DOCX  (flowing text, heading detection, formatting preserved)
# ---------------------------------------------------------------------------

def pdf_to_docx(pdf_path: str, output_path: Optional[str] = None) -> str:
    pdf_path = os.path.abspath(pdf_path)
    if not os.path.isfile(pdf_path):
        raise FileNotFoundError(f"PDF not found: {pdf_path}")

    if not output_path:
        output_path = str(Path(pdf_path).with_suffix('.docx'))
    output_path = os.path.abspath(output_path)

    try:
        import fitz
        from docx import Document
        from docx.shared import Pt, RGBColor, Cm
    except ImportError as e:
        raise ConversionError(f"Missing library: {e}")

    try:
        pdf = fitz.open(pdf_path)
        doc = Document()

        for section in doc.sections:
            section.top_margin = Cm(2.54)
            section.bottom_margin = Cm(2.54)
            section.left_margin = Cm(2.54)
            section.right_margin = Cm(2.54)

        normal = doc.styles['Normal']
        normal.font.name = 'Calibri'
        normal.font.size = Pt(11)
        normal.paragraph_format.space_after = Pt(6)
        normal.paragraph_format.line_spacing = 1.15

        # ---------- helpers ----------

        def _heading_level(spans):
            sizes = [s.get('size', 11) for s in spans if s.get('text', '').strip()]
            if not sizes:
                return 0
            avg = sum(sizes) / len(sizes)
            first_bold = bool(spans[0].get('flags', 0) & 2)
            if avg >= 18:
                return 1
            if avg >= 14 or (avg >= 12 and first_bold and len(spans) == 1):
                return 2
            return 0

        def _span_text(span):
            return span.get('text', '').strip()

        def _build_run(p, span):
            text = _span_text(span)
            if not text:
                return
            run = p.add_run(text)
            run.font.name = _clean_font(span.get('font', 'Calibri'))
            run.font.size = Pt(span.get('size', 11))
            flags = span.get('flags', 0)
            run.bold = bool(flags & 2)
            run.italic = bool(flags & 1)
            c = _span_color(span.get('color'))
            if c:
                try:
                    run.font.color.rgb = RGBColor(*c)
                except Exception:
                    pass

        def _spans_to_paragraph(spans_list):
            spans = [s for s in spans_list if _span_text(s)]
            if not spans:
                return
            spans.sort(key=lambda s: s.get('origin', (0, 0))[0])
            level = _heading_level(spans)
            p = doc.add_paragraph()
            if level:
                p.style = doc.styles[f'Heading {level}']
            for i, s in enumerate(spans):
                if i > 0:
                    prev = spans[i - 1]
                    prev_org = prev.get('origin', (0, 0))[0]
                    prev_sz = prev.get('size', 11)
                    prev_w = len(_span_text(prev)) * prev_sz * 0.45
                    curr_org = s.get('origin', (0, 0))[0]
                    if curr_org - (prev_org + prev_w) > 15:
                        p.add_run('\t')
                _build_run(p, s)

        # ---------- page loop ----------

        Y_TOL = 6
        total_chars = 0

        for page_num in range(pdf.page_count):
            page = pdf[page_num]
            raw = page.get_text('dict')
            text_blocks = [b for b in raw.get('blocks', []) if b.get('type') == 0]

            if not text_blocks:
                raw_text = page.get_text('text').strip()
                if raw_text:
                    p = doc.add_paragraph(raw_text)
                    total_chars += len(raw_text)
                if page_num < pdf.page_count - 1:
                    doc.add_page_break()
                continue

            text_blocks.sort(key=lambda b: (b['bbox'][1], b['bbox'][0]))

            groups = [[text_blocks[0]]]
            for blk in text_blocks[1:]:
                prev_y = groups[-1][-1]['bbox'][1]
                if abs(blk['bbox'][1] - prev_y) < Y_TOL:
                    groups[-1].append(blk)
                else:
                    groups.append([blk])

            for group in groups:
                all_spans = []
                for blk in group:
                    for line in blk.get('lines', []):
                        for s in line.get('spans', []):
                            txt = s.get('text', '').strip()
                            if txt:
                                all_spans.append(s)
                                total_chars += len(txt)
                _spans_to_paragraph(all_spans)

            if page_num < pdf.page_count - 1:
                doc.add_page_break()

        pdf.close()

        if total_chars < 50:
            raise ConversionError(
                "Very little text was extracted from the PDF. "
                "This PDF may be a scanned document (image-based, no text layer). "
                "Try an OCR tool first, or use a PDF that was created digitally."
            )

        doc.save(output_path)
        return output_path
    except ConversionError:
        raise
    except Exception as e:
        raise ConversionError(f"PDF to DOCX failed: {e}")


# ---------------------------------------------------------------------------
# Images → PDF
# ---------------------------------------------------------------------------

def images_to_pdf(image_paths: List[str], output_path: Optional[str] = None) -> str:
    if not image_paths:
        raise ValueError("No images provided")

    valid = [p for p in image_paths if os.path.isfile(p)]
    if not valid:
        raise FileNotFoundError("No valid image files found")

    if not output_path:
        output_path = str(Path(valid[0]).with_suffix('.pdf'))
    output_path = os.path.abspath(output_path)

    try:
        from PIL import Image
        images = []
        for path in valid:
            img = Image.open(path).convert('RGB')
            images.append(img)

        if len(images) == 1:
            images[0].save(output_path, 'PDF')
        else:
            first, rest = images[0], images[1:]
            first.save(output_path, 'PDF', save_all=True, append_images=rest)
        return output_path
    except ImportError:
        raise ConversionError("Pillow not installed. Run: pip install Pillow")
    except Exception as e:
        raise ConversionError(f"Image to PDF failed: {e}")


# ---------------------------------------------------------------------------
# PPTX → PDF   (via PowerPoint COM)
# ---------------------------------------------------------------------------

def pptx_to_pdf(pptx_path: str, output_path: Optional[str] = None) -> str:
    pptx_path = os.path.abspath(pptx_path)
    if not os.path.isfile(pptx_path):
        raise FileNotFoundError(f"PPTX not found: {pptx_path}")

    if not output_path:
        output_path = str(Path(pptx_path).with_suffix('.pdf'))
    output_path = os.path.abspath(output_path)

    try:
        import win32com.client
        powerpoint = win32com.client.Dispatch("PowerPoint.Application")
        powerpoint.Visible = False
        pres = powerpoint.Presentations.Open(str(pptx_path))
        pres.SaveAs(str(output_path), 32)
        pres.Close()
        powerpoint.Quit()
        return output_path
    except ImportError:
        raise ConversionError(
            "pywin32 not installed. Run: pip install pywin32\n"
            "Microsoft PowerPoint must also be installed on this system."
        )
    except Exception as e:
        raise ConversionError(f"PPTX to PDF failed. Ensure PowerPoint is installed.\n{e}")


# ---------------------------------------------------------------------------
# PPTX → DOCX  (text extraction)
# ---------------------------------------------------------------------------

def pptx_to_docx(pptx_path: str, output_path: Optional[str] = None) -> str:
    pptx_path = os.path.abspath(pptx_path)
    if not os.path.isfile(pptx_path):
        raise FileNotFoundError(f"PPTX not found: {pptx_path}")

    if not output_path:
        output_path = str(Path(pptx_path).with_suffix('.docx'))
    output_path = os.path.abspath(output_path)

    try:
        from pptx import Presentation
        from docx import Document
        from docx.shared import Pt
    except ImportError:
        raise ConversionError("Run: pip install python-pptx python-docx")

    try:
        prs = Presentation(pptx_path)
        doc = Document()
        for slide_num, slide in enumerate(prs.slides, 1):
            doc.add_heading(f'Slide {slide_num}', level=1)
            for shape in slide.shapes:
                if shape.has_text_frame:
                    for para in shape.text_frame.paragraphs:
                        text = para.text.strip()
                        if not text:
                            continue
                        p = doc.add_paragraph()
                        run = p.add_run(text)
                        if para.runs:
                            src_font = para.runs[0].font
                            if src_font.size:
                                run.font.size = Pt(src_font.size.pt)
                            run.bold = bool(src_font.bold)
                            run.italic = bool(src_font.italic)
            if slide_num < len(prs.slides):
                doc.add_page_break()
        doc.save(output_path)
        return output_path
    except Exception as e:
        raise ConversionError(f"PPTX to DOCX failed: {e}")


# ---------------------------------------------------------------------------
# Image Background Remover   (via OpenCV GrabCut – no extra deps)
# ---------------------------------------------------------------------------

def remove_background(image_path: str, output_path: Optional[str] = None) -> str:
    image_path = os.path.abspath(image_path)
    if not os.path.isfile(image_path):
        raise FileNotFoundError(f"Image not found: {image_path}")

    if not output_path:
        stem = Path(image_path).stem
        output_path = str(Path(image_path).with_name(f'{stem}_nobg.png'))
    output_path = os.path.abspath(output_path)

    try:
        import cv2
        import numpy as np
    except ImportError:
        raise ConversionError("OpenCV not available. Run: pip install opencv-python-headless")

    try:
        img = cv2.imread(image_path)
        if img is None:
            raise ConversionError("Could not read image file")

        h, w = img.shape[:2]

        # Initial rectangle – leave a 10 % border as known background
        margin_x = int(w * 0.1)
        margin_y = int(h * 0.1)
        rect = (margin_x, margin_y, w - margin_x, h - margin_y)

        mask = np.zeros(img.shape[:2], np.uint8)
        bgd = np.zeros((1, 65), np.float64)
        fgd = np.zeros((1, 65), np.float64)

        cv2.grabCut(img, mask, rect, bgd, fgd, 5, cv2.GC_INIT_WITH_RECT)

        # Refine with mask – mark definite background / foreground
        mask2 = np.where((mask == cv2.GC_BGD) | (mask == cv2.GC_PR_BGD), 0, 1).astype('uint8')

        # Apply mask
        result = img * mask2[:, :, np.newaxis]

        # Convert to PIL for saving as PNG with transparency
        from PIL import Image as PILImage

        # Create RGBA image
        rgba = cv2.cvtColor(result, cv2.COLOR_BGR2RGB)
        pil_img = PILImage.fromarray(rgba)
        pil_img.putalpha(PILImage.fromarray(mask2 * 255))

        pil_img.save(output_path, 'PNG')
        return output_path

    except ConversionError:
        raise
    except ImportError:
        raise
    except Exception as e:
        raise ConversionError(f"Background removal failed: {e}")
