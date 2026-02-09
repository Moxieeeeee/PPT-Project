#!/usr/bin/env python3
"""
Web interface for Universal Adaptive Slide Generator.
Upload CSV/Excel → generate presentation → download or share live preview link.
"""

import os
import re
import uuid
from pathlib import Path

from dotenv import load_dotenv
load_dotenv(Path(__file__).parent / ".env")

from flask import Flask, request, jsonify, send_file, send_from_directory, abort
from werkzeug.utils import secure_filename

from generate_slides import AdaptiveSlideGenerator, _load_env_file

_load_env_file()

app = Flask(__name__, static_folder="static", template_folder="templates")
app.config["MAX_CONTENT_LENGTH"] = 50 * 1024 * 1024  # 50 MB
app.config["GENERATED_DIR"] = Path(__file__).parent / "generated"

ALLOWED_EXTENSIONS = {"csv", "xlsx", "xls"}

def allowed_file(filename):
    return "." in filename and filename.rsplit(".", 1)[1].lower() in ALLOWED_EXTENSIONS


def _strip_slide_wrapper(body: str) -> str:
    """Remove outer <div class="slide-content"> so markdown at start of body is parsed."""
    body = body.strip()
    body = re.sub(r"^\s*<div\s+class=[\"']slide-content[\"']\s*>\s*", "", body, flags=re.IGNORECASE)
    body = re.sub(r"\s*</div>\s*$", "", body)
    return body.strip()


def _flush_table(out: list, table_rows: list) -> None:
    """Emit a <table> from collected markdown table rows (row0=header, row1=align, row2+=data)."""
    if not table_rows:
        return
    out.append("<table>")
    out.append("<thead><tr>")
    for c in table_rows[0].split("|")[1:-1]:
        out.append(f"<th>{c.strip()}</th>")
    out.append("</tr></thead><tbody>")
    for r in table_rows[2:]:  # skip header and alignment row
        if not re.match(r"^\s*\|.+\|\s*$", r):
            continue
        out.append("<tr>")
        for c in r.split("|")[1:-1]:
            cell = c.strip()
            if cell.startswith("**") and cell.endswith("**"):
                cell = f"<strong>{cell[2:-2]}</strong>"
            elif cell.startswith("`") and cell.endswith("`"):
                cell = f"<code>{cell[1:-1]}</code>"
            out.append(f"<td>{cell}</td>")
        out.append("</tr>")
    out.append("</tbody></table>")


def _markdown_to_html_fallback(text: str) -> str:
    """Basic markdown-to-HTML when library doesn't parse (headings, bold, table)."""
    lines = text.split("\n")
    out = []
    table_rows = []
    i = 0
    while i < len(lines):
        line = lines[i]
        if re.match(r"^\s*\|[\s\-:|]+\|\s*$", line):
            if table_rows:
                _flush_table(out, table_rows)
                table_rows = []
            i += 1
            continue
        if re.match(r"^\s*\|.+\|\s*$", line):
            table_rows.append(line)
            i += 1
            continue
        if table_rows:
            _flush_table(out, table_rows)
            table_rows = []
        s = line.strip()
        if re.match(r"^# ", s):
            out.append(f"<h1>{s[2:].strip()}</h1>")
        elif re.match(r"^## ", s):
            out.append(f"<h2>{s[3:].strip()}</h2>")
        elif re.match(r"^### ", s):
            out.append(f"<h3>{s[4:].strip()}</h3>")
        else:
            if s.startswith("<") and ">" in line:
                out.append(line)
            elif s:
                line_esc = line.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
                line_esc = re.sub(r"\*\*(.+?)\*\*", r"<strong>\1</strong>", line_esc)
                out.append(line_esc)
        i += 1
    if table_rows:
        _flush_table(out, table_rows)
    return "\n".join(out)


def md_to_html(md_path: Path) -> str:
    """Convert Marp markdown to a single HTML document for live preview."""
    try:
        import markdown
    except ImportError:
        markdown = None

    raw = md_path.read_text(encoding="utf-8")

    # Split by --- to get frontmatter and slides
    parts = re.split(r"\n---\n", raw)
    if len(parts) < 2:
        return "<p>Invalid presentation.</p>"

    frontmatter = parts[0]
    # Extract style block from frontmatter (between "style: |" and next top-level key or end)
    style_match = re.search(r"style:\s*\|\s*\n(.*?)(?=\n[A-Za-z]|\n\.\.\.|\Z)", frontmatter, re.DOTALL)
    style_html = style_match.group(1).strip() if style_match else ""
    # Unindent style (YAML uses 2-space indent)
    style_html = re.sub(r"^  ", "", style_html, flags=re.MULTILINE)

    # Slide bodies (skip empty); strip wrapper div so markdown at top is parsed
    slide_bodies = [_strip_slide_wrapper(p) for p in parts[1:] if p.strip()]

    slides_html = ""
    for body in slide_bodies:
        html = ""
        if markdown:
            try:
                html = markdown.markdown(
                    body,
                    extensions=["extra", "tables", "nl2br", "sane_lists"],
                )
            except Exception:
                pass
        if not html or ("# " in html and "<h1" not in html) or ("| " in body and "<table" not in html):
            html = _markdown_to_html_fallback(body)
        slides_html += f'<section class="slide"><div class="slide-content">{html}</div></section>\n'

    base_html = Path(__file__).parent / "templates" / "viewer_base.html"
    if base_html.exists():
        template = base_html.read_text(encoding="utf-8")
    else:
        template = VIEWER_TEMPLATE

    return template.replace("{{STYLE}}", style_html).replace("{{SLIDES}}", slides_html)


VIEWER_TEMPLATE = """<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0">
  <title>Presentation — Strique.io</title>
  <style>
    * { margin: 0; padding: 0; box-sizing: border-box; }
    body { font-family: system-ui, sans-serif; background: #1a1a1a; }
    .controls {
      position: fixed;
      bottom: 1rem;
      left: 50%;
      transform: translateX(-50%);
      display: flex;
      gap: 0.5rem;
      z-index: 100;
      background: rgba(0,0,0,0.7);
      padding: 0.5rem 1rem;
      border-radius: 8px;
    }
    .controls button {
      background: #FF4500;
      color: white;
      border: none;
      padding: 0.5rem 1rem;
      border-radius: 6px;
      cursor: pointer;
      font-weight: 600;
    }
    .controls button:hover { background: #e63900; }
    .slide-container {
      width: 100vw;
      height: 100vh;
      overflow: hidden;
      position: relative;
    }
    section.slide {
      width: 100%;
      height: 100%;
      position: absolute;
      top: 0;
      left: 0;
      display: none;
      align-items: center;
      justify-content: center;
      padding: 2rem;
    }
    section.slide.active { display: flex; }
    .slide-num { color: rgba(255,255,255,0.6); font-size: 0.875rem; margin-top: 0.5rem; }
  </style>
  <style id="marp-style">{{STYLE}}</style>
</head>
<body>
  <div class="slide-container">
    {{SLIDES}}
  </div>
  <div class="controls">
    <button type="button" id="prev">Previous</button>
    <span class="slide-num" id="slideNum">1 / 1</span>
    <button type="button" id="next">Next</button>
  </div>
  <script>
    const slides = document.querySelectorAll('section.slide');
    let idx = 0;
    function show() {
      slides.forEach((s, i) => s.classList.toggle('active', i === idx));
      document.getElementById('slideNum').textContent = (idx + 1) + ' / ' + slides.length;
    }
    document.getElementById('prev').onclick = () => { idx = Math.max(0, idx - 1); show(); };
    document.getElementById('next').onclick = () => { idx = Math.min(slides.length - 1, idx + 1); show(); };
    show();
  </script>
</body>
</html>
"""


@app.route("/")
def index():
    return send_from_directory("templates", "index.html")


@app.route("/upload", methods=["POST"])
def upload():
    if "file" not in request.files:
        return jsonify({"error": "No file provided"}), 400
    file = request.files["file"]
    if file.filename == "":
        return jsonify({"error": "No file selected"}), 400
    if not allowed_file(file.filename):
        return jsonify({"error": "Only CSV and Excel (.xlsx, .xls) files are allowed"}), 400

    gen_id = str(uuid.uuid4())[:8]
    dest_dir = app.config["GENERATED_DIR"] / gen_id
    dest_dir.mkdir(parents=True, exist_ok=True)

    ext = file.filename.rsplit(".", 1)[1].lower()
    upload_path = dest_dir / f"upload.{ext}"
    file.save(upload_path)

    api_key = os.getenv("OPENAI_API_KEY")
    if not api_key:
        return jsonify({"error": "Server missing OPENAI_API_KEY. Add it to .env to enable generation."}), 503

    try:
        generator = AdaptiveSlideGenerator(str(upload_path), api_key=api_key)
        out_path = dest_dir / "presentation.md"
        generator.generate_marp_presentation(str(out_path))
    except Exception as e:
        return jsonify({"error": str(e)}), 500

    base_url = request.host_url.rstrip("/")
    return jsonify({
        "id": gen_id,
        "download_url": f"{base_url}/download/{gen_id}",
        "download_pptx_url": f"{base_url}/download_pptx/{gen_id}",
        "view_url": f"{base_url}/view/{gen_id}",
    })


@app.route("/view/<id>")
def view(id):
    safe_id = secure_filename(id)
    if not safe_id or safe_id != id:
        abort(404)
    dest_dir = app.config["GENERATED_DIR"] / safe_id
    md_path = dest_dir / "presentation.md"
    if not dest_dir.exists() or not md_path.exists():
        abort(404)
    html = md_to_html(md_path)
    from flask import Response
    return Response(html, mimetype="text/html")


@app.route("/download/<id>")
def download(id):
    safe_id = secure_filename(id)
    if not safe_id or safe_id != id:
        abort(404)
    dest_dir = app.config["GENERATED_DIR"] / safe_id
    md_path = dest_dir / "presentation.md"
    if not dest_dir.exists() or not md_path.exists():
        abort(404)
    return send_file(
        md_path,
        as_attachment=True,
        download_name="presentation.md",
        mimetype="text/markdown",
    )


@app.route("/download_pptx/<id>")
def download_pptx(id):
    """Generate and download PPTX from markdown using Marp CLI or python-pptx."""
    safe_id = secure_filename(id)
    if not safe_id or safe_id != id:
        abort(404)
    dest_dir = app.config["GENERATED_DIR"] / safe_id
    md_path = dest_dir / "presentation.md"
    if not dest_dir.exists() or not md_path.exists():
        abort(404)
    
    pptx_path = dest_dir / "presentation.pptx"
    
    # Try Marp CLI first (if available)
    import subprocess
    import shutil
    
    marp_cli = shutil.which("marp") or shutil.which("npx")
    if marp_cli and marp_cli == "npx":
        try:
            subprocess.run(
                ["npx", "-y", "@marp-team/marp-cli", str(md_path), "-o", str(pptx_path)],
                check=True,
                timeout=60,
                capture_output=True
            )
            if pptx_path.exists():
                return send_file(
                    pptx_path,
                    as_attachment=True,
                    download_name="presentation.pptx",
                    mimetype="application/vnd.openxmlformats-officedocument.presentationml.presentation",
                )
        except (subprocess.CalledProcessError, subprocess.TimeoutExpired, FileNotFoundError):
            pass
    
    # Fallback: Use python-pptx to create styled PPTX matching preview
    try:
        from pptx import Presentation
        from pptx.util import Inches, Pt
        from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
        from pptx.dml.color import RGBColor
        
        prs = Presentation()
        prs.slide_width = Inches(10)
        prs.slide_height = Inches(7.5)
        
        # Define colors matching the preview
        ACCENT_COLOR = RGBColor(255, 69, 0)  # #FF4500
        TEXT_COLOR = RGBColor(26, 26, 26)    # #1A1A1A
        BG_COLOR = RGBColor(255, 255, 255)   # White
        GRAY_COLOR = RGBColor(102, 102, 102) # #666
        
        # Read markdown and parse slides
        md_content = md_path.read_text(encoding="utf-8")
        slides = re.split(r"\n---\n", md_content)
        
        for slide_body in slides[1:]:  # Skip frontmatter
            slide_body = slide_body.strip()
            if not slide_body or slide_body.startswith("<!--"):
                continue
            
            # Remove slide-content wrapper
            slide_body = re.sub(r'<div class="slide-content">\s*', '', slide_body)
            slide_body = re.sub(r'\s*</div>', '', slide_body)
            
            # Create slide with white background
            slide_layout = prs.slide_layouts[6]  # Blank layout
            slide = prs.slides.add_slide(slide_layout)
            background = slide.background
            fill = background.fill
            fill.solid()
            fill.fore_color.rgb = BG_COLOR
            
            # Parse markdown
            try:
                import markdown
                html_content = markdown.markdown(slide_body, extensions=["extra", "tables", "nl2br"])
            except:
                html_content = slide_body
            
            # Extract title
            title_match = re.search(r'<h1[^>]*>(.*?)</h1>', html_content, re.DOTALL)
            if not title_match:
                title_match = re.search(r'^#\s+(.+)$', slide_body, re.MULTILINE)
            title = re.sub(r'<[^>]+>', '', title_match.group(1)).strip() if title_match else None
            
            # Check slide type
            is_insight = 'insight-card' in slide_body.lower() or 'observation' in slide_body.lower()
            is_table = '<table' in html_content or '|' in slide_body
            
            # Add title with accent color
            if title:
                left = Inches(0.5)
                top = Inches(0.3)
                width = Inches(9)
                height = Inches(0.8)
                title_box = slide.shapes.add_textbox(left, top, width, height)
                title_frame = title_box.text_frame
                title_frame.text = title[:100]
                title_frame.paragraphs[0].font.size = Pt(36)
                title_frame.paragraphs[0].font.bold = True
                title_frame.paragraphs[0].font.color.rgb = TEXT_COLOR
            
            # Handle insight cards with proper styling
            if is_insight:
                obs_match = re.search(r'Observation[^<]*<p[^>]*>(.*?)</p>', html_content, re.DOTALL | re.IGNORECASE)
                imp_match = re.search(r'Implication[^<]*<p[^>]*>(.*?)</p>', html_content, re.DOTALL | re.IGNORECASE)
                act_match = re.search(r'Action[^<]*<p[^>]*>(.*?)</p>', html_content, re.DOTALL | re.IGNORECASE)
                
                top_y = Inches(1.5)
                card_width = Inches(9)
                card_height = Inches(1.5)
                spacing = Inches(0.2)
                
                if obs_match:
                    obs_text = re.sub(r'<[^>]+>', '', obs_match.group(1)).strip()[:200]
                    obs_box = slide.shapes.add_textbox(Inches(0.5), top_y, card_width, card_height)
                    obs_frame = obs_box.text_frame
                    obs_frame.text = f"📊 OBSERVATION\n{obs_text}"
                    obs_frame.paragraphs[0].font.size = Pt(12)
                    obs_frame.paragraphs[0].font.bold = True
                    obs_frame.paragraphs[0].font.color.rgb = ACCENT_COLOR
                    if len(obs_frame.paragraphs) > 1:
                        obs_frame.paragraphs[1].font.size = Pt(11)
                        obs_frame.paragraphs[1].font.color.rgb = TEXT_COLOR
                    top_y += card_height + spacing
                
                if imp_match:
                    imp_text = re.sub(r'<[^>]+>', '', imp_match.group(1)).strip()[:200]
                    imp_box = slide.shapes.add_textbox(Inches(0.5), top_y, card_width, card_height)
                    imp_frame = imp_box.text_frame
                    imp_frame.text = f"💡 IMPLICATION\n{imp_text}"
                    imp_frame.paragraphs[0].font.size = Pt(12)
                    imp_frame.paragraphs[0].font.bold = True
                    imp_frame.paragraphs[0].font.color.rgb = ACCENT_COLOR
                    if len(imp_frame.paragraphs) > 1:
                        imp_frame.paragraphs[1].font.size = Pt(11)
                        imp_frame.paragraphs[1].font.color.rgb = TEXT_COLOR
                    top_y += card_height + spacing
                
                if act_match:
                    act_text = re.sub(r'<[^>]+>', '', act_match.group(1)).strip()[:200]
                    from pptx.enum.shapes import MSO_SHAPE
                    rect = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.5), top_y, card_width, card_height)
                    rect.fill.solid()
                    rect.fill.fore_color.rgb = ACCENT_COLOR
                    rect.line.color.rgb = ACCENT_COLOR
                    
                    act_box = slide.shapes.add_textbox(Inches(0.7), top_y + Inches(0.1), card_width - Inches(0.4), card_height - Inches(0.2))
                    act_frame = act_box.text_frame
                    act_frame.text = f"🎯 ACTION\n{act_text}"
                    act_frame.paragraphs[0].font.size = Pt(12)
                    act_frame.paragraphs[0].font.bold = True
                    act_frame.paragraphs[0].font.color.rgb = BG_COLOR
                    if len(act_frame.paragraphs) > 1:
                        act_frame.paragraphs[1].font.size = Pt(11)
                        act_frame.paragraphs[1].font.color.rgb = BG_COLOR
            
            # Handle tables
            elif is_table:
                table_match = re.search(r'<table[^>]*>(.*?)</table>', html_content, re.DOTALL)
                if table_match:
                    table_html = table_match.group(1)
                    rows = re.findall(r'<tr[^>]*>(.*?)</tr>', table_html, re.DOTALL)
                    if rows:
                        table_data = []
                        for row in rows[:6]:
                            cells = re.findall(r'<t[dh][^>]*>(.*?)</t[dh]>', row, re.DOTALL)
                            table_data.append([re.sub(r'<[^>]+>', '', c).strip()[:30] for c in cells[:5]])
                        
                        if table_data:
                            table_box = slide.shapes.add_textbox(Inches(0.5), Inches(1.5), Inches(9), Inches(5))
                            table_frame = table_box.text_frame
                            table_frame.word_wrap = False
                            
                            for i, row in enumerate(table_data):
                                row_text = "  |  ".join(row)
                                if i == 0:
                                    p = table_frame.paragraphs[0]
                                    p.font.bold = True
                                    p.font.color.rgb = ACCENT_COLOR
                                else:
                                    p = table_frame.add_paragraph()
                                    p.font.color.rgb = TEXT_COLOR
                                p.text = row_text
                                p.font.size = Pt(10)
            
            # Handle regular content
            else:
                content_html = re.sub(r'<h1[^>]*>.*?</h1>', '', html_content, flags=re.DOTALL)
                content_text = re.sub(r'<[^>]+>', '', content_html)
                content_text = re.sub(r'\s+', ' ', content_text).strip()
                
                if content_text and len(content_text) > 10:
                    content_lines = [p.strip() for p in content_text.split('.') if p.strip()][:8]
                    
                    left = Inches(0.5)
                    top = Inches(1.5)
                    width = Inches(9)
                    height = Inches(5.5)
                    content_box = slide.shapes.add_textbox(left, top, width, height)
                    content_frame = content_box.text_frame
                    content_frame.word_wrap = True
                    
                    for i, line in enumerate(content_lines):
                        if i == 0:
                            p = content_frame.paragraphs[0]
                        else:
                            p = content_frame.add_paragraph()
                        p.text = line[:150]
                        p.font.size = Pt(12)
                        p.font.color.rgb = TEXT_COLOR
                        if i == 0:
                            p.font.bold = True
        
        prs.save(pptx_path)
        
        return send_file(
            pptx_path,
            as_attachment=True,
            download_name="presentation.pptx",
            mimetype="application/vnd.openxmlformats-officedocument.presentationml.presentation",
        )
    except ImportError:
        abort(503, description="PPTX generation requires python-pptx. Install with: pip3 install python-pptx")
    except Exception as e:
        import traceback
        abort(500, description=f"PPTX generation failed: {str(e)}\n{traceback.format_exc()}")


@app.route("/api/presentation/<id>")
def api_presentation(id):
    """Return raw markdown for a presentation (for optional client-side use)."""
    safe_id = secure_filename(id)
    if not safe_id or safe_id != id:
        abort(404)
    dest_dir = app.config["GENERATED_DIR"] / safe_id
    md_path = dest_dir / "presentation.md"
    if not dest_dir.exists() or not md_path.exists():
        abort(404)
    return send_file(md_path, mimetype="text/markdown")


if __name__ == "__main__":
    app.config["GENERATED_DIR"].mkdir(parents=True, exist_ok=True)
    app.run(host="0.0.0.0", port=5000, debug=True)
