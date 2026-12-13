import ast, re, sys
from pptx import Presentation

PPTX = sys.argv[1] if len(sys.argv) > 1 else r"C:\Users\Omar Arafa\.gemini\antigravity\scratch\creative_v3\c3_unanimated.pptx"
prs = Presentation(PPTX)

issues = []
for idx, slide in enumerate(prs.slides, 1):
    # Check bounds & text boxes
    text_boxes = []
    for sh in slide.shapes:
        x_in = sh.left / 914400.0
        y_in = sh.top / 914400.0
        w_in = sh.width / 914400.0
        h_in = sh.height / 914400.0
        if sh.shape_id != 2 and idx not in (1, 32):
            if x_in < 0.70 or x_in + w_in > 19.30 or y_in < 0.25 or y_in + h_in > 10.80:
                issues.append(f"[BOUNDS] S{idx:02d} id={sh.shape_id} ({x_in:.2f},{y_in:.2f},{w_in:.2f}x{h_in:.2f})")

        if not sh.has_text_frame:
            continue
        txt = sh.text_frame.text
        if not txt.strip():
            continue
        text_boxes.append((sh.shape_id, x_in, y_in, w_in, h_in, txt.strip()[:30]))

        ml = (sh.text_frame.margin_left or 0) / 914400.0
        mr = (sh.text_frame.margin_right or 0) / 914400.0
        mt = (sh.text_frame.margin_top or 0) / 914400.0
        mb = (sh.text_frame.margin_bottom or 0) / 914400.0
        # Rounded rectangle shapes have internal corner inset in PowerPoint
        corner_inset = 0.12 if sh.shape_type == 1 else 0.0
        avail_w = max(0.05, w_in - ml - mr - corner_inset)
        avail_h = max(0.05, h_in - mt - mb)

        est_h = 0.0
        for p in sh.text_frame.paragraphs:
            ptxt = p.text
            if not ptxt:
                continue
            pts = [r.font.size.pt for r in p.runs if r.font.size]
            fnames = [r.font.name for r in p.runs if r.font.name]
            pt = max(pts) if pts else 18.0
            fn = fnames[0] if fnames else "Inter"
            if fn and "Gatwick" in fn:
                wf = 0.80
            elif fn and "Consolas" in fn:
                wf = 0.61
            else:
                upper_ratio = sum(1 for c in ptxt if c.isupper()) / max(len(ptxt), 1)
                wf = 0.65 if upper_ratio > 0.6 else 0.55
            line_w = len(ptxt) * wf * (pt / 72.0)
            n_lines = max(1, int(line_w / avail_w) + (1 if line_w > avail_w * 1.02 else 0))
            lsp = p.line_spacing if isinstance(p.line_spacing, float) else 1.18
            est_h += n_lines * (pt / 72.0) * lsp + ((p.space_after.pt / 72.0) if p.space_after else 0.0)

            if sh.shape_id == 9 and n_lines > 1:
                issues.append(f"[TITLE WRAP] S{idx:02d} pt={pt} fn={fn}: '{ptxt}' ({line_w:.2f}\" > {avail_w:.2f}\")")
            elif h_in <= 0.60 and len(sh.text_frame.paragraphs) == 1 and n_lines > 1:
                issues.append(f"[SINGLE-LINE WRAP] S{idx:02d} id={sh.shape_id} ({w_in:.2f}x{h_in:.2f}, pt={pt}, fn={fn}): '{ptxt}' -> {n_lines} lines ({line_w:.2f}\" > {avail_w:.2f}\")")

        if est_h > avail_h * 1.05:
            issues.append(f"[HEIGHT OVERFLOW] S{idx:02d} id={sh.shape_id} ({w_in:.2f}x{h_in:.2f}): est={est_h:.2f}\" > avail={avail_h:.2f}\" | '{txt.replace(chr(10),' / ')[:55]}'")

    # Check text-to-text overlaps on same slide!
    for i in range(len(text_boxes)):
        id1, x1, y1, w1, h1, t1 = text_boxes[i]
        for j in range(i + 1, len(text_boxes)):
            id2, x2, y2, w2, h2, t2 = text_boxes[j]
            ox = min(x1 + w1, x2 + w2) - max(x1, x2)
            oy = min(y1 + h1, y2 + h2) - max(y1, y2)
            if ox > 0.06 and oy > 0.06:
                issues.append(f"[TEXT OVERLAP] S{idx:02d} id={id1}('{t1}') <-> id={id2}('{t2}') by {ox:.2f}x{oy:.2f}\"")

# Check AST string literals for missing space adjacent to backtick spans (`foo`Bar or Bar`foo`)
from pathlib import Path as _Path
_parts_dir = _Path(__file__).resolve().parent.parent / "parts"
for path in sorted(_parts_dir.glob("part_*.py")):
    tree = ast.parse(path.read_text(encoding="utf-8"))
    for node in ast.walk(tree):
        if isinstance(node, ast.Constant) and isinstance(node.value, str) and "`" in node.value:
            # Strip valid `foo` spans one by one and check neighbors
            parts = re.split(r"(`[^`]+`)", node.value)
            for k, part in enumerate(parts):
                if part.startswith("`") and part.endswith("`"):
                    if k > 0 and parts[k - 1] and parts[k - 1][-1].isalnum():
                        issues.append(f"[BACKTICK SPACE] {path.name}: '{parts[k-1][-8:]}{part}'")
                    if k + 1 < len(parts) and parts[k + 1] and parts[k + 1][0].isalnum():
                        issues.append(f"[BACKTICK SPACE] {path.name}: '{part}{parts[k+1][:8]}'")

print(f"Total issues found: {len(issues)}")
for iss in issues:
    print(" ", iss)
sys.exit(1 if issues else 0)
