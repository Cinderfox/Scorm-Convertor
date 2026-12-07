"""
Native PPTX -> HTML/CSS/SVG DOM Renderer
Converts PowerPoint slides directly into exact-geometry HTML/CSS/SVG elements
with theme color resolution, rich text, tables, embedded images, and shape IDs
for native CSS/JS animations (zero PowerPoint COM, zero slide PNG snapshots).
"""

import base64
import colorsys
import html
import os
import re
import zipfile
import xml.etree.ElementTree as ET
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE

EMU_PER_PX = 9525.0  # 96 DPI: 914400 / 96
EMU_PER_PT = 12700.0

NS = {
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
}


def _emu_to_px(emu):
    return round((emu or 0) / EMU_PER_PX, 2)


def _hex_to_rgb(hex_str):
    h = hex_str.lstrip("#")
    return tuple(int(h[i:i + 2], 16) / 255.0 for i in (0, 2, 4))


def _rgb_to_hex(r, g, b):
    return "#{:02x}{:02x}{:02x}".format(
        max(0, min(255, int(round(r * 255)))),
        max(0, min(255, int(round(g * 255)))),
        max(0, min(255, int(round(b * 255)))),
    )


def _apply_color_mods(hex_color, elem):
    if not hex_color or elem is None:
        return hex_color, 1.0
    r, g, b = _hex_to_rgb(hex_color)
    h, l, s = colorsys.rgb_to_hls(r, g, b)
    alpha = 1.0

    for child in elem:
        tag = child.tag.split("}")[-1]
        val_str = child.attrib.get("val")
        if val_str is None:
            continue
        try:
            val = int(val_str) / 100000.0
        except ValueError:
            continue
        if tag == "lumMod":
            l = l * val
        elif tag == "lumOff":
            l = l + val
        elif tag == "tint":
            r2, g2, b2 = colorsys.hls_to_rgb(h, max(0.0, min(1.0, l)), s)
            r2 = r2 * val + (1.0 - val)
            g2 = g2 * val + (1.0 - val)
            b2 = b2 * val + (1.0 - val)
            h, l, s = colorsys.rgb_to_hls(r2, g2, b2)
        elif tag == "shade":
            r2, g2, b2 = colorsys.hls_to_rgb(h, max(0.0, min(1.0, l)), s)
            r2 *= val
            g2 *= val
            b2 *= val
            h, l, s = colorsys.rgb_to_hls(r2, g2, b2)
        elif tag == "alpha":
            alpha = max(0.0, min(1.0, val))

    l = max(0.0, min(1.0, l))
    r_out, g_out, b_out = colorsys.hls_to_rgb(h, l, s)
    return _rgb_to_hex(r_out, g_out, b_out), alpha


def _extract_theme_colors(pptx_path):
    theme = {
        "dk1": "#000000",
        "lt1": "#ffffff",
        "dk2": "#1f2937",
        "lt2": "#f3f4f6",
        "accent1": "#3b82f6",
        "accent2": "#ef4444",
        "accent3": "#10b981",
        "accent4": "#8b5cf6",
        "accent5": "#06b6d4",
        "accent6": "#f59e0b",
        "hlink": "#2563eb",
        "folHlink": "#7c3aed",
    }
    try:
        with zipfile.ZipFile(pptx_path, "r") as zf:
            theme_files = [n for n in zf.namelist() if re.match(r"ppt/theme/theme\d+\.xml$", n)]
            if not theme_files:
                return theme
            root = ET.fromstring(zf.read(sorted(theme_files)[0]))
            clr_scheme = root.find(".//a:clrScheme", NS)
            if clr_scheme is None:
                return theme
            for child in clr_scheme:
                key = child.tag.split("}")[-1]
                srgb = child.find("a:srgbClr", NS)
                sys_clr = child.find("a:sysClr", NS)
                if srgb is not None and "val" in srgb.attrib:
                    theme[key] = "#" + srgb.attrib["val"].lower()
                elif sys_clr is not None and "lastClr" in sys_clr.attrib:
                    theme[key] = "#" + sys_clr.attrib["lastClr"].lower()
    except Exception:
        pass

    theme["tx1"] = theme["dk1"]
    theme["bg1"] = theme["lt1"]
    theme["tx2"] = theme["dk2"]
    theme["bg2"] = theme["lt2"]
    return theme


def _resolve_color_elem(color_parent, theme):
    """Returns CSS color string (hex or rgba) from an element containing srgbClr/schemeClr."""
    if color_parent is None:
        return None
    srgb = color_parent.find("a:srgbClr", NS)
    if srgb is not None and "val" in srgb.attrib:
        hx, alpha = _apply_color_mods("#" + srgb.attrib["val"].lower(), srgb)
        if alpha < 0.999:
            r, g, b = [int(hx[i:i + 2], 16) for i in (1, 3, 5)]
            return f"rgba({r},{g},{b},{alpha:.3f})"
        return hx

    scheme = color_parent.find("a:schemeClr", NS)
    if scheme is not None and "val" in scheme.attrib:
        base = theme.get(scheme.attrib["val"], "#000000")
        hx, alpha = _apply_color_mods(base, scheme)
        if alpha < 0.999:
            r, g, b = [int(hx[i:i + 2], 16) for i in (1, 3, 5)]
            return f"rgba({r},{g},{b},{alpha:.3f})"
        return hx
    return None


def _extract_fill_css(sp_pr, theme):
    if sp_pr is None:
        return None
    if sp_pr.find("a:noFill", NS) is not None:
        return "transparent"

    solid = sp_pr.find("a:solidFill", NS)
    if solid is not None:
        return _resolve_color_elem(solid, theme)

    grad = sp_pr.find("a:gradFill", NS)
    if grad is not None:
        stops = []
        for gs in grad.findall(".//a:gs", NS):
            pos = int(gs.attrib.get("pos", "0")) / 1000.0
            col = _resolve_color_elem(gs, theme) or "#ffffff"
            stops.append(f"{col} {pos:.1f}%")
        lin = grad.find("a:lin", NS)
        deg = 90.0
        if lin is not None and "ang" in lin.attrib:
            deg = (int(lin.attrib["ang"]) / 60000.0 + 90.0) % 360.0
        if stops:
            return f"linear-gradient({deg:.1f}deg, {', '.join(stops)})"
    return None


def _extract_line_css(sp_pr, theme):
    if sp_pr is None:
        return None
    ln = sp_pr.find("a:ln", NS)
    if ln is None or ln.find("a:noFill", NS) is not None:
        return None
    w_emu = int(ln.attrib.get("w", "12700"))
    w_px = max(1.0, round(w_emu / EMU_PER_PX, 2))
    solid = ln.find("a:solidFill", NS)
    col = _resolve_color_elem(solid, theme) if solid is not None else None
    if not col:
        return None
    dash = ln.find("a:prstDash", NS)
    style = "solid"
    if dash is not None and dash.attrib.get("val", "") in ("dash", "lgDash", "sysDash"):
        style = "dashed"
    elif dash is not None and dash.attrib.get("val", "") in ("dot", "sysDot"):
        style = "dotted"
    return f"{w_px}px {style} {col}"


def _extract_hyperlink_attrs(elem, part, slide_rId_to_idx):
    if elem is None or part is None:
        return ""
    hlink = elem.find(".//a:hlinkClick", NS)
    if hlink is None:
        return ""
    action = hlink.attrib.get("action", "")
    r_id = hlink.attrib.get(f"{{{NS['r']}}}id", "")

    if "ppaction://hlinkshowjump" in action:
        if "nextslide" in action:
            return ' data-jump-action="next"'
        if "previousslide" in action:
            return ' data-jump-action="prev"'
        if "firstslide" in action:
            return ' data-jump-action="first"'
        if "lastslide" in action:
            return ' data-jump-action="last"'

    if r_id and r_id in part.rels:
        rel = part.rels[r_id]
        if rel.is_external and rel.target_ref:
            return f' data-href="{html.escape(rel.target_ref, quote=True)}"'
        target_partname = str(getattr(rel.target_part, "partname", ""))
        if target_partname in slide_rId_to_idx:
            return f' data-jump-slide="{slide_rId_to_idx[target_partname]}"'
    return ""


def _extract_style_refs(sp_el, theme):
    """Fallback fill, line, and font color from <p:style> (fillRef / lnRef / fontRef)."""
    style_el = sp_el.find("p:style", NS)
    if style_el is None:
        return None, None, None
    fill_ref = style_el.find("a:fillRef", NS)
    ln_ref = style_el.find("a:lnRef", NS)
    font_ref = style_el.find("a:fontRef", NS)

    fill_col = None
    if fill_ref is not None and fill_ref.attrib.get("idx", "0") != "0":
        fill_col = _resolve_color_elem(fill_ref, theme)

    ln_css = None
    if ln_ref is not None and ln_ref.attrib.get("idx", "0") != "0":
        col = _resolve_color_elem(ln_ref, theme)
        if col:
            ln_css = f"1px solid {col}"

    font_col = _resolve_color_elem(font_ref, theme) if font_ref is not None else None
    return fill_col, ln_css, font_col


def _extract_shadow_css(sp_pr, theme):
    if sp_pr is None:
        return ""
    shdw = sp_pr.find("a:effectLst/a:outerShdw", NS)
    if shdw is None:
        return ""
    blur_px = round(int(shdw.attrib.get("blurRad", "38100")) / EMU_PER_PX, 1)
    dist_px = round(int(shdw.attrib.get("dist", "25400")) / EMU_PER_PX, 1)
    col = _resolve_color_elem(shdw, theme) or "rgba(0,0,0,0.22)"
    return f"box-shadow:0 {max(1.0, dist_px)}px {max(2.0, blur_px)}px {col};"


def _resolve_def_rpr(tx_body_elem, p_pr, lvl, theme, fallback_sz, fallback_col, fallback_tx_body=None):
    sz_pt = fallback_sz
    col = fallback_col
    bold = False
    candidates = []
    if fallback_tx_body is not None:
        fb_lvl = fallback_tx_body.find(f"a:lstStyle/a:lvl{lvl + 1}pPr", NS)
        if fb_lvl is not None:
            candidates.append(fb_lvl.find("a:defRPr", NS))
    if tx_body_elem is not None:
        lvl_pr = tx_body_elem.find(f"a:lstStyle/a:lvl{lvl + 1}pPr", NS)
        if lvl_pr is not None:
            candidates.append(lvl_pr.find("a:defRPr", NS))
    if p_pr is not None:
        candidates.append(p_pr.find("a:defRPr", NS))
    for def_rpr in candidates:
        if def_rpr is None:
            continue
        if "sz" in def_rpr.attrib:
            sz_pt = int(def_rpr.attrib["sz"]) / 100.0
        if "b" in def_rpr.attrib:
            bold = def_rpr.attrib.get("b") == "1"
        solid = def_rpr.find("a:solidFill", NS)
        if solid is not None:
            resolved = _resolve_color_elem(solid, theme)
            if resolved:
                col = resolved
    return sz_pt, bold, col


def _extract_spc_value(spc_el):
    if spc_el is None:
        return None
    pts = spc_el.find("a:spcPts", NS)
    if pts is not None and "val" in pts.attrib:
        return f"{(int(pts.attrib['val']) / 100.0) * 1.3333:.2f}px"
    pct = spc_el.find("a:spcPct", NS)
    if pct is not None and "val" in pct.attrib:
        return f"{int(pct.attrib['val']) / 100000.0:.3f}em"
    return None


def _render_paragraphs_html(tx_body_elem, theme, part, slide_rId_to_idx, default_size_pt=14.0, default_color=None, fallback_tx_body=None):
    if tx_body_elem is None:
        return ""
    font_scale = 1.0
    body_pr = tx_body_elem.find("a:bodyPr", NS)
    if body_pr is not None:
        norm_fit = body_pr.find("a:normAutofit", NS)
        if norm_fit is not None and "fontScale" in norm_fit.attrib:
            try:
                font_scale = max(0.3, min(1.0, int(norm_fit.attrib["fontScale"]) / 100000.0))
            except ValueError:
                pass

    out = []
    for p_el in tx_body_elem.findall("a:p", NS):
        p_pr = p_el.find("a:pPr", NS)
        algn_map = {"l": "left", "ctr": "center", "r": "right", "just": "justify"}
        algn = algn_map.get(p_pr.attrib.get("algn", "l") if p_pr is not None else "l", "left")
        lvl = int(p_pr.attrib.get("lvl", "0")) if p_pr is not None else 0
        pad_left = lvl * 18

        def_sz_pt, def_bold, def_col = _resolve_def_rpr(
            tx_body_elem, p_pr, lvl, theme, default_size_pt, default_color, fallback_tx_body=fallback_tx_body
        )

        spc_bef = _extract_spc_value(p_pr.find("a:spcBef", NS)) if p_pr is not None else None
        spc_aft = _extract_spc_value(p_pr.find("a:spcAft", NS)) if p_pr is not None else None
        mt = spc_bef or "0"
        mb = spc_aft or "0"

        line_h = "1.15"
        if p_pr is not None:
            ln_spc = p_pr.find("a:lnSpc", NS)
            if ln_spc is not None:
                pct = ln_spc.find("a:spcPct", NS)
                pts = ln_spc.find("a:spcPts", NS)
                if pct is not None and "val" in pct.attrib:
                    line_h = f"{max(0.8, int(pct.attrib['val']) / 100000.0):.3f}"
                elif pts is not None and "val" in pts.attrib:
                    line_h = f"{(int(pts.attrib['val']) / 100.0) * 1.3333:.2f}px"

        has_bullet = False
        bullet_char = ""
        bullet_col = None
        if p_pr is not None:
            if p_pr.find("a:buChar", NS) is not None:
                has_bullet = True
                bullet_char = p_pr.find("a:buChar", NS).attrib.get("char", "•")
            elif p_pr.find("a:buAutoNum", NS) is not None:
                has_bullet = True
                bullet_char = "•"
            bu_clr_el = p_pr.find("a:buClr", NS)
            if bu_clr_el is not None:
                bullet_col = _resolve_color_elem(bu_clr_el, theme)

        runs_html = []
        first_run_col = None
        for child in p_el:
            tag = child.tag.split("}")[-1]
            if tag in ("r", "fld"):
                t_el = child.find("a:t", NS)
                txt = t_el.text if (t_el is not None and t_el.text is not None) else ""
                r_pr = child.find("a:rPr", NS)
                styles = []
                if r_pr is not None:
                    sz_pt = (int(r_pr.attrib["sz"]) / 100.0) if "sz" in r_pr.attrib else def_sz_pt
                    styles.append(f"font-size:{sz_pt * font_scale * 1.3333:.2f}px")
                    if r_pr.attrib.get("b") == "1" or (def_bold and "b" not in r_pr.attrib):
                        styles.append("font-weight:700")
                    if r_pr.attrib.get("i") == "1":
                        styles.append("font-style:italic")
                    decs = []
                    if r_pr.attrib.get("u", "none") != "none":
                        decs.append("underline")
                    if r_pr.attrib.get("strike", "noStrike") != "noStrike":
                        decs.append("line-through")
                    if decs:
                        styles.append(f"text-decoration:{' '.join(decs)}")
                    latin = r_pr.find("a:latin", NS)
                    if latin is not None and "typeface" in latin.attrib:
                        tf = latin.attrib["typeface"]
                        if not tf.startswith("+"):
                            styles.append(f"font-family:'{html.escape(tf)}',sans-serif")
                    solid = r_pr.find("a:solidFill", NS)
                    col = _resolve_color_elem(solid, theme) if solid is not None else def_col
                    if col:
                        if first_run_col is None:
                            first_run_col = col
                        styles.append(f"color:{col}")
                else:
                    styles.append(f"font-size:{def_sz_pt * font_scale * 1.3333:.2f}px")
                    if def_bold:
                        styles.append("font-weight:700")
                    if def_col:
                        if first_run_col is None:
                            first_run_col = def_col
                        styles.append(f"color:{def_col}")

                h_attrs = _extract_hyperlink_attrs(r_pr, part, slide_rId_to_idx)
                safe_txt = html.escape(txt).replace("\n", "<br>")
                if h_attrs:
                    styles.append("cursor:pointer")
                    runs_html.append(f'<a class="ppt-run-link"{h_attrs} style="{";".join(styles)}">{safe_txt}</a>')
                else:
                    runs_html.append(f'<span style="{";".join(styles)}">{safe_txt}</span>')
            elif tag == "br":
                runs_html.append("<br>")

        if not runs_html:
            end_rpr = p_el.find("a:endParaRPr", NS)
            end_sz = (int(end_rpr.attrib["sz"]) / 100.0) if (end_rpr is not None and "sz" in end_rpr.attrib) else def_sz_pt
            runs_html.append(f'<span style="font-size:{end_sz * font_scale * 1.3333:.2f}px;">&nbsp;</span>')

        resolved_bu_col = bullet_col or first_run_col or def_col
        bu_style = f"margin-right:6px;{f'color:{resolved_bu_col};' if resolved_bu_col else ''}"
        bullet_span = f'<span style="{bu_style}">{html.escape(bullet_char)}</span>' if has_bullet else ""
        p_style = f"text-align:{algn};margin:{mt} 0 {mb} 0;padding-left:{pad_left}px;line-height:{line_h};word-wrap:break-word;overflow-wrap:break-word;"
        out.append(f'<p style="{p_style}">{bullet_span}{"".join(runs_html)}</p>')
    return "".join(out)


def _render_table_html(shape, theme, part, slide_rId_to_idx, left_px, top_px, width_px, height_px, z_idx=0):
    tbl = shape.table
    tbl_el = shape._element.find(".//a:tbl", NS)
    col_widths = [_emu_to_px(col.width) for col in tbl.columns]
    cols_html = "".join(f'<col style="width:{w}px;">' for w in col_widths)

    rows_html = []
    tr_elems = tbl_el.findall("a:tr", NS) if tbl_el is not None else []
    for r_idx, row in enumerate(tbl.rows):
        row_h = _emu_to_px(row.height)
        tr_el = tr_elems[r_idx] if r_idx < len(tr_elems) else None
        tc_elems = tr_el.findall("a:tc", NS) if tr_el is not None else []
        cells_html = []
        for c_idx, cell in enumerate(row.cells):
            if cell.is_spanned:
                continue
            tc_el = tc_elems[c_idx] if c_idx < len(tc_elems) else None
            tc_pr = tc_el.find("a:tcPr", NS) if tc_el is not None else None
            fill = _extract_fill_css(tc_pr, theme) or "transparent"
            anchor_map = {"t": "top", "ctr": "middle", "b": "bottom"}
            v_align = anchor_map.get(tc_pr.attrib.get("anchor", "ctr") if tc_pr is not None else "ctr", "middle")

            borders = []
            for side, css_side in (("lnL", "border-left"), ("lnR", "border-right"), ("lnT", "border-top"), ("lnB", "border-bottom")):
                ln = tc_pr.find(f"a:{side}", NS) if tc_pr is not None else None
                if ln is not None and ln.find("a:noFill", NS) is None:
                    solid = ln.find("a:solidFill", NS)
                    col = _resolve_color_elem(solid, theme) if solid is not None else None
                    if col:
                        w_px = max(1.0, round(int(ln.attrib.get("w", "12700")) / EMU_PER_PX, 2))
                        borders.append(f"{css_side}:{w_px}px solid {col}")
            if not borders:
                borders.append("border:1px solid rgba(148,163,184,0.35)")

            span_attrs = ""
            if cell.span_width > 1:
                span_attrs += f' colspan="{cell.span_width}"'
            if cell.span_height > 1:
                span_attrs += f' rowspan="{cell.span_height}"'

            tx_body = tc_el.find("a:txBody", NS) if tc_el is not None else None
            inner = _render_paragraphs_html(tx_body, theme, part, slide_rId_to_idx, default_size_pt=12.0, default_color=theme.get("tx1", "#111827"))
            pad_l = _emu_to_px(int(tc_pr.attrib.get("marL", "91440"))) if tc_pr is not None else 9.6
            pad_r = _emu_to_px(int(tc_pr.attrib.get("marR", "91440"))) if tc_pr is not None else 9.6
            pad_t = _emu_to_px(int(tc_pr.attrib.get("marT", "45720"))) if tc_pr is not None else 4.8
            pad_b = _emu_to_px(int(tc_pr.attrib.get("marB", "45720"))) if tc_pr is not None else 4.8
            td_style = f"background:{fill};vertical-align:{v_align};padding:{pad_t}px {pad_r}px {pad_b}px {pad_l}px;box-sizing:border-box;overflow:hidden;{';'.join(borders)}"
            cells_html.append(f'<td{span_attrs} style="{td_style}">{inner}</td>')
        rows_html.append(f'<tr style="height:{row_h}px;">{"".join(cells_html)}</tr>')

    tbl_style = (
        f"position:absolute;left:{left_px}px;top:{top_px}px;width:{width_px}px;height:{height_px}px;"
        "border-collapse:collapse;table-layout:fixed;box-sizing:border-box;"
    )
    s_name = html.escape(getattr(shape, "name", "") or "", quote=True)
    return f'<div class="ppt-shape" data-shape-id="{shape.shape_id}" data-shape-name="{s_name}" style="position:absolute;left:0;top:0;width:0;height:0;z-index:{z_idx};"><table style="{tbl_style}"><colgroup>{cols_html}</colgroup><tbody>{"".join(rows_html)}</tbody></table></div>'


def _find_layout_placeholder_tx_body(shape, slide_obj):
    if slide_obj is None or not getattr(shape, "is_placeholder", False):
        return None
    try:
        ph_idx = shape.placeholder_format.idx
        ph_type = shape.placeholder_format.type
        layout = slide_obj.slide_layout
        for l_ph in layout.placeholders:
            if l_ph.placeholder_format.idx == ph_idx:
                return l_ph._element.find("p:txBody", NS)
        for l_ph in layout.placeholders:
            if l_ph.placeholder_format.type == ph_type:
                return l_ph._element.find("p:txBody", NS)
    except Exception:
        pass
    return None


def _effective_theme_for_slide(slide, base_theme):
    t = dict(base_theme)
    for holder in (slide.slide_layout.slide_master, slide.slide_layout, slide):
        try:
            el = holder._element
            clr_map = el.find("p:clrMap", NS)
            if clr_map is not None:
                for k, v in clr_map.attrib.items():
                    if v in base_theme:
                        t[k] = base_theme[v]
            ovr = el.find("p:clrMapOvr/a:overrideClrMapping", NS)
            if ovr is not None:
                for k, v in ovr.attrib.items():
                    if v in base_theme:
                        t[k] = base_theme[v]
        except Exception:
            pass
    return t


def _render_shape_recursive(shape, theme, part, slide_rId_to_idx, image_data_obj, img_counter, offset_x=0, offset_y=0, scale_x=1.0, scale_y=1.0, z_idx=0, slide_obj=None):
    left_px = round(offset_x + _emu_to_px(shape.left) * scale_x, 2)
    top_px = round(offset_y + _emu_to_px(shape.top) * scale_y, 2)
    width_px = round(_emu_to_px(shape.width) * scale_x, 2)
    height_px = round(_emu_to_px(shape.height) * scale_y, 2)

    if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
        grp_sp = shape._element
        xfrm = grp_sp.find(".//p:grpSpPr/a:xfrm", NS)
        ch_off_x = ch_off_y = 0.0
        ch_sx = ch_sy = 1.0
        if xfrm is not None:
            ch_off = xfrm.find("a:chOff", NS)
            ch_ext = xfrm.find("a:chExt", NS)
            ext = xfrm.find("a:ext", NS)
            if ch_off is not None:
                ch_off_x = _emu_to_px(int(ch_off.attrib.get("x", "0")))
                ch_off_y = _emu_to_px(int(ch_off.attrib.get("y", "0")))
            if ch_ext is not None and ext is not None:
                ce_x = max(1.0, _emu_to_px(int(ch_ext.attrib.get("cx", "1"))))
                ce_y = max(1.0, _emu_to_px(int(ch_ext.attrib.get("cy", "1"))))
                e_x = _emu_to_px(int(ext.attrib.get("cx", "1")))
                e_y = _emu_to_px(int(ext.attrib.get("cy", "1")))
                ch_sx = (e_x / ce_x) * scale_x
                ch_sy = (e_y / ce_y) * scale_y

        children_html = []
        for c_idx, child in enumerate(shape.shapes):
            children_html.append(
                _render_shape_recursive(
                    child, theme, part, slide_rId_to_idx, image_data_obj, img_counter,
                    offset_x=left_px - ch_off_x * ch_sx,
                    offset_y=top_px - ch_off_y * ch_sy,
                    scale_x=ch_sx,
                    scale_y=ch_sy,
                    z_idx=c_idx,
                )
            )
        return f'<div class="ppt-shape ppt-group" data-shape-id="{shape.shape_id}" style="position:absolute;left:0;top:0;width:100%;height:100%;z-index:{z_idx};pointer-events:none;">{"".join(children_html)}</div>'

    if shape.has_table:
        return _render_table_html(shape, theme, part, slide_rId_to_idx, left_px, top_px, width_px, height_px, z_idx=z_idx)

    if shape.shape_type == MSO_SHAPE_TYPE.PICTURE or shape._element.tag.endswith("}pic"):
        try:
            img = shape.image
            ext = (img.ext or "png").lower()
            mime = "image/jpeg" if ext in ("jpg", "jpeg") else f"image/{ext}"
            img_counter[0] += 1
            img_key = f"img_{img_counter[0]}"
            b64 = base64.b64encode(img.blob).decode("ascii")
            image_data_obj[img_key] = f"data:{mime};base64,{b64}"
            rot = getattr(shape, "rotation", 0) or 0
            rot_css = f"transform:rotate({rot}deg);" if rot else ""
            c_nv_pr = shape._element.find(".//p:cNvPr", NS)
            h_attrs = _extract_hyperlink_attrs(c_nv_pr, part, slide_rId_to_idx)
            cursor_css = "cursor:pointer;" if h_attrs else ""
            has_clr_change = shape._element.find(".//a:blip/a:clrChange", NS) is not None
            blend_css = "mix-blend-mode:multiply;" if has_clr_change else ""
            alpha_fix = shape._element.find(".//a:blip/a:alphaModFix", NS)
            op_css = f"opacity:{int(alpha_fix.attrib['amt']) / 100000.0:.3f};" if (alpha_fix is not None and "amt" in alpha_fix.attrib) else ""
            style = f"position:absolute;left:{left_px}px;top:{top_px}px;width:{width_px}px;height:{height_px}px;object-fit:fill;z-index:{z_idx};{rot_css}{blend_css}{op_css}{cursor_css}"
            s_name = html.escape(getattr(shape, "name", "") or "", quote=True)
            return f'<img class="ppt-shape ppt-img" data-shape-id="{shape.shape_id}" data-shape-name="{s_name}" data-img-key="{img_key}" alt=""{h_attrs} style="{style}" />'
        except Exception:
            return ""

    # AutoShape / TextBox / Line
    sp_el = shape._element
    sp_pr = sp_el.find("p:spPr", NS)
    c_nv_pr = sp_el.find(".//p:cNvPr", NS)
    h_attrs = _extract_hyperlink_attrs(c_nv_pr, part, slide_rId_to_idx)

    c_nv_sp_pr = sp_el.find("p:nvSpPr/p:cNvSpPr", NS)
    is_txbox = (c_nv_sp_pr is not None and c_nv_sp_pr.attrib.get("txBox") == "1") or shape.is_placeholder
    style_fill, style_ln, style_font_col = _extract_style_refs(sp_el, theme)

    # Check explicit spPr fill & blipFill BEFORE falling back to <p:style/a:fillRef>
    fill_css = _extract_fill_css(sp_pr, theme)
    blip_img_key = None
    if (not fill_css or fill_css == "transparent") and sp_pr is not None:
        blip_img_key = _extract_blip_img_key(sp_pr.find("a:blipFill", NS), part, image_data_obj, img_counter)
    if not fill_css and not blip_img_key and not is_txbox:
        fill_css = style_fill
    line_css = _extract_line_css(sp_pr, theme) or (None if is_txbox else style_ln)
    shadow_css = _extract_shadow_css(sp_pr, theme)
    prst_geom = sp_pr.find("a:prstGeom", NS) if sp_pr is not None else None
    prst = prst_geom.attrib.get("prst", "") if prst_geom is not None else ""

    if shape.shape_type == MSO_SHAPE_TYPE.LINE or prst in ("line", "straightConnector1"):
        stroke_col = "#1f2937"
        stroke_w = 2
        if sp_pr is not None:
            ln = sp_pr.find("a:ln", NS)
            if ln is not None:
                stroke_w = max(1, round(int(ln.attrib.get("w", "12700")) / EMU_PER_PX))
                solid = ln.find("a:solidFill", NS)
                stroke_col = _resolve_color_elem(solid, theme) or stroke_col
        xfrm_ln = sp_pr.find("a:xfrm", NS) if sp_pr is not None else None
        fl_h = xfrm_ln is not None and xfrm_ln.attrib.get("flipH") == "1"
        fl_v = xfrm_ln is not None and xfrm_ln.attrib.get("flipV") == "1"
        x1, x2 = (width_px, 0) if fl_h else (0, width_px)
        y1, y2 = (height_px, 0) if fl_v else (0, height_px)
        svg_w = max(2, width_px)
        svg_h = max(2, height_px)
        return (
            f'<svg class="ppt-shape" data-shape-id="{shape.shape_id}" style="position:absolute;left:{left_px}px;top:{top_px}px;width:{svg_w}px;height:{svg_h}px;overflow:visible;">'
            f'<line x1="{x1}" y1="{y1}" x2="{x2}" y2="{y2}" stroke="{stroke_col}" stroke-width="{stroke_w}" />'
            f'</svg>'
        )

    radius_css = ""
    clip_css = ""
    if prst in ("roundRect", "round1Rect", "round2SameRect", "snip1Rect"):
        radius_css = "border-radius:8px;"
    elif prst == "ellipse":
        radius_css = "border-radius:50%;"
    elif prst == "triangle":
        clip_css = "clip-path:polygon(50% 0%, 0% 100%, 100% 100%);"
    elif prst == "diamond":
        clip_css = "clip-path:polygon(50% 0%, 100% 50%, 50% 100%, 0% 50%);"
    elif prst == "rightArrow":
        clip_css = "clip-path:polygon(0% 25%, 65% 25%, 65% 0%, 100% 50%, 65% 100%, 65% 75%, 0% 75%);"
    elif prst == "leftArrow":
        clip_css = "clip-path:polygon(35% 0%, 35% 25%, 100% 25%, 100% 75%, 35% 75%, 35% 100%, 0% 50%);"
    elif prst in ("chevron", "homePlate"):
        clip_css = "clip-path:polygon(0% 0%, 80% 0%, 100% 50%, 80% 100%, 0% 100%, 15% 50%);"
    elif prst == "hexagon":
        clip_css = "clip-path:polygon(25% 0%, 75% 0%, 100% 50%, 75% 100%, 25% 100%, 0% 50%);"

    xfrm = sp_pr.find("a:xfrm", NS) if sp_pr is not None else None
    flip_h = xfrm is not None and xfrm.attrib.get("flipH") == "1"
    flip_v = xfrm is not None and xfrm.attrib.get("flipV") == "1"
    rot = getattr(shape, "rotation", 0) or 0
    t_parts = []
    if rot:
        t_parts.append(f"rotate({rot}deg)")
    if flip_h:
        t_parts.append("scaleX(-1)")
    if flip_v:
        t_parts.append("scaleY(-1)")
    rot_css = f"transform:{' '.join(t_parts)};" if t_parts else ""
    bg_css = f"background:{fill_css};" if fill_css else ""
    bd_css = f"border:{line_css};" if line_css else ""
    cursor_css = "cursor:pointer;" if h_attrs else ""

    tx_body = sp_el.find("p:txBody", NS)
    body_pr = tx_body.find("a:bodyPr", NS) if tx_body is not None else None
    anchor_map = {"t": "flex-start", "ctr": "center", "b": "flex-end"}
    v_justify = anchor_map.get(body_pr.attrib.get("anchor", "t") if body_pr is not None else "t", "flex-start")

    pad_l = _emu_to_px(int(body_pr.attrib.get("lIns", "91440"))) if body_pr is not None else 9.6
    pad_r = _emu_to_px(int(body_pr.attrib.get("rIns", "91440"))) if body_pr is not None else 9.6
    pad_t = _emu_to_px(int(body_pr.attrib.get("tIns", "45720"))) if body_pr is not None else 4.8
    pad_b = _emu_to_px(int(body_pr.attrib.get("bIns", "45720"))) if body_pr is not None else 4.8

    def_txt_col = style_font_col or theme.get("tx1", "#111827")
    fb_tx_body = _find_layout_placeholder_tx_body(shape, slide_obj)
    inner_html = _render_paragraphs_html(
        tx_body, theme, part, slide_rId_to_idx, default_size_pt=14.0, default_color=def_txt_col, fallback_tx_body=fb_tx_body
    )
    blip_tag = (
        f'<img data-img-key="{blip_img_key}" alt="" style="position:absolute;inset:0;width:100%;height:100%;object-fit:cover;pointer-events:none;border-radius:inherit;" />'
        if blip_img_key else ""
    )
    nowrap_css = "white-space:nowrap;" if (body_pr is not None and body_pr.attrib.get("wrap") == "none") else ""
    cust_geom = sp_pr.find("a:custGeom", NS) if (sp_pr is not None and not prst) else None
    cust_svg_tag = ""
    if cust_geom is not None:
        cust_svg_tag = _render_custgeom_svg(cust_geom, sp_pr, fill_css, line_css, theme, shape.width, shape.height)
        if cust_svg_tag:
            bg_css = "background:transparent;"
            bd_css = ""

    div_style = (
        f"position:absolute;left:{left_px}px;top:{top_px}px;width:{width_px}px;height:{height_px}px;z-index:{z_idx};"
        f"box-sizing:border-box;display:flex;flex-direction:column;justify-content:{v_justify};"
        f"padding:{pad_t}px {pad_r}px {pad_b}px {pad_l}px;overflow:visible;"
        f"{bg_css}{bd_css}{shadow_css}{radius_css}{clip_css}{rot_css}{nowrap_css}{cursor_css}"
    )
    s_name = html.escape(getattr(shape, "name", "") or "", quote=True)
    return f'<div class="ppt-shape"{h_attrs} data-shape-id="{shape.shape_id}" data-shape-name="{s_name}" style="{div_style}">{cust_svg_tag}{blip_tag}<div style="position:relative;z-index:1;">{inner_html}</div></div>'


def _render_custgeom_svg(cust_geom, sp_pr, fill_css, line_css, theme, shape_w_emu, shape_h_emu):
    """Convert OpenXML <a:custGeom><a:pathLst> vector paths into an inline SVG overlay."""
    import math
    path_lst = cust_geom.find("a:pathLst", NS)
    if path_lst is None:
        return ""
    paths = path_lst.findall("a:path", NS)
    if not paths:
        return ""

    svg_fill = fill_css if (fill_css and not fill_css.startswith("linear-gradient")) else "none"
    if svg_fill == "transparent":
        svg_fill = "none"
    svg_stroke = "none"
    svg_sw = 0
    if sp_pr is not None:
        ln = sp_pr.find("a:ln", NS)
        if ln is not None and ln.find("a:noFill", NS) is None:
            solid = ln.find("a:solidFill", NS)
            col = _resolve_color_elem(solid, theme) if solid is not None else None
            if col:
                svg_stroke = col
                svg_sw = max(1.0, round(int(ln.attrib.get("w", "12700")) / EMU_PER_PX, 2))

    vb_w = 1
    vb_h = 1
    svg_paths = []
    for p_el in paths:
        pw = int(p_el.attrib.get("w") or max(1, int(shape_w_emu or 1)))
        ph = int(p_el.attrib.get("h") or max(1, int(shape_h_emu or 1)))
        vb_w = max(vb_w, pw)
        vb_h = max(vb_h, ph)
        cmds = []
        cur_x, cur_y = 0.0, 0.0
        for child in p_el:
            tag = child.tag.split("}")[-1]
            if tag == "moveTo":
                pt = child.find("a:pt", NS)
                if pt is not None:
                    cur_x, cur_y = float(pt.attrib.get("x", 0)), float(pt.attrib.get("y", 0))
                    cmds.append(f"M{cur_x:g} {cur_y:g}")
            elif tag == "lnTo":
                pt = child.find("a:pt", NS)
                if pt is not None:
                    cur_x, cur_y = float(pt.attrib.get("x", 0)), float(pt.attrib.get("y", 0))
                    cmds.append(f"L{cur_x:g} {cur_y:g}")
            elif tag == "cubicBezTo":
                pts = child.findall("a:pt", NS)
                if len(pts) == 3:
                    coords = []
                    for pt in pts:
                        coords.append(f"{float(pt.attrib.get('x', 0)):g} {float(pt.attrib.get('y', 0)):g}")
                    cur_x, cur_y = float(pts[2].attrib.get("x", 0)), float(pts[2].attrib.get("y", 0))
                    cmds.append("C" + " ".join(coords))
            elif tag == "quadBezTo":
                pts = child.findall("a:pt", NS)
                if len(pts) == 2:
                    c1 = f"{float(pts[0].attrib.get('x', 0)):g} {float(pts[0].attrib.get('y', 0)):g}"
                    cur_x, cur_y = float(pts[1].attrib.get("x", 0)), float(pts[1].attrib.get("y", 0))
                    cmds.append(f"Q{c1} {cur_x:g} {cur_y:g}")
            elif tag == "arcTo":
                rx = float(child.attrib.get("wR", 0))
                ry = float(child.attrib.get("hR", 0))
                st_ang = float(child.attrib.get("stAng", 0)) / 60000.0
                sw_ang = float(child.attrib.get("swAng", 0)) / 60000.0
                if rx > 0 and ry > 0:
                    st_rad = math.radians(st_ang)
                    en_rad = math.radians(st_ang + sw_ang)
                    cx = cur_x - rx * math.cos(st_rad)
                    cy = cur_y - ry * math.sin(st_rad)
                    cur_x = cx + rx * math.cos(en_rad)
                    cur_y = cy + ry * math.sin(en_rad)
                    large = 1 if abs(sw_ang) > 180.0 else 0
                    sweep = 1 if sw_ang >= 0 else 0
                    cmds.append(f"A{rx:g} {ry:g} 0 {large} {sweep} {cur_x:g} {cur_y:g}")
            elif tag == "close":
                cmds.append("Z")
        if cmds:
            p_fill = "none" if p_el.attrib.get("fill") == "none" else svg_fill
            p_stroke = "none" if p_el.attrib.get("stroke") == "0" else svg_stroke
            svg_paths.append(
                f'<path d="{" ".join(cmds)}" fill="{p_fill}" stroke="{p_stroke}" stroke-width="{svg_sw}" vector-effect="non-scaling-stroke" />'
            )
    if not svg_paths:
        return ""
    return (
        f'<svg viewBox="0 0 {vb_w} {vb_h}" preserveAspectRatio="none" '
        f'style="position:absolute;inset:0;width:100%;height:100%;pointer-events:none;overflow:visible;">'
        f'{"".join(svg_paths)}</svg>'
    )


def _extract_blip_img_key(blip_fill_el, part, image_data_obj, img_counter):
    if blip_fill_el is None or part is None:
        return None
    blip = blip_fill_el.find("a:blip", NS)
    if blip is None:
        return None
    r_id = blip.attrib.get(f"{{{NS['r']}}}embed")
    if not r_id or r_id not in part.rels:
        return None
    try:
        target_part = part.rels[r_id].target_part
        blob = target_part.blob
        ct = getattr(target_part, "content_type", "") or ""
        ext = "png"
        if "jpeg" in ct or "jpg" in ct:
            ext = "jpg"
        elif "svg" in ct:
            ext = "svg"
        elif "gif" in ct:
            ext = "gif"
        img_counter[0] += 1
        img_key = f"img_{img_counter[0]}"
        b64 = base64.b64encode(blob).decode("ascii")
        image_data_obj[img_key] = f"data:image/{'jpeg' if ext == 'jpg' else ext};base64,{b64}"
        return img_key
    except Exception:
        return None


def _extract_slide_bg(slide, theme, image_data_obj, img_counter):
    for holder in (slide, slide.slide_layout, slide.slide_layout.slide_master):
        try:
            bg_el = holder._element.find("p:cSld/p:bg", NS)
            if bg_el is None:
                continue
            bg_pr = bg_el.find("p:bgPr", NS)
            if bg_pr is not None:
                blip_fill = bg_pr.find("a:blipFill", NS)
                if blip_fill is not None:
                    img_key = _extract_blip_img_key(blip_fill, holder.part, image_data_obj, img_counter)
                    if img_key:
                        return "#ffffff", img_key
                css = _extract_fill_css(bg_pr, theme)
                if css and css != "transparent":
                    return css, None
            bg_ref = bg_el.find("p:bgRef", NS)
            if bg_ref is not None:
                col = _resolve_color_elem(bg_ref, theme)
                if col:
                    return col, None
        except Exception:
            continue
    return "#ffffff", None


def render_pptx_to_native_dom(pptx_file_path):
    """
    Renders every slide of a .pptx file into exact-geometry HTML/CSS/SVG DOM strings
    plus extracted embedded images (data URIs). No PowerPoint COM or slide PNGs used.
    Returns: (slide_w_px, slide_h_px, slides_html_list, image_data_obj)
    """
    prs = Presentation(pptx_file_path)
    theme = _extract_theme_colors(pptx_file_path)
    slide_w_px = max(320, round(_emu_to_px(prs.slide_width)))
    slide_h_px = max(180, round(_emu_to_px(prs.slide_height)))

    slide_rId_to_idx = {}
    for idx, s in enumerate(prs.slides):
        slide_rId_to_idx[str(s.part.partname)] = idx

    image_data_obj = {}
    img_counter = [0]
    slides_html_list = []

    for slide in prs.slides:
        slide_theme = _effective_theme_for_slide(slide, theme)
        bg_css, bg_img_key = _extract_slide_bg(slide, slide_theme, image_data_obj, img_counter)
        bg_layer = []
        master_layer = []
        layout_layer = []
        slide_layer = []

        if bg_img_key:
            bg_layer.append(
                f'<img class="ppt-bg-img" data-img-key="{bg_img_key}" alt="" '
                f'style="position:absolute;inset:0;width:100%;height:100%;object-fit:cover;pointer-events:none;z-index:0;" />'
            )

        # Include master and layout shapes in explicit z-index layers behind slide content
        show_master = slide._element.attrib.get("showMasterSp", "1") != "0"
        if show_master:
            layout = slide.slide_layout
            if layout._element.attrib.get("showMasterSp", "1") != "0":
                master = layout.slide_master
                for z_i, m_shape in enumerate(master.shapes):
                    if not m_shape.is_placeholder or m_shape.shape_type == MSO_SHAPE_TYPE.PICTURE or m_shape._element.tag.endswith("}pic"):
                        master_layer.append(
                            _render_shape_recursive(
                                m_shape, slide_theme, master.part, slide_rId_to_idx, image_data_obj, img_counter, z_idx=z_i
                            )
                        )
            for z_i, l_shape in enumerate(layout.shapes):
                if not l_shape.is_placeholder or l_shape.shape_type == MSO_SHAPE_TYPE.PICTURE or l_shape._element.tag.endswith("}pic"):
                    layout_layer.append(
                        _render_shape_recursive(
                            l_shape, slide_theme, layout.part, slide_rId_to_idx, image_data_obj, img_counter, z_idx=z_i
                        )
                    )

        for z_i, shape in enumerate(slide.shapes):
            slide_layer.append(
                _render_shape_recursive(
                    shape, slide_theme, slide.part, slide_rId_to_idx, image_data_obj, img_counter, z_idx=z_i, slide_obj=slide
                )
            )

        layers_html = (
            f'{"".join(bg_layer)}'
            f'<div class="ppt-master-layer" style="position:absolute;inset:0;z-index:0;pointer-events:none;">{"".join(master_layer)}</div>'
            f'<div class="ppt-layout-layer" style="position:absolute;inset:0;z-index:1;pointer-events:none;">{"".join(layout_layer)}</div>'
            f'<div class="ppt-slide-layer" style="position:absolute;inset:0;z-index:2;">{"".join(slide_layer)}</div>'
        )

        slide_dom = (
            f'<div class="ppt-slide-root" style="position:relative;width:{slide_w_px}px;height:{slide_h_px}px;'
            f'background:{bg_css};overflow:hidden;font-family:\'Calibri\',\'Segoe UI\',sans-serif;">'
            f'{layers_html}'
            f'</div>'
        )
        slides_html_list.append(slide_dom)

    return slide_w_px, slide_h_px, slides_html_list, image_data_obj
