"""
B2B Enterprise PowerPoint to HTML & SCORM Converter Engine
Engineered for corporate enterprise presentations:
- High-fidelity multi-wave progressive animation timeline & delay extraction.
- Native PowerPoint COM Full HD 1080p export.
- Exact same outer design, light theme, left-side notes drawer, and controls as the standard converter.
- Interactive slide-to-slide jump hotspots.
- Lightweight SCORM 1.2 ZIP packages with zero-alert cross-origin API adapter & bookmarking.
"""

import os
import sys
import io
import re
import copy
import json
import base64
import zipfile
import shutil
import tempfile
import subprocess
import xml.etree.ElementTree as ET

# Base directory for schemas and assets
if getattr(sys, 'frozen', False):
    ENGINE_DIR = getattr(sys, '_MEIPASS', os.path.dirname(sys.executable))
else:
    ENGINE_DIR = os.path.dirname(os.path.abspath(__file__))

# ---------------------------------------------------------------------------
# Animation flow model
#
# Every slide's build sequence is read from the uploaded file (PowerPoint's own
# timeline through COM, and the slide XML as an independent second source) into
# one neutral list of effects, and a single builder turns that list into the steps
# the player runs. Nothing in here depends on a particular deck: slide numbers,
# shape names / ids, group counts and timings all come from the file.
#
#   effect = {sid, trig: click|after|with, delay (ms), dur (ms),
#             kind: entr|exit|path|emph|other, path: (dx, dy) | None, media: bool}
#   step   = one picture the player shows. A "group" (an On Click / After Previous
#            effect plus its With Previous siblings) becomes one step, or several
#            automatic sub-steps when its effects start at clearly different times.
# ---------------------------------------------------------------------------

_NS_P = 'http://schemas.openxmlformats.org/presentationml/2006/main'
_NS_A = 'http://schemas.openxmlformats.org/drawingml/2006/main'
_NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
_PNS = {'p': _NS_P, 'a': _NS_A, 'r': _NS_R}

B2B_FIRST_STEP_LEAD_IN_MS = 250     # pause before the first automatic step of a slide
B2B_MIN_STEP_INTERVAL_MS = 120      # never flip steps faster than this
B2B_MIN_FADE_MS = 150
B2B_MAX_FADE_MS = 2000
B2B_MAX_STEPS_PER_SLIDE = 80        # beyond this, staggered sub-steps are merged
B2B_SUBSTEP_MERGE_MS = (200, 400, 800, 1600, 10 ** 9)


def _b2b_log(msg):
    print(f"[B2B-TIMELINE] {msg}", flush=True)


def _to_ms(value):
    try:
        return max(0, int(str(value).strip()))
    except (TypeError, ValueError):
        return 0


def _norm_effect_kind(preset_class):
    return {'entr': 'entr', 'exit': 'exit', 'path': 'path', 'emph': 'emph'}.get(preset_class, 'other')


def _parse_motion_path_end(path):
    """
    End point (dx, dy) of an OOXML motion path such as "M 0 0 L -0.36 0.14 E", as
    fractions of the slide size, or None when the path cannot be understood.
    Supports M / L / C / Q / Z / E with upper case (absolute) and lower case (relative).
    """
    if not path:
        return None
    tokens = re.findall(r'[A-Za-z]|-?\d*\.?\d+(?:[eE][-+]?\d+)?', str(path))
    cur = (0.0, 0.0)
    start = (0.0, 0.0)
    i = 0
    cmd = None
    arity = {'M': 2, 'L': 2, 'C': 6, 'Q': 4}
    try:
        while i < len(tokens):
            t = tokens[i]
            if t.isalpha():
                cmd = t
                i += 1
                if cmd in ('Z', 'z', 'X', 'x'):
                    cur = start
                elif cmd in ('E', 'e'):
                    break
                continue
            up = (cmd or '').upper()
            if up not in arity:
                return None
            n = arity[up]
            nums = [float(x) for x in tokens[i:i + n]]
            if len(nums) < n:
                return None
            i += n
            x, y = nums[-2], nums[-1]
            if cmd.islower():
                x, y = cur[0] + x, cur[1] + y
            cur = (x, y)
            if up == 'M':
                start = cur
    except (ValueError, IndexError):
        return None
    return (round(cur[0], 5), round(cur[1], 5))


def _map_ppt_preset(preset_class, preset_id, subtype):
    """Minimal fallback preset only when an OpenXML effect has no SMIL ops (e.g. Appear/Disappear)."""
    pid = str(preset_id or "")
    if preset_class == "emph":
        return "pulse"
    if preset_class == "exit":
        return "disappear" if pid == "1" else "fade-out"
    return "appear" if pid == "1" else "fade"


def _parse_smil_val(raw):
    """Sanitize an OpenXML SMIL value/expression (e.g. '#ppt_y+0.05', '1+#ppt_h/2', 'sin(2*pi*$)')."""
    if raw is None:
        return None
    s = str(raw).strip()
    if not s:
        return None
    if re.fullmatch(r'[\d\s+\-*/().eE#ppt_xywhrsincotaqblp$]+', s):
        try:
            return round(float(s), 4)
        except ValueError:
            return s
    return None


def _parse_motion_waypoints(path_str):
    """Extract normalized [dx, dy] waypoints from an OpenXML animMotion path."""
    if not path_str:
        return []
    tokens = re.findall(r'[A-Za-z]|[-+]?\d*\.?\d+(?:[eE][-+]?\d+)?', path_str)
    pts = []
    cur = [0.0, 0.0]
    start = [0.0, 0.0]
    i = 0
    cmd = None
    arity = {'M': 2, 'L': 2, 'T': 2, 'H': 1, 'V': 1, 'C': 6, 'S': 4, 'Q': 4, 'A': 7}
    try:
        while i < len(tokens):
            tok = tokens[i]
            if tok.isalpha():
                cmd = tok
                i += 1
                if cmd in ('Z', 'z', 'X', 'x'):
                    cur = list(start)
                    pts.append([round(cur[0], 4), round(cur[1], 4)])
                elif cmd in ('E', 'e'):
                    break
                continue
            up = (cmd or '').upper()
            n = arity.get(up)
            if not n or i + n > len(tokens):
                break
            nums = [float(x) for x in tokens[i:i + n]]
            i += n
            if up == 'H':
                x = cur[0] + nums[0] if cmd.islower() else nums[0]
                cur = [x, cur[1]]
            elif up == 'V':
                y = cur[1] + nums[0] if cmd.islower() else nums[0]
                cur = [cur[0], y]
            elif up == 'C':
                x0, y0 = cur
                dx, dy = (x0, y0) if cmd.islower() else (0.0, 0.0)
                x1, y1 = nums[0] + dx, nums[1] + dy
                x2, y2 = nums[2] + dx, nums[3] + dy
                x3, y3 = nums[4] + dx, nums[5] + dy
                for t in (0.25, 0.5, 0.75, 1.0):
                    mt = 1.0 - t
                    bx = mt**3 * x0 + 3 * mt**2 * t * x1 + 3 * mt * t**2 * x2 + t**3 * x3
                    by = mt**3 * y0 + 3 * mt**2 * t * y1 + 3 * mt * t**2 * y2 + t**3 * y3
                    pts.append([round(bx, 4), round(by, 4)])
                cur = [x3, y3]
                continue
            else:
                x, y = nums[-2], nums[-1]
                if cmd.islower():
                    x += cur[0]
                    y += cur[1]
                cur = [x, y]
            if up == 'M':
                start = list(cur)
            pts.append([round(cur[0], 4), round(cur[1], 4)])
    except (ValueError, IndexError):
        pass
    return pts


def _cbhvr_timing(node):
    """Return (dur_ms, delay_ms, accel, decel, bounce_end) from a SMIL primitive's child p:cBhvr/p:cTn."""
    bhvr = node.find('p:cBhvr', _PNS)
    if bhvr is None:
        return 0, 0, 0.0, 0.0, 0.0
    ctn = bhvr.find('p:cTn', _PNS)
    if ctn is None:
        return 0, 0, 0.0, 0.0, 0.0
    dur = _to_ms(ctn.attrib.get('dur')) if ctn.attrib.get('dur', '').isdigit() else 0
    cond = ctn.find('p:stCondLst/p:cond', _PNS)
    delay = _to_ms(cond.attrib.get('delay')) if cond is not None else 0
    def _pct(attr_name):
        try:
            return round(max(0.0, min(1.0, float(ctn.attrib.get(attr_name, 0)) / 100000.0)), 3)
        except ValueError:
            return 0.0
    return dur, delay, _pct('accel'), _pct('decel'), _pct('bounceEnd')


def _extract_srgb(el):
    if el is None:
        return None
    for ch in el.iter():
        if ch.tag.split('}')[-1] == 'srgbClr' and ch.attrib.get('val'):
            return '#' + ch.attrib['val'].strip().lstrip('#')
    return None


def _extract_smil_ops(container):
    """Extract raw OpenXML SMIL animation primitives (anim, animScale, animRot, animMotion, animEffect, animClr)."""
    ops = []
    for node in container.iter():
        tag = node.tag.split('}')[-1]
        if tag not in ('animEffect', 'animScale', 'animRot', 'animMotion', 'anim', 'animClr'):
            continue
        dur, delay, accel, decel, bounce_end = _cbhvr_timing(node)
        extra = {}
        if accel:
            extra['accel'] = accel
        if decel:
            extra['decel'] = decel
        if bounce_end:
            extra['bounceEnd'] = bounce_end
        if tag == 'animClr':
            bhvr = node.find('p:cBhvr', _PNS)
            attr_el = bhvr.find('p:attrNameLst/p:attrName', _PNS) if bhvr is not None else None
            attr = (attr_el.text or '').strip() if attr_el is not None else 'fillcolor'
            fc = _extract_srgb(node.find('p:from', _PNS))
            tc = _extract_srgb(node.find('p:to', _PNS))
            if fc or tc:
                ops.append({'op': 'clr', 'attr': attr, 'from': fc, 'to': tc, 'dur': dur, 'delay': delay, **extra})
        elif tag == 'animEffect':
            flt = node.attrib.get('filter', '').strip()
            trn = node.attrib.get('transition', 'in').strip()
            if flt:
                ops.append({'op': 'effect', 'filter': flt, 'dir': trn, 'dur': dur, 'delay': delay, **extra})
        elif tag == 'animScale':
            op = {'op': 'scale', 'dur': dur, 'delay': delay, **extra}
            for k in ('from', 'to', 'by'):
                el = node.find(f'p:{k}', _PNS)
                if el is not None:
                    try:
                        op[k] = [round(float(el.attrib.get('x', 100000)) / 100000.0, 4),
                                 round(float(el.attrib.get('y', 100000)) / 100000.0, 4)]
                    except ValueError:
                        pass
            if any(k in op for k in ('from', 'to', 'by')):
                ops.append(op)
        elif tag == 'animRot':
            op = {'op': 'rot', 'dur': dur, 'delay': delay, **extra}
            for k in ('from', 'to', 'by'):
                if k in node.attrib:
                    try:
                        op[k] = round(float(node.attrib[k]) / 60000.0, 2)
                    except ValueError:
                        pass
            if any(k in op for k in ('from', 'to', 'by')):
                ops.append(op)
        elif tag == 'animMotion':
            pts = _parse_motion_waypoints(node.attrib.get('path'))
            if len(pts) >= 2:
                ops.append({'op': 'motion', 'pts': pts, 'dur': dur, 'delay': delay, **extra})
        elif tag == 'anim':
            bhvr = node.find('p:cBhvr', _PNS)
            attr_el = bhvr.find('p:attrNameLst/p:attrName', _PNS) if bhvr is not None else None
            attr = (attr_el.text or '').strip() if attr_el is not None else ''
            if not attr or attr == 'style.visibility':
                continue
            kfs = []
            tav_lst = node.find('p:tavLst', _PNS)
            if tav_lst is not None:
                for tav in tav_lst.findall('p:tav', _PNS):
                    tm_raw = tav.attrib.get('tm', '0')
                    try:
                        t = round(max(0.0, min(1.0, float(tm_raw) / 100000.0)), 4)
                    except ValueError:
                        t = 0.0
                    val_el = tav.find('p:val', _PNS)
                    raw_v = None
                    if val_el is not None:
                        for child in val_el:
                            if 'val' in child.attrib:
                                raw_v = child.attrib['val']
                                break
                    if raw_v is None and 'fmla' in tav.attrib:
                        raw_v = tav.attrib['fmla']
                    parsed = _parse_smil_val(raw_v)
                    if parsed is not None:
                        kfs.append({'t': t, 'v': parsed})
            by_v = _parse_smil_val(node.attrib.get('by'))
            from_v = _parse_smil_val(node.attrib.get('from'))
            to_v = _parse_smil_val(node.attrib.get('to'))
            if kfs or by_v is not None or (from_v is not None and to_v is not None):
                op = {'op': 'anim', 'attr': attr, 'dur': dur, 'delay': delay, **extra}
                if node.attrib.get('calcmode') == 'discrete':
                    op['calc'] = 'discrete'
                if kfs:
                    op['kfs'] = kfs
                if by_v is not None:
                    op['by'] = by_v
                if from_v is not None:
                    op['from'] = from_v
                if to_v is not None:
                    op['to'] = to_v
                ops.append(op)
    return ops


def _xml_effects_in(container, inherited_delay=0):
    """Effects (document order) under a main sequence / interactive sequence node."""
    out = []
    for child in container:
        tag = child.tag.split('}')[-1]
        if tag == 'cTn':
            preset_class = child.attrib.get('presetClass')
            cond = child.find('p:stCondLst/p:cond', _PNS)
            own_delay = _to_ms(cond.attrib.get('delay')) if cond is not None else 0
            total_delay = inherited_delay + own_delay
            if preset_class:
                preset_id = child.attrib.get('presetID', '')
                preset_subtype = child.attrib.get('presetSubtype', '')
                node_type = child.attrib.get('nodeType', '')
                trig = 'click' if node_type == 'clickEffect' else ('after' if node_type == 'afterEffect' else 'with')
                sids = []
                prg = None
                for s in child.iter('{%s}spTgt' % _NS_P):
                    sp = s.attrib.get('spid')
                    if sp is not None and sp not in sids:
                        sids.append(sp)
                    if prg is None:
                        pr = s.find('.//p:pRg', _PNS)
                        if pr is not None:
                            try:
                                prg = [int(pr.attrib.get('st', 0)), int(pr.attrib.get('end', 0))]
                            except ValueError:
                                pass
                if sids:
                    dur = 0
                    for d in child.iter('{%s}cTn' % _NS_P):
                        if d is child:
                            continue
                        v = d.attrib.get('dur')
                        if v and v.isdigit():
                            dur = max(dur, int(v))
                    path = None
                    for am in child.iter('{%s}animMotion' % _NS_P):
                        path = _parse_motion_path_end(am.attrib.get('path'))
                        if path:
                            break
                    try:
                        sid = int(sids[0])
                        ops = _extract_smil_ops(child)
                        iter_info = None
                        it_el = child.find('.//p:iterate', _PNS)
                        if it_el is not None and it_el.attrib.get('type') in ('wd', 'lt'):
                            step_ms = 50
                            pct_el = it_el.find('p:tmPct', _PNS)
                            abs_el = it_el.find('p:tmAbs', _PNS)
                            if abs_el is not None and abs_el.attrib.get('val', '').isdigit():
                                step_ms = int(abs_el.attrib['val'])
                            elif pct_el is not None and pct_el.attrib.get('val', '').isdigit():
                                step_ms = max(20, int(round((dur or 400) * int(pct_el.attrib['val']) / 100000.0)))
                            iter_info = {'type': it_el.attrib['type'], 'stepMs': step_ms}
                        out.append({'sid': sid, 'trig': trig, 'delay': total_delay, 'dur': dur or 400,
                                    'kind': _norm_effect_kind(preset_class), 'path': path,
                                    'preset': _map_ppt_preset(preset_class, preset_id, preset_subtype),
                                    'media': preset_class == 'mediacall',
                                    'ops': ops, 'prg': prg, 'iter': iter_info})
                    except ValueError:
                        pass
                continue
            out.extend(_xml_effects_in(child, total_delay))
        else:
            out.extend(_xml_effects_in(child, inherited_delay))
    return out


def _xml_slide_flow(root):
    """Main-sequence effects, interactive sequences and slide extras from one slide's XML."""
    flow = {'main': [], 'interactive': [], 'advance_after_ms': 0, 'advance_on_click': True,
            'media_autoplay': False, 'transition': {'type': 'none', 'dur': 600}}
    timing = root.find('.//p:timing', _PNS)
    if timing is not None:
        got_main = False
        for c in timing.iter('{%s}cTn' % _NS_P):
            node_type = c.attrib.get('nodeType')
            if node_type == 'mainSeq' and not got_main:
                got_main = True
                flow['main'] = _xml_effects_in(c)
            elif node_type == 'interactiveSeq':
                trig = None
                for cond in c.findall('p:stCondLst/p:cond', _PNS):
                    sp = cond.find('.//p:spTgt', _PNS)
                    if sp is not None:
                        trig = sp.attrib.get('spid')
                        break
                flow['interactive'].append({'trigger': trig, 'effects': _xml_effects_in(c)})
    # Media that starts by itself (After / With Previous) instead of on click
    flow['media_autoplay'] = any(e['media'] and e['trig'] != 'click' for e in flow['main'])
    # Parse <p:transition> (including mc:AlternateContent Choice/Fallback & p14/p15 extensions)
    trans_candidates = [el for el in root.iter() if el.tag.endswith('}transition')]
    if trans_candidates:
        el = trans_candidates[0]
        for cand in trans_candidates:
            if any(c.tag.split('}')[-1] != 'sndAc' for c in cand):
                el = cand
                break
        if el.attrib.get('advTm') is not None:
            flow['advance_after_ms'] = _to_ms(el.attrib.get('advTm'))
        if el.attrib.get('advClick') is not None:
            flow['advance_on_click'] = el.attrib.get('advClick') not in ('0', 'false')
        spd_map = {'slow': 1000, 'med': 650, 'fast': 350}
        t_dur = spd_map.get(el.attrib.get('spd', 'med'), 650)
        for k, v in el.attrib.items():
            if k.endswith('}dur') or k == 'dur':
                try:
                    t_dur = max(150, int(v))
                except ValueError:
                    pass
        t_type = 'none'
        for child in el:
            ctag = child.tag.split('}')[-1]
            if ctag == 'sndAc':
                continue
            d = child.attrib.get('dir', 'l')
            orient = child.attrib.get('orient', 'horz')
            if ctag == 'fade':
                t_type = 'fade-black' if child.attrib.get('thruBlk') in ('1', 'true') else 'fade'
            elif ctag == 'reveal':
                blk = child.attrib.get('thruBlk') in ('1', 'true')
                t_type = ('reveal-black-' if blk else 'reveal-') + ('right' if d == 'r' else 'left')
            elif ctag in ('dissolve', 'random'):
                t_type = 'gl:dissolve'
            elif ctag in ('blinds', 'comb'):
                t_type = 'blinds-v' if orient == 'vert' else 'blinds-h'
            elif ctag == 'checker':
                t_type = 'checker-v' if orient == 'vert' else 'checker-h'
            elif ctag == 'randomBar':
                t_type = 'bars-v' if orient == 'vert' else 'bars-h'
            elif ctag == 'strips':
                t_type = {'ld': 'wipe-down', 'lu': 'wipe-up', 'rd': 'wipe-right', 'ru': 'wipe-left'}.get(d, 'wipe-down')
            elif ctag == 'push':
                t_type = {'l': 'push-left', 'r': 'push-right', 'u': 'push-up', 'd': 'push-down'}.get(d, 'push-left')
            elif ctag == 'cover':
                t_type = {'l': 'cover-left', 'r': 'cover-right', 'u': 'cover-up', 'd': 'cover-down',
                          'ld': 'cover-left', 'lu': 'cover-left', 'rd': 'cover-right', 'ru': 'cover-right'}.get(d, 'cover-left')
            elif ctag == 'pull':
                t_type = {'l': 'uncover-left', 'r': 'uncover-right', 'u': 'uncover-up', 'd': 'uncover-down',
                          'ld': 'uncover-left', 'lu': 'uncover-left', 'rd': 'uncover-right', 'ru': 'uncover-right'}.get(d, 'uncover-left')
            elif ctag == 'wipe':
                t_type = {'l': 'wipe-left', 'r': 'wipe-right', 'u': 'wipe-up', 'd': 'wipe-down'}.get(d, 'wipe-left')
            elif ctag == 'split':
                if orient == 'vert':
                    t_type = 'split-v-in' if d == 'in' else 'split-v-out'
                else:
                    t_type = 'split-h-in' if d == 'in' else 'split-h-out'
            elif ctag == 'zoom':
                t_type = 'zoom-out' if d == 'out' else 'zoom-in'
            elif ctag == 'circle':
                t_type = 'circle'
            elif ctag == 'diamond':
                t_type = 'diamond'
            elif ctag == 'plus':
                t_type = 'plus'
            elif ctag in ('wedge', 'wheel'):
                t_type = 'wheel'
            elif ctag == 'newsflash':
                t_type = 'gl:zoomrotate'
            elif ctag in ('cube', 'box'):
                t_type = 'gl:cube'
            elif ctag in ('flip', 'switch', 'orbit', 'rotate'):
                t_type = 'gl:swap'
            elif ctag in ('doors', 'window', 'curtains', 'drape'):
                t_type = 'gl:doorway'
            elif ctag == 'ripple':
                t_type = 'gl:ripple'
            elif ctag in ('vortex', 'prestige'):
                t_type = 'gl:swirl'
            elif ctag == 'honeycomb':
                t_type = 'gl:hexagonalize'
            elif ctag in ('glitter', 'shred', 'fracture', 'crush'):
                t_type = 'gl:mosaic'
            elif ctag in ('wind', 'airplane', 'origami'):
                t_type = 'gl:wind'
            elif ctag in ('peelOff', 'pageCurl', 'fallOver'):
                t_type = 'gl:pagecurl'
            elif ctag == 'flash':
                t_type = 'gl:flash'
            elif ctag == 'pan':
                t_type = {'l': 'push-left', 'r': 'push-right', 'u': 'push-up', 'd': 'push-down'}.get(d, 'push-left')
            elif ctag == 'prstTrans':
                prst = (child.attrib.get('prst') or '').lower()
                if 'morph' in prst:
                    t_type = 'morph'
                elif prst in ('pan', 'conveyor', 'ferris', 'gallery'):
                    t_type = {'l': 'push-left', 'r': 'push-right', 'u': 'push-up', 'd': 'push-down'}.get(d, 'push-left')
                elif prst == 'reveal':
                    blk = child.attrib.get('thruBlk') in ('1', 'true')
                    t_type = ('reveal-black-' if blk else 'reveal-') + ('right' if d == 'r' else 'left')
                elif prst in ('cube', 'box'):
                    t_type = 'gl:cube'
                elif prst in ('flip', 'switch', 'orbit', 'rotate'):
                    t_type = 'gl:swap'
                elif prst in ('doors', 'window', 'curtains', 'drape'):
                    t_type = 'gl:doorway'
                elif prst == 'ripple':
                    t_type = 'gl:ripple'
                elif prst in ('vortex', 'prestige'):
                    t_type = 'gl:swirl'
                elif prst == 'honeycomb':
                    t_type = 'gl:hexagonalize'
                elif prst in ('glitter', 'shred', 'fracture', 'crush'):
                    t_type = 'gl:mosaic'
                elif prst in ('wind', 'airplane', 'origami'):
                    t_type = 'gl:wind'
                elif prst in ('peeloff', 'pagecurl', 'fallover'):
                    t_type = 'gl:pagecurl'
                elif prst == 'flash':
                    t_type = 'gl:flash'
                else:
                    t_type = 'fade'
            elif ctag == 'cut':
                t_type = 'none'
            else:
                t_type = 'fade'
            break
        flow['transition'] = {'type': t_type, 'dur': t_dur}
    return flow


def _read_xml_flows(pptx_file_path):
    """{slide index: flow} for every slide, read straight from the .pptx XML."""
    flows = {}
    with zipfile.ZipFile(pptx_file_path, 'r') as z:
        pres_tree = ET.fromstring(z.read("ppt/presentation.xml"))
        pres_rels = ET.fromstring(z.read("ppt/_rels/presentation.xml.rels"))
        rel_map = {r.attrib.get('Id'): r.attrib.get('Target') for r in pres_rels}
        names = set(z.namelist())
        parts = []
        for sld in pres_tree.findall('.//p:sldId', _PNS):
            rid = sld.attrib.get('{%s}id' % _NS_R)
            if rid and rid in rel_map:
                target = rel_map[rid]
                parts.append(target.lstrip('/') if target.startswith('/') else
                             (target if target.startswith('ppt/') else f"ppt/{target}"))
        for idx, part in enumerate(parts):
            flow = {'main': [], 'interactive': [], 'advance_after_ms': 0, 'advance_on_click': True,
                    'media_autoplay': False}
            if part in names:
                try:
                    flow = _xml_slide_flow(ET.fromstring(z.read(part)))
                except Exception as e:
                    _b2b_log(f"Slide {idx + 1}: XML animation parse issue ({e}); using a plain build.")
            flows[idx] = flow
    return flows


def _eff_fields(entry):
    """(sid, is_exit, kind, path) from an effect tuple of any supported shape."""
    sid = int(entry[0])
    is_exit = bool(entry[1]) if len(entry) > 1 else False
    kind = entry[2] if len(entry) > 2 else ('exit' if is_exit else 'entr')
    path = entry[3] if len(entry) > 3 else None
    return sid, is_exit, kind, path


def _visibility_timeline(steps):
    """
    {shape id: [visible at step 0, 1, ... n]} for every shape that has an entrance or
    exit effect. A shape that first appears through an entrance starts hidden; one that
    first leaves through an exit starts visible. Motion / emphasis effects never change
    visibility. Shapes without entrance / exit effects are not listed (left untouched).
    """
    first = {}
    for effs in steps:
        for entry in effs:
            sid, _ex, kind, _p = _eff_fields(entry)
            if kind in ('entr', 'exit') and sid not in first:
                first[sid] = kind
    state = {sid: (kind == 'exit') for sid, kind in first.items()}
    timeline = {sid: [state[sid]] for sid in first}
    for effs in steps:
        for entry in effs:
            sid, _ex, kind, _p = _eff_fields(entry)
            if kind == 'entr':
                state[sid] = True
            elif kind == 'exit':
                state[sid] = False
        for sid in timeline:
            timeline[sid].append(state[sid])
    return timeline


def _path_offsets_at(steps, k):
    """Cumulative motion-path offsets (fractions of slide size) after steps 1..k."""
    offsets = {}
    for effs in steps[:k]:
        for entry in effs:
            sid, _ex, kind, path = _eff_fields(entry)
            if kind == 'path' and path:
                ox, oy = offsets.get(sid, (0.0, 0.0))
                offsets[sid] = (ox + path[0], oy + path[1])
    return offsets


def _assemble_anim_info(main_effects, interactive=None, extras=None, text_link_bounds=None):
    """
    Turns neutral effect lists into the per-slide animation description used by the
    exporter, hyperlink extractor and player (same keys as before, plus step times,
    interactive effects and slide extras).
    """
    interactive = interactive or []
    extras = extras or {}

    groups = []
    for e in main_effects:
        if e.get('media'):
            continue        # video / audio triggers are not visual build steps
        if e['trig'] in ('click', 'after'):
            groups.append({'trig': 'click' if e['trig'] == 'click' else 'auto', 'effects': [e]})
        else:               # With Previous
            if not groups:
                groups.append({'trig': 'auto', 'effects': []})
            groups[-1]['effects'].append(e)

    def build(threshold):
        steps = []
        chain_end = 0       # when the previous group finished, relative to the chain start
        prev_time = 0
        for g in groups:
            effects = g['effects']
            start = 0 if g['trig'] == 'click' else chain_end
            if not effects:
                steps.append({'trig': g['trig'], 'time': start, 'dur': 0, 'effects': []})
                prev_time = start
                continue
            offsets = sorted({e['delay'] for e in effects})
            clusters = []
            for off in offsets:
                if clusters and off - clusters[-1]['start'] <= threshold:
                    clusters[-1]['offsets'].add(off)
                else:
                    clusters.append({'start': off, 'offsets': {off}})
            group_len = max(e['delay'] + e['dur'] for e in effects)
            for ci, cl in enumerate(clusters):
                members = [e for e in effects if e['delay'] in cl['offsets']]
                if ci == 0 and g['trig'] == 'click':
                    trig, time = 'click', 0          # revealed the moment the viewer clicks
                else:
                    trig, time = 'auto', start + cl['start']
                steps.append({'trig': trig, 'time': time,
                              'dur': max(e['dur'] for e in members), 'effects': members})
            chain_end = start + group_len
        return steps

    steps = []
    for threshold in B2B_SUBSTEP_MERGE_MS:
        steps = build(threshold)
        if len(steps) <= B2B_MAX_STEPS_PER_SLIDE:
            break

    waves = []
    step_triggers = ['auto']
    step_times = [0]
    step_intervals = [0]
    step_durations = [0]
    prev_time = 0
    for si, st in enumerate(steps):
        waves.append([(e['sid'], e['kind'] == 'exit', e['kind'], e['path'], e.get('preset', 'fade'), e.get('dur', 400), e.get('ops', []), e.get('prg'), e.get('iter')) for e in st['effects']])
        step_triggers.append(st['trig'])
        step_times.append(st['time'])
        if st['trig'] == 'click':
            interval = 0
            prev_time = st['time']
        else:
            interval = st['time'] - prev_time
            interval = max(interval, B2B_FIRST_STEP_LEAD_IN_MS if si == 0 else B2B_MIN_STEP_INTERVAL_MS)
            prev_time = st['time']
        step_intervals.append(int(interval))
        step_durations.append(int(min(max(st['dur'], B2B_MIN_FADE_MS), B2B_MAX_FADE_MS)))

    linear_steps_count = len(steps) + 1

    interactive_effects = {}
    for item in interactive:
        trig_id = item.get('trigger')
        if trig_id is None:
            continue
        effs = []
        chain_end = 0
        group_start = 0
        for e in item.get('effects', []):
            if e.get('media'):
                continue
            t = e.get('trig', 'with')
            d = int(e.get('delay') or 0)
            dur = int(e.get('dur') or 400)
            if t == 'click':
                start_ms = d
                group_start = 0
            elif t == 'after':
                start_ms = chain_end + d
                group_start = chain_end
            else:
                start_ms = group_start + d
            chain_end = max(chain_end, start_ms + dur)
            effs.append((e['sid'], e['kind'] == 'exit', e['kind'], e['path'], e.get('preset', 'fade'),
                         e.get('dur', 400), e.get('ops', []), e.get('prg'), e.get('iter'), start_ms))
        if effs:
            interactive_effects.setdefault(str(trig_id), []).extend(effs)

    # Strip redundant main-sequence flash-on / flash-off setup pairs (appear + disappear on interactive shapes)
    inter_sids = {e[0] for effs in interactive_effects.values() for e in effs}
    if len(waves) == 2 and all(st == 'auto' for st in step_triggers[1:]):
        w0_sids = {e[0] for e in waves[0] if e[2] == 'entr' and e[4] == 'appear'}
        w1_sids = {e[0] for e in waves[1] if e[2] == 'exit' and e[4] == 'disappear'}
        if w0_sids and w0_sids == w1_sids and w0_sids.issubset(inter_sids):
            waves = []
            step_triggers = ['auto']
            step_times = [0]
            step_intervals = [0]
            step_durations = [0]
            linear_steps_count = 1

    interactive_triggers = {tid: [e[0] for e in effs] for tid, effs in interactive_effects.items()}
    trigger_map = {}
    for idx, tid in enumerate(interactive_effects.keys()):
        trigger_map[tid] = linear_steps_count + idx
        step_triggers.append('interactive')
        step_times.append(0)
        step_intervals.append(0)
        step_durations.append(300)

    return {
        'total_steps': linear_steps_count + len(interactive_effects),
        'linear_steps_count': linear_steps_count,
        'num_waves': len(steps),
        'waves': waves,
        'step_delays': list(step_times),
        'step_times': step_times,
        'step_triggers': step_triggers,
        'step_intervals': step_intervals,
        'step_durations': step_durations,
        'text_link_bounds': text_link_bounds or [],
        'interactive_triggers': interactive_triggers,
        'interactive_effects': interactive_effects,
        'trigger_map': trigger_map,
        'interactive_overlay': False,
        'advance_after_ms': int(extras.get('advance_after_ms', 0) or 0),
        'advance_on_click': bool(extras.get('advance_on_click', True)),
        'media_autoplay': bool(extras.get('media_autoplay', False)),
        'transition': extras.get('transition', {'type': 'none', 'dur': 600}),
    }


def parse_b2b_slide_animations_xml(pptx_file_path, xml_flows=None):
    """The same flow description, built only from the slide XML (no PowerPoint needed)."""
    if xml_flows is None:
        xml_flows = _read_xml_flows(pptx_file_path)
    return {idx: _assemble_anim_info(flow.get('main', []), flow.get('interactive', []), extras=flow)
            for idx, flow in xml_flows.items()}


def _cross_check_flows(primary, secondary):
    """Logs slides where the two independent flow readings disagree (never raises)."""
    try:
        for idx, a in primary.items():
            b = secondary.get(idx)
            if not b:
                continue
            pa = a['step_triggers'][:a['linear_steps_count']]
            pb = b['step_triggers'][:b['linear_steps_count']]
            if pa != pb or a['total_steps'] != b['total_steps']:
                _b2b_log(f"Slide {idx + 1}: flow differs between PowerPoint ({len(pa) - 1} build steps, "
                         f"{a['total_steps'] - a['linear_steps_count']} reveals) and the file XML "
                         f"({len(pb) - 1} build steps, {b['total_steps'] - b['linear_steps_count']} reveals); "
                         f"using PowerPoint's.")
    except Exception as e:
        _b2b_log(f"Flow cross-check skipped ({e}).")


def parse_b2b_slide_animations(pptx_file_path):
    xml_flows = {}
    try:
        xml_flows = _read_xml_flows(pptx_file_path)
    except Exception as e:
        _b2b_log(f"Could not read the slide XML for animation analysis ({e}).")
    return parse_b2b_slide_animations_xml(pptx_file_path, xml_flows) if xml_flows else {}


def extract_b2b_notes(pptx_file_path):
    """Extracts rich speaker notes (purpose, facilitation tips) for each slide in presentation order."""
    notes_by_slide = []
    ns = {
        'p': 'http://schemas.openxmlformats.org/presentationml/2006/main',
        'a': 'http://schemas.openxmlformats.org/drawingml/2006/main'
    }

    with zipfile.ZipFile(pptx_file_path, 'r') as z:
        pres_tree = ET.fromstring(z.read("ppt/presentation.xml"))
        pres_rels = ET.fromstring(z.read("ppt/_rels/presentation.xml.rels"))
        rel_map = {r.attrib.get('Id'): r.attrib.get('Target') for r in pres_rels}

        slide_targets = []
        for sld in pres_tree.findall('.//p:sldId', ns):
            rid = sld.attrib.get('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id')
            if rid and rid in rel_map:
                slide_targets.append(rel_map[rid])

        for s_idx, tgt in enumerate(slide_targets):
            slide_rels_path = f"ppt/slides/_rels/{os.path.basename(tgt)}.rels"
            notes_slide_target = None
            if slide_rels_path in z.namelist():
                s_rels_tree = ET.fromstring(z.read(slide_rels_path))
                for r in s_rels_tree:
                    if 'notesSlide' in r.attrib.get('Type', ''):
                        notes_slide_target = r.attrib.get('Target')
                        break

            notes_text = ""
            if notes_slide_target:
                norm_notes_path = f"ppt/notesSlides/{os.path.basename(notes_slide_target)}"
                if norm_notes_path in z.namelist():
                    n_tree = ET.fromstring(z.read(norm_notes_path))
                    paragraphs = []
                    for sp in n_tree.findall('.//p:sp', ns):
                        ph = sp.find('.//p:ph', ns)
                        # body placeholder in notes is idx="1" or type="body"
                        for p in sp.findall('.//a:p', ns):
                            p_text = "".join([t.text for t in p.findall('.//a:t', ns) if t.text]).strip()
                            if p_text:
                                paragraphs.append(p_text)
                    notes_text = "\n\n".join(paragraphs)

            notes_by_slide.append(notes_text)

    return notes_by_slide

def _b2b_link_visibility(anim, shape_ids):
    """
    At which build steps a shape (and every group containing it) is on screen, from the
    same per-step visibility timeline the exporter uses, so a link hotspot is only
    clickable while its shape is visible - exactly like PowerPoint.
    """
    vis = {'visibleFrom': 0, 'hiddenFrom': -1, 'visibleAt': [], 'interactiveSteps': []}
    if not anim:
        return vis
    ids = set()
    for sid in shape_ids:
        try:
            ids.add(int(sid))
        except (TypeError, ValueError):
            pass

    steps = anim.get('waves', [])
    timeline = _visibility_timeline(steps)
    visible_at = []
    for k in range(len(steps) + 1):
        visible_at.append(1 if all(timeline[sid][k] for sid in ids if sid in timeline) else 0)

    visible_from = next((k for k, v in enumerate(visible_at) if v), len(visible_at))
    hidden_from = -1
    if visible_from < len(visible_at):
        hidden_from = next((k for k in range(visible_from, len(visible_at)) if not visible_at[k]), -1)

    inter_steps = []
    trigger_map = anim.get('trigger_map', {}) or {}
    for trig_id, targets in (anim.get('interactive_triggers', {}) or {}).items():
        try:
            target_ids = {int(t) for t in targets}
        except Exception:
            continue
        if ids & target_ids and trig_id in trigger_map:
            inter_steps.append(trigger_map[trig_id])

    vis['visibleFrom'] = visible_from
    vis['hiddenFrom'] = hidden_from
    vis['visibleAt'] = visible_at
    vis['interactiveSteps'] = sorted(inter_steps)
    return vis


def _norm_link_url(u):
    return (u or '').strip().lower().rstrip('/?#')


def extract_b2b_hyperlinks(pptx_file_path, anim_info=None):
    """
    Extracts every clickable hyperlink on each slide with its exact on-slide box:
      - shape-level links (text boxes, shapes, pictures, connectors, groups),
      - links on words inside text (run-level), including table cells,
      - slide-to-slide jumps (next / previous / first / last / a specific slide),
      - interactive knowledge-check trigger hotspots (click-to-reveal).
    Group transforms and placeholder positions inherited from the slide layout /
    master are resolved so every hotspot lands on the right spot. When PowerPoint COM
    measured the exact box of linked words (anim_info[...]['text_link_bounds']), that
    box is used instead of the whole text box.
    """
    ns = {
        'p': 'http://schemas.openxmlformats.org/presentationml/2006/main',
        'a': 'http://schemas.openxmlformats.org/drawingml/2006/main',
        'r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    }
    P = '{%s}' % ns['p']
    A = '{%s}' % ns['a']
    R_ID = '{%s}id' % ns['r']

    def slide_part_dir(part):
        return part.rsplit('/', 1)[0] if '/' in part else ''

    def resolve_part(base_part, target):
        if not target:
            return ''
        if target.startswith('/'):
            return target.lstrip('/')
        parts = slide_part_dir(base_part).split('/') if slide_part_dir(base_part) else []
        for seg in target.split('/'):
            if seg == '..':
                if parts:
                    parts.pop()
            elif seg and seg != '.':
                parts.append(seg)
        return '/'.join(parts)

    def read_rels(z, part):
        rels_path = f"{slide_part_dir(part)}/_rels/{part.rsplit('/', 1)[-1]}.rels"
        out = {}
        if rels_path in z.namelist():
            for r in ET.fromstring(z.read(rels_path)):
                out[r.attrib.get('Id')] = {
                    'target': r.attrib.get('Target', ''),
                    'type': r.attrib.get('Type', ''),
                    'mode': r.attrib.get('TargetMode', '')
                }
        return out

    def xfrm_box(el):
        """Returns (x, y, cx, cy) in EMU from an element's own xfrm, or None."""
        xfrm = None
        tag = el.tag
        if tag == P + 'graphicFrame':
            xfrm = el.find('p:xfrm', ns)
        elif tag == P + 'grpSp':
            gp = el.find('p:grpSpPr', ns)
            xfrm = gp.find('a:xfrm', ns) if gp is not None else None
        else:
            sppr = el.find('p:spPr', ns)
            xfrm = sppr.find('a:xfrm', ns) if sppr is not None else None
        if xfrm is None:
            return None
        off = xfrm.find('a:off', ns)
        ext = xfrm.find('a:ext', ns)
        if off is None or ext is None:
            return None
        try:
            return (int(off.attrib.get('x', '0')), int(off.attrib.get('y', '0')),
                    int(ext.attrib.get('cx', '0')), int(ext.attrib.get('cy', '0')))
        except ValueError:
            return None

    def placeholder_info(el):
        for nv_tag in ('p:nvSpPr', 'p:nvPicPr', 'p:nvGraphicFramePr', 'p:nvCxnSpPr'):
            nv = el.find(nv_tag, ns)
            if nv is not None:
                ph = nv.find('p:nvPr/p:ph', ns)
                if ph is not None:
                    return ph.attrib.get('type', 'body' if ph.attrib.get('idx') else 'obj'), ph.attrib.get('idx')
        return None

    def norm_ph_type(t):
        if t in ('ctrTitle', 'title'):
            return 'title'
        if t in ('subTitle', 'body', 'obj', None):
            return 'body'
        return t

    def find_ph_box(tree, ph_type, ph_idx, by_idx=True):
        if tree is None:
            return None
        cands = []
        for sp in tree.iter():
            if sp.tag not in (P + 'sp', P + 'pic', P + 'graphicFrame'):
                continue
            info = placeholder_info(sp)
            if not info:
                continue
            box = xfrm_box(sp)
            if box is None:
                continue
            cands.append((info, box))
        if by_idx and ph_idx is not None:
            for (t, idx), box in cands:
                if idx == ph_idx:
                    return box
        for (t, idx), box in cands:
            if norm_ph_type(t) == norm_ph_type(ph_type):
                return box
        return None

    hyperlinks_by_slide = []
    with zipfile.ZipFile(pptx_file_path, 'r') as z:
        names = set(z.namelist())
        pres_tree = ET.fromstring(z.read("ppt/presentation.xml"))
        pres_rels = ET.fromstring(z.read("ppt/_rels/presentation.xml.rels"))

        slide_w_emu = 12192000
        slide_h_emu = 6858000
        sldSz = pres_tree.find('.//p:sldSz', ns)
        if sldSz is not None:
            slide_w_emu = int(sldSz.attrib.get('cx', '12192000'))
            slide_h_emu = int(sldSz.attrib.get('cy', '6858000'))

        rel_map = {r.attrib.get('Id'): r.attrib.get('Target') for r in pres_rels}
        slide_parts = []
        for sld in pres_tree.findall('.//p:sldId', ns):
            rid = sld.attrib.get(R_ID)
            if rid and rid in rel_map:
                slide_parts.append(resolve_part('ppt/presentation.xml', rel_map[rid]))

        part_to_index = {part: i for i, part in enumerate(slide_parts)}
        total_slides = len(slide_parts)
        layout_cache = {}

        def layout_and_master(slide_part, slide_rels):
            layout_part = ''
            for info in slide_rels.values():
                if info['type'].endswith('/slideLayout'):
                    layout_part = resolve_part(slide_part, info['target'])
                    break
            if layout_part in layout_cache:
                return layout_cache[layout_part]
            layout_tree = master_tree = None
            if layout_part in names:
                layout_tree = ET.fromstring(z.read(layout_part))
                for info in read_rels(z, layout_part).values():
                    if info['type'].endswith('/slideMaster'):
                        master_part = resolve_part(layout_part, info['target'])
                        if master_part in names:
                            master_tree = ET.fromstring(z.read(master_part))
                        break
            layout_cache[layout_part] = (layout_tree, master_tree)
            return layout_cache[layout_part]

        for s_idx, slide_part in enumerate(slide_parts):
            slide_links = []
            hyperlinks_by_slide.append(slide_links)
            if slide_part not in names:
                continue

            slide_rels = read_rels(z, slide_part)
            anim = None
            if anim_info is not None:
                try:
                    anim = anim_info[s_idx]
                except (KeyError, IndexError, TypeError):
                    anim = None
            trigger_map = (anim or {}).get('trigger_map', {}) or {}
            com_text_links = list((anim or {}).get('text_link_bounds', []) or [])
            layout_tree, master_tree = layout_and_master(slide_part, slide_rels)

            def resolve_link(hl_el):
                """Turns an <a:hlinkClick> into (url, jump_slide_index, tooltip) or None."""
                rid = hl_el.attrib.get(R_ID, '')
                action = hl_el.attrib.get('action', '') or ''
                tooltip = hl_el.attrib.get('tooltip', '') or ''
                rel = slide_rels.get(rid) if rid else None
                target = rel['target'] if rel else ''

                if action.startswith('ppaction://hlinkshowjump'):
                    jump = action.split('jump=', 1)[-1].lower()
                    dest = {
                        'nextslide': s_idx + 1, 'previousslide': s_idx - 1,
                        'firstslide': 0, 'lastslide': total_slides - 1,
                        'lastslideviewed': s_idx - 1,
                    }.get(jump)
                    if dest is None or dest < 0 or dest >= total_slides:
                        return None
                    return ('', dest, tooltip)
                if action.startswith('ppaction://hlinksldjump') or (target.lower().endswith('.xml') and rel and rel['mode'] != 'External'):
                    dest = part_to_index.get(resolve_part(slide_part, target), -1)
                    return ('', dest, tooltip) if dest != -1 else None
                if action and not action.startswith('ppaction://hlinkfile') and action.startswith('ppaction://'):
                    # media play, noaction, macros, programs, OLE verbs, custom shows: not links
                    return None
                if target.lower().startswith(('http://', 'https://', 'mailto:')):
                    return (target, -1, tooltip)
                if target.lower().startswith('www.'):
                    return ('https://' + target, -1, tooltip)
                return None

            def add_link(resolved, box_pct, shape_ids):
                url, jump, tooltip = resolved
                link = {
                    'url': url,
                    'subAddress': str(jump + 1) if jump != -1 else '',
                    'jumpSlideIndex': jump,
                    'jumpStepIndex': -1,
                    'tooltip': tooltip,
                    'left': box_pct[0], 'top': box_pct[1],
                    'width': box_pct[2], 'height': box_pct[3]
                }
                link.update(_b2b_link_visibility(anim, shape_ids))
                slide_links.append(link)

            def to_pct(box):
                x, y, cx, cy = box
                return (round((x / slide_w_emu) * 100, 2), round((y / slide_h_emu) * 100, 2),
                        max(round((cx / slide_w_emu) * 100, 2), 0.5), max(round((cy / slide_h_emu) * 100, 2), 0.5))

            def take_com_boxes(shape_id, url, jump):
                """Pops the exact boxes PowerPoint measured for this link's words."""
                matches = []
                want = _norm_link_url(url)
                for entry in list(com_text_links):
                    if str(entry.get('shapeId')) != str(shape_id):
                        continue
                    addr = _norm_link_url(entry.get('address'))
                    if url:
                        ok = bool(addr) and (addr == want or addr.startswith(want) or want.startswith(addr))
                    else:
                        # COM slide-jump SubAddress is "SlideID,SlideIndex,Title"
                        ok = False
                        sub_parts = (entry.get('subAddress') or '').split(',')
                        if not addr and len(sub_parts) >= 2:
                            try:
                                ok = int(sub_parts[1]) - 1 == jump
                            except ValueError:
                                ok = False
                    if ok:
                        matches.append(entry)
                        com_text_links.remove(entry)
                return matches

            def visit(el, tf, ancestors):
                """tf maps child EMU coords to slide EMU coords: (sx, sy, ox, oy)."""
                tag = el.tag
                if tag == P + 'grpSp':
                    c_nv = el.find('p:nvGrpSpPr/p:cNvPr', ns)
                    gid = c_nv.attrib.get('id') if c_nv is not None else None
                    gp = el.find('p:grpSpPr', ns)
                    gx = gp.find('a:xfrm', ns) if gp is not None else None
                    child_tf = tf
                    if gx is not None:
                        off, ext = gx.find('a:off', ns), gx.find('a:ext', ns)
                        ch_off, ch_ext = gx.find('a:chOff', ns), gx.find('a:chExt', ns)
                        if None not in (off, ext, ch_off, ch_ext):
                            try:
                                ox, oy = int(off.attrib['x']), int(off.attrib['y'])
                                ecx, ecy = int(ext.attrib['cx']), int(ext.attrib['cy'])
                                cox, coy = int(ch_off.attrib['x']), int(ch_off.attrib['y'])
                                ccx, ccy = int(ch_ext.attrib['cx']), int(ch_ext.attrib['cy'])
                                kx = ecx / ccx if ccx else 1.0
                                ky = ecy / ccy if ccy else 1.0
                                sx, sy, tx, ty = tf
                                # child -> group parent space -> slide space
                                child_tf = (sx * kx, sy * ky, tx + sx * (ox - cox * kx), ty + sy * (oy - coy * ky))
                            except (KeyError, ValueError):
                                pass
                    if c_nv is not None:
                        hl = c_nv.find('a:hlinkClick', ns)
                        own = xfrm_box(el)
                        if hl is not None and own is not None:
                            resolved = resolve_link(hl)
                            if resolved:
                                add_link(resolved, to_pct(apply_tf(own, tf)), ancestors + [gid])
                    for child in el:
                        visit(child, child_tf, ancestors + ([gid] if gid else []))
                    return

                if tag not in (P + 'sp', P + 'pic', P + 'cxnSp', P + 'graphicFrame'):
                    return

                c_nv = None
                for nv_tag in ('p:nvSpPr', 'p:nvPicPr', 'p:nvCxnSpPr', 'p:nvGraphicFramePr'):
                    c_nv = el.find(nv_tag + '/p:cNvPr', ns)
                    if c_nv is not None:
                        break
                sp_id = c_nv.attrib.get('id') if c_nv is not None else None
                shape_ids = ancestors + ([sp_id] if sp_id else [])

                box = xfrm_box(el)
                if box is None:
                    info = placeholder_info(el)
                    if info:
                        box = find_ph_box(layout_tree, info[0], info[1]) or find_ph_box(master_tree, info[0], info[1], by_idx=False)
                if box is None:
                    return
                slide_box = apply_tf(box, tf)

                # Interactive knowledge-check trigger (click-to-reveal) hotspot
                if sp_id and sp_id in trigger_map:
                    link = {
                        'url': '', 'subAddress': '', 'jumpSlideIndex': -1,
                        'jumpStepIndex': trigger_map[sp_id], 'tooltip': '',
                    }
                    pct = to_pct(slide_box)
                    link.update({'left': pct[0], 'top': pct[1],
                                 'width': max(pct[2], 2.0), 'height': max(pct[3], 2.0)})
                    link.update(_b2b_link_visibility(anim, shape_ids))
                    slide_links.append(link)

                # Link on the whole shape / picture
                if c_nv is not None:
                    hl = c_nv.find('a:hlinkClick', ns)
                    if hl is not None:
                        resolved = resolve_link(hl)
                        if resolved:
                            add_link(resolved, to_pct(slide_box), shape_ids)

                # Links on words inside the text (text boxes, shapes, table cells)
                if tag == P + 'graphicFrame':
                    tbl = el.find('.//a:tbl', ns)
                    if tbl is not None:
                        visit_table(tbl, slide_box, tf, sp_id, shape_ids)
                    return
                tx_body = el.find('p:txBody', ns)
                if tx_body is not None:
                    visit_text(tx_body, slide_box, sp_id, shape_ids)

            def apply_tf(box, tf):
                sx, sy, tx, ty = tf
                x, y, cx, cy = box
                return (tx + x * sx, ty + y * sy, cx * sx, cy * sy)

            def run_links(container):
                """Distinct links on text runs / fields, in reading order."""
                seen = []
                for hl in container.iter(A + 'hlinkClick'):
                    resolved = resolve_link(hl)
                    if resolved and resolved not in seen:
                        seen.append(resolved)
                return seen

            def emit_text_links(links, fallback_box, sp_id, shape_ids):
                for resolved in links:
                    url, jump, _tip = resolved
                    boxes = take_com_boxes(sp_id, url, jump) if sp_id else []
                    if boxes:
                        for b in boxes:
                            add_link(resolved, (round(b['left'], 2), round(b['top'], 2),
                                                max(round(b['width'], 2), 0.5), max(round(b['height'], 2), 0.5)), shape_ids)
                    else:
                        add_link(resolved, to_pct(fallback_box), shape_ids)

            def visit_text(tx_body, slide_box, sp_id, shape_ids):
                # Shape-level links sit in cNvPr; only run / field level links here.
                links = []
                for para in tx_body.findall('a:p', ns):
                    for hl in para.iter(A + 'hlinkClick'):
                        resolved = resolve_link(hl)
                        if resolved and resolved not in links:
                            links.append(resolved)
                emit_text_links(links, slide_box, sp_id, shape_ids)

            def visit_table(tbl, frame_box, tf, sp_id, shape_ids):
                sx, sy = tf[0], tf[1]
                cols = []
                for gc in tbl.findall('a:tblGrid/a:gridCol', ns):
                    try:
                        cols.append(int(gc.attrib.get('w', '0')) * sx)
                    except ValueError:
                        cols.append(0)
                y = frame_box[1]
                for tr in tbl.findall('a:tr', ns):
                    try:
                        row_h = int(tr.attrib.get('h', '0')) * sy
                    except ValueError:
                        row_h = 0
                    x = frame_box[0]
                    col_i = 0
                    for tc in tr.findall('a:tc', ns):
                        span = 1
                        try:
                            span = max(1, int(tc.attrib.get('gridSpan', '1')))
                        except ValueError:
                            pass
                        width = sum(cols[col_i:col_i + span]) if cols else frame_box[2]
                        if tc.attrib.get('hMerge') != '1' and tc.attrib.get('vMerge') != '1':
                            links = run_links(tc)
                            if links:
                                emit_text_links(links, (x, y, width, row_h), sp_id, shape_ids)
                        x += width
                        col_i += span
                    y += row_h

            slide_tree = ET.fromstring(z.read(slide_part))
            sp_tree = slide_tree.find('p:cSld/p:spTree', ns)
            if sp_tree is not None:
                for child in sp_tree:
                    visit(child, (1.0, 1.0, 0.0, 0.0), [])

    return hyperlinks_by_slide

def extract_b2b_media(pptx_file_path):
    """Extracts embedded MP4 videos and audio files from PPTX package."""
    media_dict = {}
    with zipfile.ZipFile(pptx_file_path, 'r') as z:
        for fname in z.namelist():
            if fname.startswith('ppt/media/'):
                ext = os.path.splitext(fname)[1].lower()
                if ext in ('.mp4', '.m4v', '.mov', '.webm', '.mp3', '.m4a', '.wav'):
                    raw_bytes = z.read(fname)
                    b64_str = base64.b64encode(raw_bytes).decode('utf-8')
                    key = os.path.splitext(os.path.basename(fname))[0]
                    media_dict[key] = b64_str
    return media_dict

def extract_b2b_slide_videos(pptx_file_path):
    """
    Extracts embedded slide videos and their exact bounding box percentages.
    Ensures that slides with videos are accurately mapped to their mediaKey and coordinates.
    """
    ns = {
        'p': 'http://schemas.openxmlformats.org/presentationml/2006/main',
        'a': 'http://schemas.openxmlformats.org/drawingml/2006/main',
        'r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    }

    slide_videos = {}
    with zipfile.ZipFile(pptx_file_path, 'r') as z:
        pres_tree = ET.fromstring(z.read("ppt/presentation.xml"))
        pres_rels = ET.fromstring(z.read("ppt/_rels/presentation.xml.rels"))
        rel_map = {r.attrib.get('Id'): r.attrib.get('Target') for r in pres_rels}

        slide_w_emu = 12192000
        slide_h_emu = 6858000
        sldSz = pres_tree.find('.//p:sldSz', ns)
        if sldSz is not None:
            slide_w_emu = int(sldSz.attrib.get('cx', '12192000'))
            slide_h_emu = int(sldSz.attrib.get('cy', '6858000'))

        slide_targets = []
        for sld in pres_tree.findall('.//p:sldId', ns):
            rid = sld.attrib.get('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id')
            if rid and rid in rel_map:
                slide_targets.append(rel_map[rid])

        for s_idx, tgt in enumerate(slide_targets):
            slide_path = f"ppt/{tgt}" if not tgt.startswith("ppt/") else tgt
            rels_path = f"ppt/slides/_rels/{os.path.basename(tgt)}.rels"

            slide_rels = {}
            if rels_path in z.namelist():
                rels_tree = ET.fromstring(z.read(rels_path))
                for r in rels_tree:
                    slide_rels[r.attrib.get('Id')] = {
                        'target': r.attrib.get('Target', ''),
                        'type': r.attrib.get('Type', '')
                    }

            video_rel_ids = {}
            for r_id, r_info in slide_rels.items():
                t = r_info['target'].lower()
                typ = r_info['type'].lower()
                if t.endswith(('.mp4', '.webm', '.mov', '.m4v', '.avi')) or '/video' in typ:
                    vkey = os.path.splitext(os.path.basename(r_info['target']))[0]
                    video_rel_ids[r_id] = vkey

            if not video_rel_ids:
                slide_videos[s_idx] = {'hasVideo': False, 'videoKey': '', 'left': 0, 'top': 0, 'width': 100, 'height': 100}
                continue

            vkey = list(video_rel_ids.values())[0]
            v_left = 0
            v_top = 0
            v_w = 100
            v_h = 100

            if slide_path in z.namelist():
                tree = ET.fromstring(z.read(slide_path))
                for sp in tree.findall('.//p:pic', ns) + tree.findall('.//p:sp', ns):
                    sp_str = ET.tostring(sp, encoding='utf-8').decode('utf-8')
                    if any(rid in sp_str for rid in video_rel_ids.keys()):
                        xfrm = sp.find('.//a:xfrm', ns)
                        if xfrm is not None:
                            off = xfrm.find('a:off', ns)
                            ext = xfrm.find('a:ext', ns)
                            if off is not None and ext is not None:
                                sx = int(off.attrib.get('x', '0'))
                                sy = int(off.attrib.get('y', '0'))
                                scx = int(ext.attrib.get('cx', str(slide_w_emu)))
                                scy = int(ext.attrib.get('cy', str(slide_h_emu)))
                                v_left = round((sx / slide_w_emu) * 100, 2)
                                v_top = round((sy / slide_h_emu) * 100, 2)
                                v_w = round((scx / slide_w_emu) * 100, 2)
                                v_h = round((scy / slide_h_emu) * 100, 2)
                        break

            slide_videos[s_idx] = {
                'hasVideo': True,
                'videoKey': vkey,
                'left': v_left,
                'top': v_top,
                'width': v_w,
                'height': v_h
            }

    return slide_videos


_AUDIO_EXT_MIME = {
    '.mp3': 'audio/mpeg',
    '.wav': 'audio/wav',
    '.m4a': 'audio/mp4',
    '.aac': 'audio/aac',
    '.ogg': 'audio/ogg',
    '.oga': 'audio/ogg',
}


def extract_b2b_slide_audio(pptx_file_path):
    """
    Extracts embedded per-slide audio tracks (narration, voice-over, sound effects)
    and interactive media-control triggers (e.g. Sound on/off buttons with togglePause,
    play, playFrom, pause, stop) directly from each slide's XML and relationships.

    Returns:
      (slide_audio_map, audio_data_uris)
      where slide_audio_map[slide_idx] = {
          'audioCues': [...],
          'mediaControlTriggers': { trigger_shape_id: [ {targetShapeId, audioKey, action, startSec} ] },
      }
      and audio_data_uris[audio_key] = 'data:audio/mpeg;base64,...'
    """
    ns = {
        'p': 'http://schemas.openxmlformats.org/presentationml/2006/main',
        'a': 'http://schemas.openxmlformats.org/drawingml/2006/main',
        'r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
        'p14': 'http://schemas.microsoft.com/office/powerpoint/2010/main',
    }
    slide_audio_map = {}
    audio_data_uris = {}

    def _local(tag):
        return tag.split('}', 1)[-1] if '}' in tag else tag

    def _parse_cmd_action(cmd_str):
        c = (cmd_str or '').strip()
        cl = c.lower()
        if cl == 'togglepause':
            return 'togglePause', 0.0
        if cl.startswith('playfrom(') and c.endswith(')'):
            inner = c[9:-1].strip()
            try:
                return 'playFrom', max(0.0, float(inner))
            except ValueError:
                return 'play', 0.0
        if cl == 'play':
            return 'play', 0.0
        if cl == 'pause':
            return 'pause', 0.0
        if cl == 'stop':
            return 'stop', 0.0
        return None, 0.0

    def _scan_main_media_cmds(node, inherited_delay=0, out=None):
        if out is None:
            out = []
        for child in node:
            ctag = _local(child.tag)
            if ctag == 'cTn':
                delay = inherited_delay
                st = child.find('p:stCondLst/p:cond', ns)
                if st is not None and st.attrib.get('delay') not in (None, 'indefinite'):
                    delay = inherited_delay + _to_ms(st.attrib.get('delay'))
                cl = child.find('p:childTnLst', ns)
                if cl is not None:
                    _scan_main_media_cmds(cl, delay, out)
            elif ctag == 'cmd':
                action, start_sec = _parse_cmd_action(child.attrib.get('cmd', ''))
                if action:
                    sp_tgt = child.find('.//p:spTgt', ns)
                    cTn = child.find('.//p:cTn', ns)
                    dur_ms = _to_ms(cTn.attrib.get('dur')) if (cTn is not None and cTn.attrib.get('dur') not in (None, 'indefinite')) else 0
                    if sp_tgt is not None and sp_tgt.attrib.get('spid'):
                        out.append({
                            'spid': str(sp_tgt.attrib['spid']),
                            'action': action,
                            'startSec': start_sec,
                            'delayMs': inherited_delay,
                            'durationMs': dur_ms,
                        })
            elif ctag in ('par', 'seq', 'childTnLst', 'excl'):
                _scan_main_media_cmds(child, inherited_delay, out)
        return out

    with zipfile.ZipFile(pptx_file_path, 'r') as z:
        z_names = set(z.namelist())
        pres_tree = ET.fromstring(z.read("ppt/presentation.xml"))
        pres_rels = ET.fromstring(z.read("ppt/_rels/presentation.xml.rels"))
        rel_map = {r.attrib.get('Id'): r.attrib.get('Target') for r in pres_rels}

        slide_targets = []
        for sld in pres_tree.findall('.//p:sldId', ns):
            rid = sld.attrib.get(f"{{{ns['r']}}}id")
            if rid and rid in rel_map:
                slide_targets.append(rel_map[rid])

        for s_idx, tgt in enumerate(slide_targets):
            slide_path = f"ppt/{tgt}" if not tgt.startswith("ppt/") else tgt
            rels_path = f"ppt/slides/_rels/{os.path.basename(tgt)}.rels"
            if slide_path not in z_names:
                slide_audio_map[s_idx] = {'audioCues': [], 'mediaControlTriggers': {}}
                continue

            slide_rels = {}
            if rels_path in z_names:
                for r in ET.fromstring(z.read(rels_path)):
                    slide_rels[r.attrib.get('Id')] = {
                        'target': r.attrib.get('Target', ''),
                        'type': r.attrib.get('Type', ''),
                    }

            # Map audio relationship IDs -> (audio_key, zip_media_path, mime, ext)
            audio_rels = {}
            for r_id, r_info in slide_rels.items():
                t = r_info['target']
                ext = os.path.splitext(t)[1].lower()
                if ext in _AUDIO_EXT_MIME or '/audio' in (r_info['type'] or '').lower():
                    fname = os.path.basename(t)
                    media_path = f"ppt/media/{fname}"
                    if media_path in z_names:
                        akey = os.path.splitext(fname)[0]
                        mime = _AUDIO_EXT_MIME.get(ext, 'audio/mpeg')
                        audio_rels[r_id] = (akey, media_path, mime, fname)

            if not audio_rels:
                slide_audio_map[s_idx] = {'audioCues': [], 'mediaControlTriggers': {}}
                continue

            tree = ET.fromstring(z.read(slide_path))

            # Map shape IDs -> embedded audio info
            sp_audio = {}
            for sp in tree.findall('.//p:pic', ns) + tree.findall('.//p:sp', ns):
                cNvPr = sp.find('.//p:cNvPr', ns)
                if cNvPr is None or not cNvPr.attrib.get('id'):
                    continue
                sid = str(cNvPr.attrib['id'])
                sname = (cNvPr.attrib.get('name') or '').strip()
                matched_rid = None
                for af in sp.findall('.//a:audioFile', ns):
                    rid = af.attrib.get(f"{{{ns['r']}}}link") or af.attrib.get(f"{{{ns['r']}}}embed")
                    if rid in audio_rels:
                        matched_rid = rid
                        break
                if not matched_rid:
                    for mf in sp.findall('.//p14:media', ns):
                        rid = mf.attrib.get(f"{{{ns['r']}}}embed") or mf.attrib.get(f"{{{ns['r']}}}link")
                        if rid in audio_rels:
                            matched_rid = rid
                            break
                if matched_rid:
                    akey, media_path, mime, fname = audio_rels[matched_rid]
                    if akey not in audio_data_uris:
                        b64 = base64.b64encode(z.read(media_path)).decode('utf-8')
                        audio_data_uris[akey] = f"data:{mime};base64,{b64}"
                    sp_audio[sid] = {
                        'shapeId': sid,
                        'audioKey': akey,
                        'label': sname or fname,
                        'volume': 1.0,
                        'isNarration': False,
                        'showWhenStopped': False,
                        'autoplay': False,
                        'delayMs': 0,
                        'durationMs': 0,
                        'startSec': 0.0,
                    }

            if not sp_audio:
                slide_audio_map[s_idx] = {'audioCues': [], 'mediaControlTriggers': {}}
                continue

            # Parse <p:audio> metadata (volume, isNarration, showWhenStopped)
            timing = tree.find('.//p:timing', ns)
            media_ctrl_triggers = {}
            if timing is not None:
                for au in timing.findall('.//p:audio', ns):
                    is_narr = au.attrib.get('isNarration') in ('1', 'true')
                    c_media = au.find('p:cMediaNode', ns)
                    if c_media is None:
                        continue
                    sp_tgt = c_media.find('.//p:spTgt', ns)
                    if sp_tgt is None or str(sp_tgt.attrib.get('spid')) not in sp_audio:
                        continue
                    info = sp_audio[str(sp_tgt.attrib['spid'])]
                    info['isNarration'] = is_narr
                    if c_media.attrib.get('vol') is not None:
                        try:
                            info['volume'] = round(max(0.0, min(1.0, int(c_media.attrib['vol']) / 100000.0)), 3)
                        except ValueError:
                            pass
                    if c_media.attrib.get('showWhenStopped') is not None:
                        info['showWhenStopped'] = c_media.attrib.get('showWhenStopped') in ('1', 'true')

                # Parse mainSeq autoplay commands
                for seq in timing.findall('.//p:seq', ns):
                    cTn = seq.find('p:cTn', ns)
                    if cTn is None:
                        continue
                    nt = cTn.attrib.get('nodeType', '')
                    if nt == 'mainSeq':
                        for cmd in _scan_main_media_cmds(cTn):
                            if cmd['spid'] in sp_audio and cmd['action'] in ('play', 'playFrom'):
                                info = sp_audio[cmd['spid']]
                                info['autoplay'] = True
                                info['delayMs'] = cmd['delayMs']
                                info['startSec'] = cmd['startSec']
                                if cmd['durationMs'] > 100:
                                    info['durationMs'] = cmd['durationMs']
                    elif nt == 'interactiveSeq':
                        trig_sp = None
                        for cond in cTn.findall('p:stCondLst/p:cond', ns):
                            sp_el = cond.find('.//p:spTgt', ns)
                            if sp_el is not None and sp_el.attrib.get('spid'):
                                trig_sp = str(sp_el.attrib['spid'])
                                break
                        if not trig_sp:
                            continue
                        actions = []
                        for cmd in _scan_main_media_cmds(cTn):
                            if cmd['spid'] in sp_audio:
                                actions.append({
                                    'targetShapeId': cmd['spid'],
                                    'audioKey': sp_audio[cmd['spid']]['audioKey'],
                                    'action': cmd['action'],
                                    'startSec': cmd['startSec'],
                                })
                        if actions:
                            media_ctrl_triggers.setdefault(trig_sp, []).extend(actions)

            audio_cues = []
            for info in sp_audio.values():
                if not info['autoplay'] and not any(
                    a['targetShapeId'] == info['shapeId']
                    for acts in media_ctrl_triggers.values()
                    for a in acts
                ):
                    continue
                cue = {
                    'audioKey': info['audioKey'],
                    'label': info['label'],
                    'step': 0,
                    'delayMs': info['delayMs'],
                    'volume': info['volume'],
                    'autoplay': info['autoplay'],
                    'isNarration': info['isNarration'],
                    'embedded': True,
                    'shapeId': info['shapeId'],
                    'triggerStep': None,
                    'acrossSlides': False,
                    'loop': False,
                    'trimStartSec': info['startSec'],
                }
                if info['durationMs'] > 100:
                    cue['durationSec'] = round(info['durationMs'] / 1000.0, 2)
                if info['delayMs'] > 0:
                    cue['startSec'] = round(info['delayMs'] / 1000.0, 2)
                audio_cues.append(cue)

            slide_audio_map[s_idx] = {
                'audioCues': audio_cues,
                'mediaControlTriggers': media_ctrl_triggers,
            }

    return slide_audio_map, audio_data_uris

# Modern, zero-alert, cross-origin-safe SCORM 2004 / 1.2 API Adapter
MODERN_API_WRAPPER_JS = '''/*******************************************************************************
** Robust, Modern SCORM 2004 / 1.2 API Adapter (Zero Alerts, Cross-Origin Safe)
*******************************************************************************/
var _Debug = false;
var apiHandle = null;
var scormVersion = null;

function logDebug(msg) {
  if (_Debug && window.console && console.log) {
    console.log("[SCORM APIWrapper] " + msg);
  }
}

function findAPI(win) {
  var tries = 0;
  while (win && tries < 10) {
    tries++;
    try {
      if (win.API_1484_11) {
        scormVersion = "2004";
        return win.API_1484_11;
      }
      if (win.API) {
        scormVersion = "1.2";
        return win.API;
      }
    } catch(e) {
      break;
    }
    if (win.parent && win.parent != win) {
      win = win.parent;
    } else {
      break;
    }
  }
  return null;
}

function getSCORMVersion() {
  if (!scormVersion) {
    getAPI();
  }
  return scormVersion || "2004";
}

function getAPI() {
  if (apiHandle == null) {
    apiHandle = findAPI(window);
  }
  if (apiHandle == null && window.opener && typeof window.opener !== "undefined") {
    try {
      apiHandle = findAPI(window.opener);
    } catch(e) {
      apiHandle = null;
    }
  }
  return apiHandle;
}

function doLMSInitialize() {
  var api = getAPI();
  if (!api) return "false";
  try {
    if (typeof api.LMSInitialize === "function") {
      return api.LMSInitialize("");
    }
    if (typeof api.Initialize === "function") {
      return api.Initialize("");
    }
  } catch(e) {
    return "false";
  }
  return "false";
}

function doLMSFinish() {
  var api = getAPI();
  if (!api) return "false";
  try {
    if (typeof api.LMSFinish === "function") {
      return api.LMSFinish("");
    }
    if (typeof api.Terminate === "function") {
      return api.Terminate("");
    }
  } catch(e) {
    return "false";
  }
  return "false";
}

function doLMSGetValue(name) {
  var api = getAPI();
  if (!api) return "";
  try {
    if (typeof api.LMSGetValue === "function") {
      return api.LMSGetValue(name);
    }
    if (typeof api.GetValue === "function") {
      return api.GetValue(name);
    }
  } catch(e) {
    return "";
  }
  return "";
}

function doLMSSetValue(name, value) {
  var api = getAPI();
  if (!api) return "false";
  try {
    if (typeof api.LMSSetValue === "function") {
      return api.LMSSetValue(name, value);
    }
    if (typeof api.SetValue === "function") {
      return api.SetValue(name, value);
    }
  } catch(e) {
    return "false";
  }
  return "false";
}

function doLMSCommit() {
  var api = getAPI();
  if (!api) return "false";
  try {
    if (typeof api.LMSCommit === "function") {
      return api.LMSCommit("");
    }
    if (typeof api.Commit === "function") {
      return api.Commit("");
    }
  } catch(e) {
    return "false";
  }
  return "false";
}

function LMSIsInitialized() {
  return apiHandle != null;
}
'''

def generate_b2b_html(pptx_name, slide_meta_list, video_data_obj=None, audio_data_obj=None, image_data_obj=None, player_settings=None):
    """
    Generates the standalone interactive HTML deck with native HTML/CSS/SVG DOM slides
    and CSS/JS progressive animations (zero slide PNG snapshots).
    """
    if video_data_obj is None:
        video_data_obj = {}
    if audio_data_obj is None:
        audio_data_obj = dict(video_data_obj.get("__audio__", {}) or {}) if isinstance(video_data_obj, dict) else {}
    elif isinstance(video_data_obj, dict) and video_data_obj.get("__audio__"):
        merged_audio = dict(video_data_obj.get("__audio__") or {})
        merged_audio.update(audio_data_obj)
        audio_data_obj = merged_audio
    if image_data_obj is None:
        image_data_obj = video_data_obj.get("__images__", {}) if isinstance(video_data_obj, dict) else {}
    if player_settings is None:
        player_settings = {"playbackMode": "autoplay", "navMode": "strict", "resumeMode": "always", "showMute": True, "showMenu": True, "playerTheme": "light"}
    clean_videos = {k: v for k, v in video_data_obj.items() if k not in ("__images__", "__audio__")}

    def js_safe_json(data):
        s = json.dumps(data, ensure_ascii=False)
        return s.replace('<', '\\u003c').replace('>', '\\u003e').replace('&', '\\u0026')

    html_template = '''<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0">
  <title>__PPTX_NAME__</title>

  <style>
    :root {
      --bg-canvas: #eef2f5;
      --bg-card: #ffffff;
      --border-color: #cbd5e1;
      --text-main: #1e293b;
      --text-muted: #64748b;
      --accent: #2563eb;
    }

    * { box-sizing: border-box; margin: 0; padding: 0; }

    html, body {
      width: 100%;
      height: 100%;
      min-height: 100%;
      margin: 0;
      padding: 0;
      overflow: hidden;
      font-family: system-ui, -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, sans-serif;
      background-color: var(--bg-canvas);
    }

    /* ── Main wrapper: column flex (viewport row + control bar) ── */
    #player-wrapper {
      position: absolute;
      top: 0;
      left: 0;
      right: 0;
      bottom: 0;
      width: 100%;
      height: 100%;
      display: flex;
      flex-direction: column;
      background-color: var(--bg-canvas);
      overflow: hidden;
    }

    /* ── Middle row: notes panel + slide area side by side ── */
    .content-row {
      flex: 1;
      display: flex;
      flex-direction: row;
      overflow: hidden;
      min-height: 0;
    }

    /* ── Slide viewport ── */
    .slide-viewport {
      flex: 1;
      display: flex;
      align-items: center;
      justify-content: center;
      padding: 10px;
      overflow: hidden;
      min-width: 0;
    }

    #interactive-slide-container {
      position: relative;
      overflow: hidden;
      background-color: transparent;
      box-shadow: 0 6px 24px rgba(15, 23, 42, 0.14);
      border-radius: 4px;
      flex-shrink: 0;
      user-select: none;
      -webkit-user-select: none;
    }

    #interactive-slide-bg {
      width: 100%;
      height: 100%;
      position: relative;
      cursor: default;
      overflow: hidden;
    }

    .slide-bg-layer {
      position: absolute;
      top: 0;
      left: 0;
      width: 100%;
      height: 100%;
      background-size: 100% 100%;
      background-repeat: no-repeat;
      background-position: center;
      transition: opacity 0.22s ease-in-out;
      pointer-events: none;
      opacity: 0;
      z-index: 1;
    }
    .slide-bg-layer.active {
      opacity: 1;
      z-index: 2;
    }
    /* Previous step image: held fully visible underneath while the next one fades in,
       so only the newly revealed shapes animate instead of the whole slide dimming. */
    .slide-bg-layer.under {
      opacity: 1;
      z-index: 1;
    }
    #slide-dom-outgoing {
      position: absolute;
      top: 0;
      left: 0;
      transform-origin: top left;
      z-index: 1;
      pointer-events: none;
    }
    #slide-dom-stage {
      position: absolute;
      top: 0;
      left: 0;
      transform-origin: top left;
      z-index: 2;
    }
    .scorm-iw-layer {
      position: absolute;
      inset: 0;
      z-index: 45;
      pointer-events: none;
    }
    .iw-card {
      position: absolute;
      pointer-events: auto;
      border-radius: 10px;
      padding: 14px 16px;
      display: flex;
      flex-direction: column;
      box-shadow: 0 10px 28px rgba(0, 0, 0, 0.28);
      font-family: system-ui, -apple-system, BlinkMacSystemFont, "Segoe UI", sans-serif;
    }
    .iw-theme-dark {
      background: rgba(22, 17, 14, 0.94);
      border: 1px solid rgba(218, 176, 128, 0.25);
      color: #f7efe6;
    }
    .iw-theme-light {
      background: #ffffff;
      border: 1px solid #e2e8f0;
      box-shadow: 0 8px 24px rgba(15, 23, 42, 0.10);
      color: #0f172a;
    }
    .iw-theme-accent {
      background: rgba(32, 24, 20, 0.96);
      border: 1px solid rgba(224, 172, 115, 0.45);
      color: #f7efe6;
    }
    .iw-title {
      font-size: 11px;
      font-weight: 700;
      text-transform: uppercase;
      letter-spacing: 0.06em;
      opacity: 0.65;
      margin-bottom: 3px;
    }
    .iw-question {
      font-size: 16px;
      font-weight: 600;
      line-height: 1.35;
      margin-bottom: 11px;
    }
    .iw-inputs {
      display: flex;
      flex-direction: column;
      gap: 7px;
    }
    .iw-opt {
      display: flex;
      align-items: center;
      gap: 9px;
      padding: 8px 11px;
      border-radius: 7px;
      border: 1px solid rgba(218, 176, 128, 0.2);
      background: rgba(255, 255, 255, 0.04);
      font-size: 14px;
      cursor: pointer;
      transition: all 0.14s ease;
    }
    .iw-theme-light .iw-opt {
      border-color: rgba(24, 24, 27, 0.14);
      background: rgba(24, 24, 27, 0.03);
    }
    .iw-opt.is-checked {
      border-color: #e0ac73;
      background: rgba(224, 172, 115, 0.15);
    }
    .iw-opt.is-correct-opt {
      border-color: #14b8a6;
      background: rgba(20, 184, 166, 0.16);
    }
    .iw-opt.is-wrong-opt {
      border-color: #ef4444;
      background: rgba(239, 68, 68, 0.15);
    }
    .iw-select, .iw-text-input {
      width: 100%;
      padding: 8px 11px;
      border-radius: 7px;
      border: 1px solid rgba(218, 176, 128, 0.28);
      background: rgba(12, 9, 7, 0.45);
      color: inherit;
      font-size: 14px;
      font-family: inherit;
    }
    .iw-theme-light .iw-select,
    .iw-theme-light .iw-text-input {
      border-color: rgba(24, 24, 27, 0.2);
      background: #ffffff;
    }
    .iw-theme-dark .iw-select option,
    .iw-theme-accent .iw-select option {
      background: #16110e;
      color: #f7efe6;
    }
    .iw-match-row {
      display: grid;
      grid-template-columns: 1fr 1fr;
      gap: 8px;
      align-items: center;
    }
    .iw-match-prompt {
      font-size: 13.5px;
      font-weight: 500;
      padding: 7px 9px;
      border-radius: 6px;
      background: rgba(218, 176, 128, 0.08);
    }
    .iw-theme-light .iw-match-prompt {
      background: rgba(24, 24, 27, 0.05);
    }
    .iw-footer {
      margin-top: 12px;
      display: flex;
      align-items: center;
      gap: 10px;
      flex-wrap: wrap;
    }
    .iw-submit-btn {
      padding: 7px 15px;
      border-radius: 6px;
      border: 1px solid rgba(244, 212, 171, 0.4);
      background: linear-gradient(135deg, #ecc28f 0%, #c88d52 100%);
      color: #1a1109;
      font-weight: 700;
      font-size: 13px;
      cursor: pointer;
    }
    .iw-submit-btn:hover {
      background: linear-gradient(135deg, #f3cfa1 0%, #d49a5f 100%);
    }
    .iw-feedback {
      font-size: 12.5px;
      font-weight: 600;
      padding: 5px 10px;
      border-radius: 6px;
    }
    .iw-feedback.is-ok {
      background: rgba(20, 184, 166, 0.16);
      color: #5eead4;
      border: 1px solid rgba(20, 184, 166, 0.35);
    }
    .iw-theme-light .iw-feedback.is-ok {
      color: #0f766e;
    }
    .iw-feedback.is-err {
      background: rgba(239, 68, 68, 0.16);
      color: #fca5a5;
      border: 1px solid rgba(239, 68, 68, 0.35);
    }
    .iw-theme-light .iw-feedback.is-err {
      color: #b91c1c;
    }
    .ppt-shape.no-anim {
      transition: none !important;
    }
    .ppt-media-ctrl {
      cursor: pointer !important;
      transition: opacity 0.16s ease, filter 0.16s ease, transform 0.12s ease;
    }
    .ppt-media-ctrl:hover {
      filter: brightness(1.08);
    }
    .ppt-media-ctrl:active {
      transform: scale(0.94);
    }
    .ppt-media-ctrl.is-media-paused {
      opacity: 0.42 !important;
      filter: grayscale(0.75);
    }
    .ppt-hidden {
      opacity: 0 !important;
      pointer-events: none !important;
    }
    .ppt-hidden.ppt-exiting {
      opacity: 1 !important;
    }
    @property --ppt-p { syntax: '<percentage>'; inherits: false; initial-value: 0%; }
    @keyframes pptFadeIn { from { opacity: 0; } to { opacity: 1; } }
    @keyframes pptFadeOut { from { opacity: 1; } to { opacity: 0; } }
    @keyframes pptPulse { 0% { transform: scale(1); } 50% { transform: scale(1.06); } 100% { transform: scale(1); } }

    #rotate-prompt {
      display: none;
      position: fixed;
      inset: 0;
      background: rgba(248, 250, 252, 0.76);
      backdrop-filter: blur(3px);
      color: #0f172a;
      z-index: 9999;
      flex-direction: column;
      align-items: center;
      justify-content: center;
      text-align: center;
      padding: 24px;
      gap: 12px;
    }
    @keyframes phoneTilt {
      0%, 15% { transform: rotate(0deg); }
      45%, 75% { transform: rotate(-90deg); }
      100% { transform: rotate(0deg); }
    }
    .rotate-phone-icon {
      animation: phoneTilt 1.35s ease-in-out infinite;
      transform-origin: center;
    }
    .rotate-btn {
      margin-top: 8px;
      padding: 9px 18px;
      border-radius: 8px;
      border: 1px solid #cbd5e1;
      background: #ffffff;
      color: #0f172a;
      font-weight: 600;
      font-size: 0.875rem;
      cursor: pointer;
      box-shadow: 0 2px 8px rgba(15, 23, 42, 0.08);
      transition: background 0.15s, border-color 0.15s;
    }
    .rotate-btn:hover {
      background: #f1f5f9;
      border-color: #94a3b8;
    }
    @media (max-width: 900px) and (orientation: portrait) {
      #rotate-prompt:not(.dismissed) { display: flex; }
    }

    /* Click-to-reveal content: transparent pictures laid over the finished slide, so
       every reveal the viewer makes stays on screen (like PowerPoint). */
    #slide-overlays-container {
      position: absolute;
      top: 0;
      left: 0;
      width: 100%;
      height: 100%;
      pointer-events: none;
      z-index: 10;
    }
    .reveal-overlay {
      position: absolute;
      top: 0;
      left: 0;
      width: 100%;
      height: 100%;
      background-size: 100% 100%;
      background-repeat: no-repeat;
      background-position: center;
      opacity: 0;
    }
    .reveal-overlay.shown {
      opacity: 1;
    }

    #slide-hotspots-container {
      position: absolute;
      top: 0;
      left: 0;
      width: 100%;
      height: 100%;
      pointer-events: none;
      z-index: 50;
    }

    .hyperlink-hotspot {
      position: absolute;
      z-index: 100;
      cursor: pointer;
      background-color: transparent !important;
      outline: none !important;
      border: none !important;
      box-shadow: none !important;
      pointer-events: auto;
    }
    .hyperlink-hotspot:hover {
      background-color: transparent !important;
      outline: none !important;
      border: none !important;
      box-shadow: none !important;
    }

    /* ── Bottom control bar ── */
    .control-bar {
      position: relative;
      height: 52px;
      background-color: #e2e8f0;
      border-top: 1px solid #cbd5e1;
      display: grid;
      grid-template-columns: 1fr auto 1fr;
      align-items: center;
      gap: 12px;
      padding: 0 16px;
      z-index: 90;
      user-select: none;
      flex-shrink: 0;
    }

    .control-left {
      display: flex;
      align-items: center;
      gap: 10px;
      min-width: 0;
      justify-self: start;
    }

    .nav-pill {
      display: flex;
      align-items: center;
      gap: 4px;
      background-color: #cbd5e1;
      padding: 3px 8px;
      border-radius: 20px;
      justify-self: center;
    }

    .nav-btn {
      background-color: #ffffff;
      border: none;
      color: #334155;
      width: 34px;
      height: 34px;
      border-radius: 50%;
      cursor: pointer;
      display: flex;
      align-items: center;
      justify-content: center;
      transition: all 0.15s ease;
      box-shadow: 0 1px 3px rgba(0,0,0,0.1);
    }
    .nav-btn:hover { background-color: #f8fafc; color: #0f172a; transform: scale(1.05); }
    .nav-btn.is-gated { background-color: #f1f5f9; color: #94a3b8; box-shadow: none; cursor: not-allowed; }
    .nav-btn.is-gated svg { opacity: 0.45; }
    .nav-btn.is-gated:hover { background-color: #f1f5f9; color: #94a3b8; transform: none; }
    .nav-btn:focus-visible, .fullscreen-btn:focus-visible, .toc-item:focus-visible {
      outline: 2px solid #2563eb;
      outline-offset: 2px;
    }
    .nav-btn svg { width: 18px; height: 18px; fill: currentColor; }
    .module-progress-bar {
      position: relative;
      width: 100%;
      height: 4px;
      background: rgba(148, 163, 184, 0.35);
      flex-shrink: 0;
      cursor: pointer;
      touch-action: none;
      z-index: 95;
      transition: height 0.14s ease, background 0.14s ease;
    }
    .module-progress-bar::before {
      content: '';
      position: absolute;
      left: 0;
      right: 0;
      top: -7px;
      bottom: -7px;
      z-index: 1;
    }
    .module-progress-bar:hover,
    .module-progress-bar.scrubbing {
      height: 6px;
      background: rgba(148, 163, 184, 0.5);
    }
    .module-progress-fill {
      position: relative;
      height: 100%;
      width: 0%;
      background: linear-gradient(90deg, #3b82f6 0%, #06b6d4 100%);
      box-shadow: 0 0 8px rgba(59, 130, 246, 0.35);
      border-radius: 0 999px 999px 0;
      transition: width 0.08s linear;
    }
    .module-progress-bar.scrubbing .module-progress-fill {
      transition: none;
    }
    .module-progress-fill::after {
      content: '';
      position: absolute;
      right: -6px;
      top: 50%;
      width: 12px;
      height: 12px;
      border-radius: 50%;
      background: #ffffff;
      border: 2.5px solid #2563eb;
      box-shadow: 0 2px 6px rgba(15, 23, 42, 0.28);
      transform: translateY(-50%) scale(0);
      transition: transform 0.14s cubic-bezier(0.22, 1, 0.36, 1);
      pointer-events: none;
      z-index: 2;
    }
    .module-progress-bar:hover .module-progress-fill::after,
    .module-progress-bar.scrubbing .module-progress-fill::after {
      transform: translateY(-50%) scale(1);
    }
    [data-tip] { position: relative; }
    [data-tip]::after {
      content: attr(data-tip);
      position: absolute;
      bottom: calc(100% + 9px);
      left: 50%;
      transform: translateX(-50%);
      background: #000000;
      color: #ffffff;
      font-size: 11px;
      font-weight: 500;
      line-height: 1.3;
      padding: 5px 9px;
      border-radius: 5px;
      white-space: nowrap;
      pointer-events: none;
      opacity: 0;
      z-index: 2000;
      box-shadow: 0 4px 12px rgba(0, 0, 0, 0.25);
    }
    .control-left [data-tip]::after {
      left: 0;
      transform: none;
    }
    .control-right [data-tip]::after {
      left: auto;
      right: 0;
      transform: none;
    }
    [data-tip]:hover::after { opacity: 1; }

    .control-right { display: flex; align-items: center; gap: 10px; justify-self: end; }

    .slide-indicator {
      font-size: 0.85rem;
      font-weight: 600;
      color: #475569;
      background: #ffffff;
      padding: 4px 10px;
      border-radius: 4px;
      border: 1px solid #cbd5e1;
      font-variant-numeric: tabular-nums;
    }

    .fullscreen-btn {
      background: transparent;
      border: none;
      color: #475569;
      width: 32px;
      height: 32px;
      border-radius: 4px;
      cursor: pointer;
      display: flex;
      align-items: center;
      justify-content: center;
    }
    .fullscreen-btn:hover { background-color: #cbd5e1; color: #0f172a; }
    .fullscreen-btn svg { width: 20px; height: 20px; fill: currentColor; }

    .vol-control {
      display: inline-flex;
      align-items: center;
      gap: 6px;
      padding: 2px 10px 2px 3px;
      border-radius: 999px;
      background: rgba(15, 23, 42, 0.06);
      border: 1px solid rgba(148, 163, 184, 0.35);
    }
    .vol-control .fullscreen-btn {
      width: 28px;
      height: 28px;
      border-radius: 50%;
    }
    .volume-slider {
      -webkit-appearance: none;
      appearance: none;
      width: 68px;
      height: 18px;
      margin: 0;
      padding: 0;
      background: transparent;
      cursor: pointer;
      outline: none;
    }
    .volume-slider::-webkit-slider-runnable-track {
      height: 4px;
      border-radius: 999px;
      background: linear-gradient(
        to right,
        #2563eb 0%,
        #2563eb var(--vol-pct, 100%),
        #cbd5e1 var(--vol-pct, 100%),
        #cbd5e1 100%
      );
    }
    .volume-slider::-webkit-slider-thumb {
      -webkit-appearance: none;
      appearance: none;
      width: 12px;
      height: 12px;
      border-radius: 50%;
      background: #ffffff;
      border: 2px solid #2563eb;
      margin-top: -4px;
      box-shadow: 0 1px 3px rgba(15, 23, 42, 0.28);
      transition: transform 0.12s ease;
    }
    .volume-slider:hover::-webkit-slider-thumb,
    .volume-slider:active::-webkit-slider-thumb {
      transform: scale(1.16);
    }
    .volume-slider::-moz-range-track {
      height: 4px;
      border-radius: 999px;
      background: #cbd5e1;
    }
    .volume-slider::-moz-range-progress {
      height: 4px;
      border-radius: 999px;
      background: #2563eb;
    }
    .volume-slider::-moz-range-thumb {
      width: 12px;
      height: 12px;
      border-radius: 50%;
      background: #ffffff;
      border: 2px solid #2563eb;
      box-shadow: 0 1px 3px rgba(15, 23, 42, 0.28);
    }
    .volume-pct {
      font-size: 10.5px;
      font-weight: 700;
      color: #334155;
      font-variant-numeric: tabular-nums;
      min-width: 28px;
      text-align: right;
      line-height: 1;
      user-select: none;
    }

    .slide-title-bar {
      font-size: 0.82rem;
      font-weight: 600;
      color: #334155;
      overflow: hidden;
      text-overflow: ellipsis;
      white-space: nowrap;
      max-width: 36vw;
      margin: 0 12px;
    }
    .lock-hint-pill {
      display: none;
      align-items: center;
      gap: 5px;
      font-size: 0.74rem;
      font-weight: 600;
      color: #b45309;
      background: #fef3c7;
      border: 1px solid #fcd34d;
      padding: 3px 9px;
      border-radius: 999px;
      white-space: nowrap;
    }
    .lock-hint-pill.visible { display: inline-flex; }
    .speed-btn {
      background: #ffffff;
      border: 1px solid #cbd5e1;
      color: #334155;
      font-size: 0.75rem;
      font-weight: 700;
      padding: 4px 8px;
      border-radius: 5px;
      cursor: pointer;
      font-variant-numeric: tabular-nums;
    }
    .speed-btn:hover { background: #f8fafc; color: #0f172a; }
    [data-trigger-step], .trigger-hotspot {
      transition: filter 0.18s ease, box-shadow 0.18s ease, transform 0.18s ease;
    }
    [data-trigger-step]:hover, .trigger-hotspot:hover {
      filter: drop-shadow(0 0 6px rgba(59, 130, 246, 0.55));
      cursor: pointer;
    }
    body.theme-dark .control-bar {
      background-color: #0f172a;
      border-top-color: #1e293b;
    }
    body.theme-dark .nav-pill { background-color: #1e293b; }
    body.theme-dark .nav-btn { background-color: #334155; color: #f1f5f9; }
    body.theme-dark .nav-btn:hover { background-color: #475569; color: #ffffff; }
    body.theme-dark .nav-btn.is-gated:hover { background-color: #334155; color: #f1f5f9; }
    body.theme-dark .slide-title-bar { color: #e2e8f0; }
    body.theme-dark .slide-indicator, body.theme-dark .speed-btn {
      background: #1e293b;
      border-color: #334155;
      color: #e2e8f0;
    }
    body.theme-dark .fullscreen-btn { color: #cbd5e1; }
    body.theme-dark .fullscreen-btn:hover { background-color: #1e293b; color: #ffffff; }
    body.theme-dark .toc-drawer { background: #0f172a; border-right-color: #1e293b; }
    body.theme-dark .toc-header { color: #cbd5e1; border-bottom-color: #1e293b; }
    body.theme-dark .toc-item { color: #cbd5e1; }
    body.theme-dark .toc-item:hover { background: #1e293b; }
    body.theme-dark .toc-item.active { background: #1e3a8a; border-color: #3b82f6; color: #ffffff; }
    body.theme-dark .lock-hint-pill { background: #451a03; border-color: #92400e; color: #fde68a; }
    @media (max-width: 640px) {
      .control-bar { padding: 0 8px; height: 48px; }
      .slide-title-bar, .lock-hint-pill { display: none !important; }
      .control-right { gap: 6px; }
      .nav-btn { width: 32px; height: 32px; }
    }

    /* ── Slide Menu (TOC) Drawer & Resume Toast ── */
    .toc-drawer {
      width: 260px;
      background: #ffffff;
      border-right: 1px solid #cbd5e1;
      display: none;
      flex-direction: column;
      flex-shrink: 0;
      z-index: 80;
    }
    .toc-drawer.open { display: flex; }
    .toc-header {
      padding: 12px 14px;
      font-size: 0.8rem;
      font-weight: 700;
      text-transform: uppercase;
      letter-spacing: 0.05em;
      color: #475569;
      border-bottom: 1px solid #e2e8f0;
      display: flex;
      align-items: center;
      justify-content: space-between;
    }
    .toc-list {
      flex: 1;
      overflow-y: auto;
      padding: 8px;
      display: flex;
      flex-direction: column;
      gap: 0;
      scrollbar-width: thin;
      scrollbar-color: rgba(148, 163, 184, 0.55) transparent;
    }
    .toc-list::-webkit-scrollbar { width: 5px; }
    .toc-list::-webkit-scrollbar-track { background: transparent; }
    .toc-list::-webkit-scrollbar-thumb { background: rgba(148, 163, 184, 0.55); border-radius: 999px; }
    .toc-list::-webkit-scrollbar-thumb:hover { background: rgba(100, 116, 139, 0.8); }
    .toc-item {
      position: relative;
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 6px;
      min-height: 34px;
      padding: 0 10px 0 0;
      border-radius: 6px;
      border: none;
      background: transparent;
      color: #334155;
      font-size: 0.82rem;
      font-weight: 500;
      text-align: left;
      cursor: pointer;
      width: 100%;
    }
    .toc-item-title {
      padding: 7px 0;
    }
    .toc-item:hover { background: #f1f5f9; }
    .toc-item.is-topic {
      font-weight: 600;
      color: #0f172a;
    }
    .toc-item.is-child {
      font-size: 0.77rem;
      color: #475569;
    }
    .toc-graph {
      position: relative;
      align-self: stretch;
      flex-shrink: 0;
    }
    .toc-thread-line {
      position: absolute;
      top: 0;
      bottom: 0;
      width: 1px;
      background: #94a3b8;
      pointer-events: none;
    }
    .toc-thread-line.from-parent {
      top: 74%;
    }
    .toc-thread-hook {
      position: absolute;
      top: 0;
      height: 50%;
      width: 10px;
      box-sizing: border-box;
      border-left: 1px solid #94a3b8;
      border-bottom: 1px solid #94a3b8;
      border-bottom-left-radius: 7px;
      pointer-events: none;
    }
    .toc-item.locked {
      opacity: 0.48;
      cursor: not-allowed;
    }
    .toc-item.locked:hover { background: transparent; }
    .toc-lock {
      font-size: 0.72rem;
      color: #94a3b8;
      flex-shrink: 0;
    }
    .toc-item.active {
      background: #eff6ff;
      border-color: #bfdbfe;
      color: #1d4ed8;
      font-weight: 600;
    }
    .toc-item-title {
      overflow: hidden;
      text-overflow: ellipsis;
      white-space: nowrap;
      flex: 1;
    }
    .toc-check {
      color: #16a34a;
      font-weight: 700;
      font-size: 0.8rem;
      flex-shrink: 0;
    }
    .player-toast {
      position: fixed;
      top: 16px;
      left: 50%;
      transform: translateX(-50%);
      background: #0f172a;
      color: #ffffff;
      font-size: 0.82rem;
      font-weight: 600;
      padding: 8px 16px;
      border-radius: 999px;
      box-shadow: 0 6px 20px rgba(15, 23, 42, 0.25);
      z-index: 9500;
      display: none;
      pointer-events: none;
    }
  </style>
</head>
<body>

  <div id="rotate-prompt">
    <svg class="rotate-phone-icon" width="46" height="46" viewBox="0 0 24 24" fill="none" stroke="#2563eb" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round">
      <rect x="6" y="2" width="12" height="20" rx="2" ry="2"></rect>
      <path d="M12 18h.01"></path>
    </svg>
    <div style="font-size:1.05rem;font-weight:700;color:#0f172a;">Rotate to Landscape</div>
    <div style="font-size:0.85rem;color:#475569;max-width:290px;line-height:1.45;">This learning module is designed for widescreen viewing. Rotate your device sideways for the best experience.</div>
    <button class="rotate-btn" onclick="document.getElementById('rotate-prompt').classList.add('dismissed')">Continue in Portrait</button>
  </div>

  <div class="player-toast" id="player-toast"></div>

  <div id="player-wrapper">

    <!-- Middle row: slide viewport -->
    <div class="content-row">
      <aside class="toc-drawer" id="toc-drawer" aria-label="Lesson slides">
        <div class="toc-header">
          <span>Lesson Outline</span>
          <button class="fullscreen-btn" onclick="toggleTocDrawer()" style="width:24px;height:24px;" data-tip="Close Menu">
            <svg viewBox="0 0 24 24"><path d="M19 6.41L17.59 5 12 10.59 6.41 5 5 6.41 10.59 12 5 17.59 6.41 19 12 13.41 17.59 19 19 17.59 13.41 12z"/></svg>
          </button>
        </div>
        <div class="toc-list" id="toc-list"></div>
      </aside>

      <!-- Slide area -->
      <div class="slide-viewport">
        <div id="interactive-slide-container">
          <div id="interactive-slide-bg">
            <div id="slide-dom-outgoing"></div>
            <div id="slide-dom-stage"></div>
            <div id="slide-bg-0" class="slide-bg-layer active" style="display:none;"></div>
            <div id="slide-bg-1" class="slide-bg-layer" style="display:none;"></div>
            <div id="slide-overlays-container"></div>
            <div id="slide-hotspots-container"></div>
          </div>
        </div>
      </div>

    </div>

    <!-- Video-style full-width progress bar -->
    <div class="module-progress-bar" id="module-progress-bar" aria-label="Lesson progress">
      <div class="module-progress-fill" id="module-progress-fill"></div>
    </div>

    <!-- Bottom control bar -->
    <div class="control-bar">
      <div class="control-left">
        <button class="fullscreen-btn" id="toc-btn" onclick="toggleTocDrawer()" data-tip="Lesson Outline" aria-label="Toggle Lesson Outline">
          <svg viewBox="0 0 24 24"><path d="M3 18h18v-2H3v2zm0-5h18v-2H3v2zm0-7v2h18V6H3z"/></svg>
        </button>
        <span class="slide-indicator" id="slide-indicator" aria-live="polite">01 / 01</span>
        <span class="slide-title-bar" id="slide-title-bar"></span>
      </div>

      <div class="nav-pill">
        <button class="nav-btn" id="prev-btn" onclick="manualPrev()" data-tip="Previous Slide" aria-label="Previous Slide">
          <svg viewBox="0 0 24 24"><path d="M6 6h2v12H6zm3.5 6l8.5 6V6z"/></svg>
        </button>
        <button class="nav-btn" id="play-pause-btn" onclick="togglePlayPause()" data-tip="Play / Pause" aria-label="Play or Pause">
          <svg id="play-icon" viewBox="0 0 24 24"><path d="M8 5v14l11-7z"/></svg>
          <svg id="pause-icon" viewBox="0 0 24 24" style="display:none;"><path d="M6 19h4V5H6v14zm8-14v14h4V5h-4z"/></svg>
        </button>
        <button class="nav-btn" id="replay-btn" onclick="replayCurrentSlide()" data-tip="Replay Slide" aria-label="Replay Current Slide">
          <svg viewBox="0 0 24 24"><path d="M12 5V1L7 6l5 5V7c3.31 0 6 2.69 6 6s-2.69 6-6 6-6-2.69-6-6H4c0 4.42 3.58 8 8 8s8-3.58 8-8-3.58-8-8-8z"/></svg>
        </button>
        <button class="nav-btn" id="next-btn" onclick="manualNext()" data-tip="Next Slide" aria-label="Next Slide">
          <svg viewBox="0 0 24 24"><path d="M6 18l8.5-6L6 6v12zM16 6v12h2V6h-2z"/></svg>
        </button>
      </div>

      <div class="control-right">
        <span class="lock-hint-pill" id="lock-hint-pill" aria-live="polite"></span>
        <button class="speed-btn" id="speed-btn" onclick="cyclePlaybackSpeed()" data-tip="Playback Speed" aria-label="Playback Speed" style="display:none;">1x</button>
        <div class="vol-control">
          <button class="fullscreen-btn" id="mute-btn" onclick="toggleMute()" data-tip="Mute Audio" aria-label="Mute or Unmute Audio">
            <svg id="vol-on-icon" viewBox="0 0 24 24"><path d="M3 9v6h4l5 5V4L7 9H3zm13.5 3c0-1.77-1.02-3.29-2.5-4.03v8.05c1.48-.73 2.5-2.25 2.5-4.02zM14 3.23v2.06c2.89.86 5 3.54 5 6.71s-2.11 5.85-5 6.71v2.06c4.01-.91 7-4.49 7-8.77s-2.99-7.86-7-8.77z"/></svg>
            <svg id="vol-off-icon" viewBox="0 0 24 24" style="display:none;"><path d="M16.5 12c0-1.77-1.02-3.29-2.5-4.03v2.21l2.45 2.45c.03-.2.05-.41.05-.63zm2.5 0c0 .94-.2 1.82-.54 2.64l1.51 1.51C20.63 14.91 21 13.5 21 12c0-4.28-2.99-7.86-7-8.77v2.06c2.89.86 5 3.54 5 6.71zM4.27 3L3 4.27 7.73 9H3v6h4l5 5v-6.73l4.25 4.25c-.67.52-1.42.93-2.25 1.18v2.06c1.38-.31 2.63-.95 3.69-1.81L19.73 21 21 19.73l-9-9L4.27 3zM12 4L9.91 6.09 12 8.18V4z"/></svg>
          </button>
          <input type="range" id="volume-slider" class="volume-slider" min="0" max="1" step="0.05" value="1" style="--vol-pct:100%" oninput="setPlayerVolume(this.value)" aria-label="Volume" />
          <span class="volume-pct" id="volume-pct">100%</span>
        </div>
        <button class="fullscreen-btn" onclick="toggleFullscreen()" data-tip="Toggle Fullscreen" aria-label="Toggle Fullscreen">
          <svg viewBox="0 0 24 24"><path d="M7 14H5v5h5v-2H7v-3zm-2-4h2V7h3V5H5v5zm12 7h-3v2h5v-5h-2v3zM14 5v2h3v3h2V5h-5z"/></svg>
        </button>
      </div>
    </div>
  </div>

  <script>
    let currentSlide = 0;
    let currentStep = 0;
    let isAutoPlaying = false;
    let playInterval = null;
    const totalSlides = __NUM_SLIDES__;
    const slideMeta = __SLIDE_META_JSON__;
    const videoData = __VIDEO_DATA_JSON__;
    const videoUrls = {};
    const imageData = __IMAGE_DATA_JSON__;
    const playerSettings = __PLAYER_SETTINGS_JSON__;
    const visitedSlidesSet = new Set();
    let isPlayerMuted = false;
    let playerVolume = 1;
    let lastNonZeroVolume = 1;
    let playbackSpeed = 1;
    const SPEED_STEPS = [1, 1.25, 1.5, 2];

    function cyclePlaybackSpeed() {
      const idx = SPEED_STEPS.indexOf(playbackSpeed);
      playbackSpeed = SPEED_STEPS[(idx + 1) % SPEED_STEPS.length];
      const btn = document.getElementById('speed-btn');
      if (btn) btn.textContent = playbackSpeed + 'x';
      activeAudioPlayers.forEach(entry => {
        try { entry.audio.playbackRate = playbackSpeed; } catch (e) {}
      });
      const v = document.getElementById('slide-interactive-video');
      if (v) { try { v.playbackRate = playbackSpeed; } catch (e) {} }
    }

    function replayCurrentSlide() {
      stopAutoPlay();
      goToSlide(currentSlide, false);
    }
    const audioData = __AUDIO_DATA_JSON__;
    const activeAudioPlayers = [];
    const activeAudioTimers = [];

    function _slideGlobalStartSec(slideIdx) {
      let acc = 0;
      for (let k = 0; k < slideIdx && k < slideMeta.length; k++) {
        const m = slideMeta[k];
        acc += (m && m.studioDurationSec && m.studioDurationSec > 0) ? Number(m.studioDurationSec) : 3.0;
      }
      return acc;
    }

    function stopAllAudio(targetSlideIdx = null) {
      while (activeAudioTimers.length) {
        clearTimeout(activeAudioTimers.pop());
      }
      const targetStartSec = (targetSlideIdx !== null) ? _slideGlobalStartSec(targetSlideIdx) : 0;
      for (let i = activeAudioPlayers.length - 1; i >= 0; i--) {
        const entry = activeAudioPlayers[i];
        const spillsIntoTarget = entry.audio.loop || (entry.cueEndGlobalSec === Infinity) || (entry.cueEndGlobalSec > targetStartSec + 0.05);
        const keep = (
          targetSlideIdx !== null &&
          entry.acrossSlides &&
          targetSlideIdx >= entry.startSlide &&
          (entry.endSlide === null || targetSlideIdx <= entry.endSlide) &&
          spillsIntoTarget &&
          !entry.audio.ended
        );
        if (!keep) {
          if (entry.stopTimer) { clearTimeout(entry.stopTimer); entry.stopTimer = null; }
          try { entry.audio.pause(); entry.audio.currentTime = 0; } catch (e) {}
          activeAudioPlayers.splice(i, 1);
        }
      }
    }

    function pauseActiveAudio() {
      while (activeAudioTimers.length) {
        clearTimeout(activeAudioTimers.pop());
      }
      activeAudioPlayers.forEach(entry => {
        if (!entry || !entry.audio) return;
        if (entry.stopTimer) { clearTimeout(entry.stopTimer); entry.stopTimer = null; }
        if (!entry.audio.paused) {
          entry.pausedByUser = true;
          try { entry.audio.pause(); } catch (e) {}
        }
      });
    }

    function resumePausedAudio() {
      activeAudioPlayers.forEach(entry => {
        if (!entry || !entry.audio) return;
        if (entry.pausedByUser && !entry.audio.ended) {
          entry.pausedByUser = false;
          const pr = entry.audio.play();
          if (pr && pr.catch) pr.catch(() => {});
        }
      });
    }

    function stopNonLoopedAudio(atSlideEnd = false) {
      while (activeAudioTimers.length) {
        clearTimeout(activeAudioTimers.pop());
      }
      const curEndSec = _slideGlobalStartSec(currentSlide + 1);
      for (let i = activeAudioPlayers.length - 1; i >= 0; i--) {
        const entry = activeAudioPlayers[i];
        if (!entry.audio.loop) {
          const spillsNextSlide = atSlideEnd && entry.acrossSlides && (entry.cueEndGlobalSec === Infinity || entry.cueEndGlobalSec > curEndSec + 0.05);
          if (entry.stopTimer) { clearTimeout(entry.stopTimer); entry.stopTimer = null; }
          if (spillsNextSlide && !entry.audio.ended) {
            entry.pausedByUser = true;
            try { entry.audio.pause(); } catch (e) {}
          } else {
            try { entry.audio.pause(); entry.audio.currentTime = 0; } catch (e) {}
            activeAudioPlayers.splice(i, 1);
          }
        }
      }
    }

    let _audioUnlockHooked = false;
    function _unlockBlockedAudio() {
      if (_audioUnlockHooked) return;
      _audioUnlockHooked = true;
      const resume = () => {
        _audioUnlockHooked = false;
        activeAudioPlayers.forEach(entry => {
          if (entry && entry.audio && entry.audio.paused && !entry.pausedByUser) {
            entry.audio.play().catch(() => {});
          }
        });
      };
      document.addEventListener('pointerdown', resume, { once: true, capture: true });
      document.addEventListener('keydown', resume, { once: true, capture: true });
    }

    function _playEmbeddedCue(slideIdx, cue, startSec = 0) {
      const src = audioData[cue.audioKey];
      if (!src) return null;
      const a = new Audio(src);
      a.loop = false;
      a.muted = isPlayerMuted;
      a.playbackRate = playbackSpeed;
      const baseVol = Math.min(1, Math.max(0, cue.volume !== undefined ? Number(cue.volume) : 1));
      a.volume = Math.min(1, Math.max(0, baseVol * playerVolume));
      if (startSec > 0) {
        a.addEventListener('loadedmetadata', () => { try { a.currentTime = startSec; } catch (_) {} }, { once: true });
      }
      const entry = {
        audio: a,
        baseVolume: baseVol,
        audioKey: cue.audioKey,
        acrossSlides: false,
        startSlide: slideIdx,
        endSlide: null,
        cueEndGlobalSec: Infinity,
        pausedByUser: false,
        stopTimer: null,
      };
      a.addEventListener('ended', () => {
        const idx = activeAudioPlayers.indexOf(entry);
        if (idx >= 0) activeAudioPlayers.splice(idx, 1);
      });
      activeAudioPlayers.push(entry);
      const pr = a.play();
      if (pr && pr.catch) pr.catch(() => { _unlockBlockedAudio(); });
      return entry;
    }

    function handleMediaControlTrigger(ctrlEl, actions, slideIdx) {
      const meta = slideMeta[slideIdx];
      let anyPaused = false;
      (actions || []).forEach(act => {
        const aKey = act.audioKey;
        const action = act.action || 'togglePause';
        let entry = activeAudioPlayers.find(e => e && e.audioKey === aKey);
        if (!entry) {
          // If it hasn't started yet (e.g. blocked autoplay or after ended), locate cue
          const cue = (meta && Array.isArray(meta.audioCues)) ? meta.audioCues.find(c => c.audioKey === aKey) : null;
          if (!cue) return;
          if (action === 'pause' || action === 'stop') {
            anyPaused = true;
            return;
          }
          entry = _playEmbeddedCue(slideIdx, cue, Number(act.startSec) || 0);
          return;
        }
        const a = entry.audio;
        if (action === 'togglePause') {
          if (!a.paused && !a.ended) {
            entry.pausedByUser = true;
            try { a.pause(); } catch (_) {}
            anyPaused = true;
          } else {
            entry.pausedByUser = false;
            if (a.ended) { try { a.currentTime = 0; } catch (_) {} }
            const pr = a.play();
            if (pr && pr.catch) pr.catch(() => {});
          }
        } else if (action === 'pause') {
          entry.pausedByUser = true;
          try { a.pause(); } catch (_) {}
          anyPaused = true;
        } else if (action === 'stop') {
          entry.pausedByUser = true;
          try { a.pause(); a.currentTime = 0; } catch (_) {}
          anyPaused = true;
        } else if (action === 'play' || action === 'playFrom') {
          entry.pausedByUser = false;
          if (action === 'playFrom') { try { a.currentTime = Number(act.startSec) || 0; } catch (_) {} }
          const pr = a.play();
          if (pr && pr.catch) pr.catch(() => {});
        }
      });
      if (ctrlEl) {
        ctrlEl.classList.toggle('is-media-paused', anyPaused);
        ctrlEl.setAttribute('aria-pressed', anyPaused ? 'true' : 'false');
      }
    }

    function playStepAudio(slideIdx, stepIdx) {
      const meta = slideMeta[slideIdx];
      if (!meta || !Array.isArray(meta.audioCues) || !meta.audioCues.length) return;
      const stepCues = meta.audioCues.filter(cue => (cue.triggerStep === null || cue.triggerStep === undefined) && Number(cue.step) === Number(stepIdx));
      if (stepCues.length) {
        // Stop previous step-local audio so each animation step's voiceover plays cleanly
        for (let i = activeAudioPlayers.length - 1; i >= 0; i--) {
          const entry = activeAudioPlayers[i];
          if (!entry.acrossSlides) {
            try { entry.audio.pause(); entry.audio.currentTime = 0; } catch (e) {}
            activeAudioPlayers.splice(i, 1);
          }
        }
      }
      stepCues.forEach(cue => {
        const src = audioData[cue.audioKey];
        if (!src) return;
        if (activeAudioPlayers.some(e => e.audioKey === cue.audioKey && !e.audio.paused)) return;
        const delay = Math.max(0, Number(cue.delayMs) || 0);
        const timer = setTimeout(() => {
          if (currentSlide !== slideIdx) return;
          try {
            const a = new Audio(src);
            a.loop = false;
            a.muted = isPlayerMuted;
            a.playbackRate = playbackSpeed;
            const baseVol = Math.min(1, Math.max(0, cue.volume !== undefined ? Number(cue.volume) : 1));
            a.volume = Math.min(1, Math.max(0, baseVol * playerVolume));
            const cropSec = Number(cue.durationSec);
            const trimIn = Math.max(0, Number(cue.trimStartSec) || 0);
            if (trimIn > 0) a.addEventListener('loadedmetadata', () => { try { a.currentTime = trimIn; } catch (_) {} }, { once: true });
            const stepsCount = Math.max(1, linearLimitOf(meta));
            const stTimes = Array.isArray(meta.stepTimes) && meta.stepTimes.length >= stepsCount ? meta.stepTimes : null;
            const stepStartSec = stTimes ? (Number(stTimes[Math.min(Number(cue.step) || 0, stTimes.length - 1)]) || 0) : 0;
            const cueEndGlobalSec = (cropSec > 0)
              ? (_slideGlobalStartSec(slideIdx) + stepStartSec + delay / 1000 + cropSec)
              : Infinity;
            const entry = {
              audio: a,
              baseVolume: baseVol,
              audioKey: cue.audioKey,
              acrossSlides: !!cue.acrossSlides,
              startSlide: slideIdx,
              endSlide: (cue.endSlide !== undefined && cue.endSlide !== null) ? Number(cue.endSlide) : null,
              cueEndGlobalSec,
              stopTimer: null,
            };
            const stopNow = () => {
              if (entry.stopTimer) { clearTimeout(entry.stopTimer); entry.stopTimer = null; }
              try { a.pause(); a.currentTime = 0; } catch (e) {}
              const idx = activeAudioPlayers.indexOf(entry);
              if (idx >= 0) activeAudioPlayers.splice(idx, 1);
            };
            a.addEventListener('ended', stopNow);
            if (cropSec > 0 && !(cue.loop && cue.acrossSlides)) {
              entry.stopTimer = setTimeout(stopNow, Math.round(cropSec * 1000));
              a.addEventListener('timeupdate', () => { if (a.currentTime >= (trimIn + cropSec)) stopNow(); });
            }
            activeAudioPlayers.push(entry);
            const pr = a.play();
            if (pr && pr.catch) pr.catch(() => { _unlockBlockedAudio(); });
          } catch (e) {}
        }, delay);
        activeAudioTimers.push(timer);
      });
    }

    function playTriggerAudio(slideIdx, triggerStepIdx) {
      while (activeAudioTimers.length) {
        clearTimeout(activeAudioTimers.pop());
      }
      // Strictly no overlap: stop any non-BGM audio currently playing before starting this click item's MP3
      for (let i = activeAudioPlayers.length - 1; i >= 0; i--) {
        const entry = activeAudioPlayers[i];
        if (!entry.acrossSlides) {
          try { entry.audio.pause(); entry.audio.currentTime = 0; } catch (e) {}
          activeAudioPlayers.splice(i, 1);
        }
      }
      const meta = slideMeta[slideIdx];
      if (!meta || !Array.isArray(meta.audioCues)) return;
      const cue = meta.audioCues.find(c => Number(c.triggerStep) === Number(triggerStepIdx));
      if (!cue) return;
      const src = audioData[cue.audioKey];
      if (!src) return;
      try {
        const a = new Audio(src);
        a.loop = false;
        a.muted = isPlayerMuted;
        a.playbackRate = playbackSpeed;
        const baseVol = Math.min(1, Math.max(0, cue.volume !== undefined ? Number(cue.volume) : 1));
        a.volume = Math.min(1, Math.max(0, baseVol * playerVolume));
        const cropSec = Number(cue.durationSec);
        const trimIn = Math.max(0, Number(cue.trimStartSec) || 0);
        if (trimIn > 0) a.addEventListener('loadedmetadata', () => { try { a.currentTime = trimIn; } catch (_) {} }, { once: true });
        const entry = { audio: a, baseVolume: baseVol, audioKey: cue.audioKey, acrossSlides: false, startSlide: slideIdx, endSlide: slideIdx, stopTimer: null };
        const stopNow = () => {
          if (entry.stopTimer) { clearTimeout(entry.stopTimer); entry.stopTimer = null; }
          try { a.pause(); a.currentTime = 0; } catch (e) {}
          const idx = activeAudioPlayers.indexOf(entry);
          if (idx >= 0) activeAudioPlayers.splice(idx, 1);
        };
        a.addEventListener('ended', stopNow);
        if (cropSec > 0) {
          entry.stopTimer = setTimeout(stopNow, Math.round(cropSec * 1000));
          a.addEventListener('timeupdate', () => { if (a.currentTime >= (trimIn + cropSec)) stopNow(); });
        }
        activeAudioPlayers.push(entry);
        const pr = a.play();
        if (pr && pr.catch) pr.catch(() => {});
      } catch (e) {}
    }

    const slideIndicator = document.getElementById('slide-indicator');
    const interBg = document.getElementById('interactive-slide-bg');

    function toggleFullscreen() {
      const playerWrapper = document.getElementById('player-wrapper');
      if (!document.fullscreenElement && !document.webkitFullscreenElement && !document.msFullscreenElement) {
        if (playerWrapper.requestFullscreen) { playerWrapper.requestFullscreen(); }
        else if (playerWrapper.webkitRequestFullscreen) { playerWrapper.webkitRequestFullscreen(); }
        else if (playerWrapper.msRequestFullscreen) { playerWrapper.msRequestFullscreen(); }
      } else {
        if (document.exitFullscreen) { document.exitFullscreen(); }
        else if (document.webkitExitFullscreen) { document.webkitExitFullscreen(); }
        else if (document.msExitFullscreen) { document.msExitFullscreen(); }
      }
    }

    let autoStepTimer = null;

    let autoStepToken = 0;

    function clearAutoStepTimer() {
      autoStepToken++;
      if (autoStepTimer) {
        clearTimeout(autoStepTimer);
        autoStepTimer = null;
      }
    }

    /* ---- Step image preloading -------------------------------------------------
       Every animation step is a full-slide image. They are loaded and decoded ahead
       of time (current slide and its neighbours) so a step never shows a blank or
       half-loaded slide, and the build timing is not eaten by image loading. */
    const imageCache = {};

    function stepImageUrl(slideIdx, stepIdx) {
      const m = slideMeta[slideIdx];
      if (!m) return '';
      const val = (m.stepBgs && m.stepBgs[stepIdx]) || m.bg || '';
      return val ? getAssetUrl(val) : '';
    }

    function preloadImage(url) {
      if (!url) return Promise.resolve();
      if (imageCache[url]) return imageCache[url].promise;
      const entry = { ready: false, img: new Image() };
      entry.promise = new Promise(resolve => {
        const done = () => { entry.ready = true; resolve(); };
        entry.img.onload = () => {
          if (entry.img.decode) { entry.img.decode().then(done, done); } else { done(); }
        };
        entry.img.onerror = done;
        entry.img.src = url;
      });
      imageCache[url] = entry;
      return entry.promise;
    }

    function isImageReady(url) {
      return !url || !!(imageCache[url] && imageCache[url].ready);
    }

    function preloadAroundSlide(index) {
      const keep = {};
      [index, index + 1, index - 1].forEach(i => {
        const m = slideMeta[i];
        if (!m) return;
        const count = (m.stepBgs && m.stepBgs.length) || 1;
        for (let k = 0; k < count; k++) {
          const url = stepImageUrl(i, k);
          if (url) { keep[url] = true; preloadImage(url); }
        }
      });
      Object.keys(imageCache).forEach(url => { if (!keep[url]) delete imageCache[url]; });
    }

    function stepFadeMs(meta, stepIdx) {
      const d = meta && meta.stepDurations ? meta.stepDurations[stepIdx] : 0;
      return Math.min(Math.max(d > 0 ? d : 300, 120), 2000);
    }

    let activeLayerIndex = 0;
    let renderToken = 0;

    function showSlideImage(url, fadeMs) {
      const layers = [document.getElementById('slide-bg-0'), document.getElementById('slide-bg-1')];
      if (!layers[0] || !layers[1]) return;
      const currLayer = layers[activeLayerIndex];
      const nextLayer = layers[activeLayerIndex === 0 ? 1 : 0];
      const bg = url ? `url("${url}")` : 'none';

      if (!fadeMs) {
        currLayer.style.transition = 'none';
        nextLayer.style.transition = 'none';
        currLayer.style.backgroundImage = bg;
        currLayer.classList.remove('under');
        currLayer.classList.add('active');
        nextLayer.classList.remove('active', 'under');
        return;
      }

      // Reset the hidden layer instantly, load the new image into it, then fade it
      // in above the current image (which stays fully opaque underneath).
      nextLayer.style.transition = 'none';
      nextLayer.classList.remove('active', 'under');
      nextLayer.style.backgroundImage = bg;
      void nextLayer.offsetWidth;
      nextLayer.style.transition = `opacity ${fadeMs}ms ease-in-out`;
      currLayer.style.transition = 'none';
      currLayer.classList.remove('active');
      currLayer.classList.add('under');
      nextLayer.classList.add('active');
      activeLayerIndex = activeLayerIndex === 0 ? 1 : 0;
    }

    /* Build steps follow the original deck, exactly as PowerPoint plays it:
       "After Previous" / "With Previous" steps arrive by themselves, one after another,
       timed from the deck's own delays and durations; "On Click" steps wait for the
       viewer (Next button, click on the slide, Right arrow / Space / Enter).
       Flip AUTO_ADVANCE_BUILD_STEPS to false to make every step wait for a click. */
    const AUTO_ADVANCE_BUILD_STEPS = true;
    /* Honour "advance slide after N seconds" when the deck defines it. */
    const HONOR_SLIDE_AUTO_ADVANCE = true;

    function linearLimitOf(meta) {
      return (meta && (meta.linearStepsCount || meta.stepsCount)) || 1;
    }

    function isAutoStepAt(meta, idx) {
      return ((meta.stepTriggers || [])[idx] || 'auto') === 'auto';
    }

    function scheduleNextAutoStep() {
      clearAutoStepTimer();
      if (!AUTO_ADVANCE_BUILD_STEPS) return;
      if (isAutoPlaying) return;
      const meta = slideMeta[currentSlide];
      if (!meta) return;

      const nextStepIdx = currentStep + 1;
      if (nextStepIdx >= linearLimitOf(meta)) return;
      // The cascade stops at the first click step and resumes after it if automatic steps follow.
      if (!isAutoStepAt(meta, nextStepIdx)) return;

      const intervals = meta.stepIntervals || [];
      const rawDelay = (intervals[nextStepIdx] && intervals[nextStepIdx] > 0) ? intervals[nextStepIdx] : 250;
      const delay = Math.max(80, Math.round(rawDelay / playbackSpeed));
      const token = autoStepToken;
      const slideAtSchedule = currentSlide;
      autoStepTimer = setTimeout(() => {
        autoStepTimer = null;
        preloadImage(stepImageUrl(slideAtSchedule, nextStepIdx)).then(() => {
          if (token !== autoStepToken || currentSlide !== slideAtSchedule || isAutoPlaying) return;
          if (currentStep < nextStepIdx) {
            currentStep = nextStepIdx;
            renderCurrentStep(true);
            scheduleNextAutoStep();
          }
        });
      }, delay);
    }

    let slideAdvanceTimer = null;

    function cancelSlideAdvance() {
      if (slideAdvanceTimer) {
        clearTimeout(slideAdvanceTimer);
        slideAdvanceTimer = null;
      }
    }

    const completedInteractiveSlides = new Set();
    const slideRevealedHistory = {};

    function getRequiredTriggerSteps(slideIdx) {
      const meta = slideMeta[slideIdx];
      if (!meta || !meta.triggerMap) return [];
      return Array.from(new Set(Object.values(meta.triggerMap)));
    }

    var widgetResponses = {};

    function _getRequiredWidgets(slideIdx) {
      const meta = slideMeta[slideIdx];
      if (!meta || !Array.isArray(meta.interactiveWidgets)) return [];
      return meta.interactiveWidgets.filter(w => w.required !== false);
    }

    function isSlideGateRequired(slideIdx) {
      const meta = slideMeta[slideIdx];
      if (!meta) return false;
      const hasReqTrig = getRequiredTriggerSteps(slideIdx).length > 0 && meta.requireAllClicks !== false;
      const hasReqWidgets = _getRequiredWidgets(slideIdx).length > 0;
      return hasReqTrig || hasReqWidgets;
    }

    function getSlideInteractionStatus(slideIdx) {
      const req = getRequiredTriggerSteps(slideIdx);
      const reqWidgets = _getRequiredWidgets(slideIdx);
      const totalReq = req.length + reqWidgets.length;
      if (!totalReq) return { required: 0, done: 0, complete: true, gated: false };
      const rev = (slideIdx === currentSlide) ? revealed : (slideRevealedHistory[slideIdx] || []);
      const meta = slideMeta[slideIdx];
      const trigNeeded = (meta && meta.requireAllClicks !== false) ? req.length : 0;
      const doneTrig = trigNeeded ? req.filter(s => rev.indexOf(s) !== -1).length : 0;
      const sResp = widgetResponses[slideIdx] || {};
      const doneWidgets = reqWidgets.filter(w => sResp[w.id] && sResp[w.id].submitted).length;
      const done = doneTrig + doneWidgets;
      const effectiveReq = trigNeeded + reqWidgets.length;
      const complete = done >= effectiveReq;
      if (complete && !reqWidgets.length) completedInteractiveSlides.add(slideIdx);
      return { required: effectiveReq, done, complete, gated: isSlideGateRequired(slideIdx) };
    }

    function isSlideInteractionComplete(slideIdx) {
      const st = getSlideInteractionStatus(slideIdx);
      if (!st.gated) return true;
      return st.complete;
    }

    function hasAnyInteractiveTriggers(slideIdx) {
      const meta = slideMeta[slideIdx];
      const hasWidgets = !!(meta && Array.isArray(meta.interactiveWidgets) && meta.interactiveWidgets.length);
      return getRequiredTriggerSteps(slideIdx).length > 0 || hasWidgets;
    }

    function _syncAudioVolumeUI() {
      activeAudioPlayers.forEach(entry => {
        if (entry && entry.audio) {
          entry.audio.muted = isPlayerMuted;
          const bv = entry.baseVolume !== undefined ? entry.baseVolume : 1;
          entry.audio.volume = Math.min(1, Math.max(0, bv * playerVolume));
        }
      });
      const v = document.getElementById('slide-interactive-video');
      if (v) {
        v.muted = isPlayerMuted;
        v.volume = playerVolume;
      }
      const onI = document.getElementById('vol-on-icon');
      const offI = document.getElementById('vol-off-icon');
      const btn = document.getElementById('mute-btn');
      const slider = document.getElementById('volume-slider');
      const effectivelyMuted = isPlayerMuted || playerVolume <= 0;
      if (onI) onI.style.display = effectivelyMuted ? 'none' : 'block';
      if (offI) offI.style.display = effectivelyMuted ? 'block' : 'none';
      const pct = effectivelyMuted ? 0 : Math.round(playerVolume * 100);
      if (btn) btn.setAttribute('data-tip', effectivelyMuted ? 'Unmute Audio' : `Mute Audio (${pct}%)`);
      if (slider) {
        slider.value = effectivelyMuted ? '0' : String(playerVolume);
        slider.style.setProperty('--vol-pct', pct + '%');
      }
      const pctEl = document.getElementById('volume-pct');
      if (pctEl) pctEl.textContent = pct + '%';
    }

    function setPlayerVolume(val) {
      const next = Math.min(1, Math.max(0, Number(val) || 0));
      playerVolume = next;
      if (next > 0) {
        lastNonZeroVolume = next;
        isPlayerMuted = false;
      } else {
        isPlayerMuted = true;
      }
      _syncAudioVolumeUI();
    }

    function toggleMute() {
      if (isPlayerMuted || playerVolume <= 0) {
        isPlayerMuted = false;
        playerVolume = lastNonZeroVolume > 0 ? lastNonZeroVolume : 1;
      } else {
        isPlayerMuted = true;
      }
      _syncAudioVolumeUI();
    }

    function showPlayerToast(msg) {
      const el = document.getElementById('player-toast');
      if (!el) return;
      el.textContent = msg;
      el.style.display = 'block';
      clearTimeout(el._t);
      el._t = setTimeout(() => { el.style.display = 'none'; }, 3200);
    }

    function _extractSlideTitle(meta, idx) {
      if (meta && meta.tocTitle && String(meta.tocTitle).trim()) {
        return String(meta.tocTitle).trim();
      }
      const html = (meta && meta.domHtml) || '';
      const tmp = document.createElement('div');
      tmp.innerHTML = html;
      const candidates = [];
      tmp.querySelectorAll('p, span').forEach(n => {
        const t = (n.textContent || '').replace(/\\s+/g, ' ').trim();
        if (t.length < 2 || t.length > 80) return;
        const fs = parseFloat((n.style && n.style.fontSize) || '') || 0;
        candidates.push({ t, fs });
      });
      if (candidates.length) {
        candidates.sort((a, b) => b.fs - a.fs);
        return candidates[0].t;
      }
      return `Slide ${idx + 1}`;
    }

    function renderTocDrawer() {
      const list = document.getElementById('toc-list');
      if (!list) return;
      list.innerHTML = '';
      let topicNum = 0;
      const depths = slideMeta.map(m => {
        const rawLvl = m ? m.tocLevel : 0;
        return (rawLvl === 'child') ? 1 : ((rawLvl === 'topic' || !rawLvl) ? 0 : Math.max(0, parseInt(rawLvl, 10) || 0));
      });
      slideMeta.forEach((m, idx) => {
        if (m && m.tocHidden) return;
        const btn = document.createElement('button');
        const depth = depths[idx];
        const visited = visitedSlidesSet.has(idx);
        const unlocked = visited || idx === currentSlide;
        btn.className = 'toc-item'
          + (depth > 0 ? ' is-child' : ' is-topic')
          + (visited ? ' visited' : '')
          + (idx === currentSlide ? ' active' : '')
          + (!unlocked ? ' locked' : '');
        const laneStep = 22;
        const baseX = 24;
        const graphW = depth === 0 ? 14 : (baseX + depth * laneStep - 10);
        const hasMoreInLane = (c) => {
          for (let j = idx + 1; j < depths.length; j++) {
            if (slideMeta[j] && slideMeta[j].tocHidden) continue;
            if (depths[j] <= c) return false;
            if (depths[j] === c + 1) return true;
          }
          return false;
        };
        let nextVisibleIdx = -1;
        for (let j = idx + 1; j < depths.length; j++) {
          if (!(slideMeta[j] && slideMeta[j].tocHidden)) { nextVisibleIdx = j; break; }
        }
        let graphHtml = '';
        if (depth === 0) {
          if (nextVisibleIdx >= 0 && depths[nextVisibleIdx] > 0) {
            graphHtml += `<span class="toc-thread-line from-parent" style="left:${baseX}px;"></span>`;
          }
        } else {
          for (let c = 0; c < depth; c++) {
            const x = baseX + c * laneStep;
            const continues = hasMoreInLane(c);
            if (c < depth - 1) {
              if (continues) {
                graphHtml += `<span class="toc-thread-line" style="left:${x}px;"></span>`;
              }
            } else {
              if (continues) {
                graphHtml += `<span class="toc-thread-line" style="left:${x}px;"></span>`;
              }
              graphHtml += `<span class="toc-thread-hook" style="left:${x}px;"></span>`;
            }
          }
          if (idx + 1 < depths.length && depths[idx + 1] > depth) {
            graphHtml += `<span class="toc-thread-line from-parent" style="left:${baseX + depth * laneStep}px;"></span>`;
          }
        }

        const title = _extractSlideTitle(m, idx);
        let prefix = '';
        if (depth === 0) {
          topicNum++;
          prefix = `${padNum(topicNum)} · `;
        }
        const badge = visited
          ? '<span class="toc-check">✓</span>'
          : (!unlocked ? '<span class="toc-lock" aria-label="Locked">&#128274;</span>' : '');
        btn.innerHTML = `<span class="toc-graph" style="width:${graphW}px;">${graphHtml}</span><span class="toc-item-title">${prefix}${title.replace(/</g, '&lt;')}</span>${badge}`;
        btn.onclick = () => {
          if (!unlocked) {
            showPlayerToast('View previous slides first');
            if (parsed && parsed.w && typeof parsed.w === "object" && typeof widgetResponses === "object") {
            widgetResponses = parsed.w;
          }
          return;
          }
          const navMode = (playerSettings && playerSettings.navMode) || 'strict';
          if (navMode === 'strict' && idx > currentSlide && !isSlideInteractionComplete(currentSlide)) {
            showPlayerToast('Complete the interactive items on this slide first');
            if (parsed && parsed.w && typeof parsed.w === "object" && typeof widgetResponses === "object") {
            widgetResponses = parsed.w;
          }
          return;
          }
          stopAutoPlay();
          goToSlide(idx, false);
        };
        list.appendChild(btn);
      });
    }

    function toggleTocDrawer() {
      const drawer = document.getElementById('toc-drawer');
      if (!drawer) return;
      drawer.classList.toggle('open');
      if (drawer.classList.contains('open')) renderTocDrawer();
      setTimeout(scaleDomStage, 20);
    }

    function updateNextButtonGate() {
      const nextBtn = document.getElementById('next-btn');
      if (!nextBtn) return;
      const meta = slideMeta[currentSlide];
      const linearLimit = meta ? linearLimitOf(meta) : 1;
      const st = getSlideInteractionStatus(currentSlide);
      const gated = st.gated && !st.complete && (currentStep >= linearLimit - 1);
      nextBtn.classList.toggle('is-gated', gated);
      nextBtn.setAttribute('aria-disabled', gated ? 'true' : 'false');
      nextBtn.setAttribute('data-tip', gated
        ? `Click all interactive items to continue (${st.done}/${st.required})`
        : 'Next Step / Slide');
      nextBtn.removeAttribute('title');
      const lockPill = document.getElementById('lock-hint-pill');
      if (lockPill) {
        if (gated) {
          lockPill.textContent = `Click all items (${st.done}/${st.required})`;
          lockPill.classList.add('visible');
        } else {
          lockPill.textContent = '';
          lockPill.classList.remove('visible');
        }
      }
    }

    let slideProgressRaf = null;
    let slideProgressStartMs = 0;
    let slideProgressBasePct = 0;

    function _getSlideDurationMs(meta) {
      if (meta && meta.studioDurationSec && meta.studioDurationSec > 0) {
        return Math.round(meta.studioDurationSec * 1000);
      }
      return 3000;
    }

    function _setSlideProgressPct(pct) {
      const fill = document.getElementById('module-progress-fill');
      const clamped = Math.min(100, Math.max(0, pct));
      if (fill) fill.style.width = clamped.toFixed(1) + '%';
    }

    let slideProgressToken = 0;

    function stopSlideProgressLoop() {
      slideProgressToken++;
      if (slideProgressRaf) {
        cancelAnimationFrame(slideProgressRaf);
        slideProgressRaf = null;
      }
      const fill = document.getElementById('module-progress-fill');
      if (fill && fill.style.width) {
        const cur = parseFloat(fill.style.width);
        if (!isNaN(cur)) slideProgressBasePct = cur;
      }
    }

    function startSlideProgressLoop(resetToZero = false) {
      stopSlideProgressLoop();
      const token = slideProgressToken;
      const meta = slideMeta[currentSlide];
      const durMs = _getSlideDurationMs(meta);
      if (resetToZero) slideProgressBasePct = 0;
      slideProgressStartMs = performance.now();
      const tick = () => {
        if (token !== slideProgressToken) {
          slideProgressRaf = null;
          if (parsed && parsed.w && typeof parsed.w === "object" && typeof widgetResponses === "object") {
            widgetResponses = parsed.w;
          }
          return;
        }
        const elapsedMs = (performance.now() - slideProgressStartMs) * (typeof playbackSpeed === 'number' ? playbackSpeed : 1);
        const pct = Math.min(100, slideProgressBasePct + (elapsedMs / durMs) * 100);
        _setSlideProgressPct(pct);
        if (pct < 100 && token === slideProgressToken) {
          slideProgressRaf = requestAnimationFrame(tick);
        } else {
          slideProgressRaf = null;
        }
      };
      slideProgressRaf = requestAnimationFrame(tick);
    }

    function updateModuleProgressBar(resetToZero = false) {
      if (resetToZero) {
        slideProgressBasePct = 0;
        _setSlideProgressPct(0);
        return;
      }
      const meta = slideMeta[currentSlide];
      const stepsCount = Math.max(1, linearLimitOf(meta));
      if (currentStep >= stepsCount - 1) {
        slideProgressBasePct = 100;
        _setSlideProgressPct(100);
        return;
      }
      const stTimes = meta && Array.isArray(meta.stepTimes) && meta.stepTimes.length >= stepsCount ? meta.stepTimes : null;
      const durSec = _getSlideDurationMs(meta) / 1000;
      const pct = stTimes && durSec > 0
        ? Math.min(100, (Number(stTimes[Math.min(currentStep, stTimes.length - 1)] || 0) / durSec) * 100)
        : (stepsCount > 1 ? Math.min(100, (currentStep / (stepsCount - 1)) * 100) : 0);
      slideProgressBasePct = pct;
      _setSlideProgressPct(pct);
    }

    function seekSlideToPct(pct) {
      const clamped = Math.min(100, Math.max(0, pct));
      slideProgressBasePct = clamped;
      _setSlideProgressPct(clamped);
      const meta = slideMeta[currentSlide];
      if (!meta) return;

      if (meta.hasVideo) {
        const v = document.getElementById('slide-interactive-video');
        if (v && isFinite(v.duration) && v.duration > 0) {
          try { v.currentTime = (clamped / 100) * v.duration; } catch (e) {}
        }
      }

      const stepsCount = Math.max(1, linearLimitOf(meta));
      const durSec = _getSlideDurationMs(meta) / 1000;
      const targetSec = (clamped / 100) * durSec;
      const stTimes = Array.isArray(meta.stepTimes) && meta.stepTimes.length >= stepsCount ? meta.stepTimes : null;
      let targetStep = 0;
      if (clamped >= 99.5) {
        targetStep = stepsCount - 1;
      } else if (stTimes) {
        for (let i = 0; i < stepsCount; i++) {
          if (Number(stTimes[i] || 0) <= targetSec + 0.02) targetStep = i;
        }
      } else if (stepsCount > 1) {
        targetStep = Math.min(stepsCount - 1, Math.floor((clamped / 100) * stepsCount));
      }
      if (targetStep !== currentStep) {
        currentStep = targetStep;
        renderCurrentStep(false);
      }
      updateNextButtonGate();
    }

    function syncSlideAudioAtSec(slideIdx, targetSec, shouldPlay) {
      stopNonLoopedAudio();
      const meta = slideMeta[slideIdx];
      if (!meta || !Array.isArray(meta.audioCues) || !meta.audioCues.length) return;
      const stepsCount = Math.max(1, linearLimitOf(meta));
      const stTimes = Array.isArray(meta.stepTimes) && meta.stepTimes.length >= stepsCount ? meta.stepTimes : null;
      meta.audioCues.forEach(cue => {
        if (cue.triggerStep !== null && cue.triggerStep !== undefined) return;
        const stIdx = Math.max(0, Number(cue.step) || 0);
        const stepStartSec = stTimes ? (Number(stTimes[Math.min(stIdx, stTimes.length - 1)]) || 0) : 0;
        const cueStartSec = stepStartSec + Math.max(0, Number(cue.delayMs) || 0) / 1000;
        const cropSec = Number(cue.durationSec);
        const trimIn = Math.max(0, Number(cue.trimStartSec) || 0);
        if (targetSec < cueStartSec - 0.02) return;
        const elapsedInCue = Math.max(0, targetSec - cueStartSec);
        if (!cue.loop && cropSec > 0 && elapsedInCue >= cropSec - 0.05) return;
        if (cue.acrossSlides && activeAudioPlayers.some(e => e.audioKey === cue.audioKey && !e.audio.ended)) return;
        const src = audioData[cue.audioKey];
        if (!src) return;
        try {
          const a = new Audio(src);
          a.loop = false;
          a.muted = isPlayerMuted;
          a.playbackRate = playbackSpeed;
          const baseVol = Math.min(1, Math.max(0, cue.volume !== undefined ? Number(cue.volume) : 1));
          a.volume = Math.min(1, Math.max(0, baseVol * playerVolume));
          const seekTarget = trimIn + elapsedInCue;
          a.addEventListener('loadedmetadata', () => {
            try {
              const d = Number.isFinite(a.duration) && a.duration > 0 ? a.duration : 0;
              if (cue.loop && d > 0) a.currentTime = trimIn + (elapsedInCue % Math.max(0.1, d - trimIn));
              else if (!d || seekTarget < d) a.currentTime = seekTarget;
              else stopNow();
            } catch (_) {}
          }, { once: true });
          const stepStartSec2 = stTimes ? (Number(stTimes[Math.min(stIdx, stTimes.length - 1)]) || 0) : 0;
          const cueEndGlobalSec = (cropSec > 0)
            ? (_slideGlobalStartSec(slideIdx) + stepStartSec2 + (Math.max(0, Number(cue.delayMs) || 0) / 1000) + cropSec)
            : Infinity;
          const entry = {
            audio: a,
            baseVolume: baseVol,
            audioKey: cue.audioKey,
            acrossSlides: !!cue.acrossSlides,
            startSlide: slideIdx,
            endSlide: (cue.endSlide !== undefined && cue.endSlide !== null) ? Number(cue.endSlide) : null,
            cueEndGlobalSec,
            stopTimer: null,
            pausedByUser: !shouldPlay,
          };
          const stopNow = () => {
            if (entry.stopTimer) { clearTimeout(entry.stopTimer); entry.stopTimer = null; }
            try { a.pause(); a.currentTime = 0; } catch (e) {}
            const idx = activeAudioPlayers.indexOf(entry);
            if (idx >= 0) activeAudioPlayers.splice(idx, 1);
          };
          a.addEventListener('ended', stopNow);
          if (cropSec > 0 && !(cue.loop && cue.acrossSlides)) {
            a.addEventListener('timeupdate', () => { if (a.currentTime >= (trimIn + cropSec)) stopNow(); });
          }
          activeAudioPlayers.push(entry);
          if (shouldPlay) {
            const pr = a.play();
            if (pr && pr.catch) pr.catch(() => { _unlockBlockedAudio(); });
          }
        } catch (e) {}
      });
    }

    function initProgressBarScrubber() {
      const bar = document.getElementById('module-progress-bar');
      if (!bar || bar.dataset.scrubBound) return;
      bar.dataset.scrubBound = '1';
      let dragging = false;
      let wasPlaying = false;
      const pctFromEvent = (ev) => {
        const rect = bar.getBoundingClientRect();
        if (!rect.width) return 0;
        const clientX = (ev.touches && ev.touches[0]) ? ev.touches[0].clientX : ev.clientX;
        return Math.min(100, Math.max(0, ((clientX - rect.left) / rect.width) * 100));
      };
      bar.addEventListener('pointerdown', (ev) => {
        if (ev.button !== 0 && ev.pointerType === 'mouse') return;
        ev.preventDefault();
        dragging = true;
        wasPlaying = isAutoPlaying;
        if (isAutoPlaying) {
          stopAutoPlay();
          pauseActiveAudio();
        } else {
          stopSlideProgressLoop();
        }
        bar.classList.add('scrubbing');
        if (bar.setPointerCapture) {
          try { bar.setPointerCapture(ev.pointerId); } catch (e) {}
        }
        seekSlideToPct(pctFromEvent(ev));
      });
      bar.addEventListener('pointermove', (ev) => {
        if (!dragging) return;
        seekSlideToPct(pctFromEvent(ev));
      });
      const finishScrub = (ev) => {
        if (!dragging) return;
        dragging = false;
        bar.classList.remove('scrubbing');
        const finalPct = pctFromEvent(ev);
        seekSlideToPct(finalPct);
        const meta = slideMeta[currentSlide];
        const durSec = _getSlideDurationMs(meta) / 1000;
        const targetSec = (finalPct / 100) * durSec;
        if (finalPct < 99.5) {
          syncSlideAudioAtSec(currentSlide, targetSec, wasPlaying);
        } else {
          stopNonLoopedAudio();
        }
        if (wasPlaying && finalPct < 99.5) {
          startContinuousAutoplay();
        }
      };
      bar.addEventListener('pointerup', finishScrub);
      bar.addEventListener('pointercancel', finishScrub);
    }

    function scheduleSlideAdvance() {
      cancelSlideAdvance();
      // Standard SCORM behavior: auto-play within each slide, then stop at the end of the slide.
    }

    let _resumePromptOpen = false;

    /* Stop continuous autoplay and reset play/pause button to ▶ */
    function stopAutoPlay() {
      stopSlideProgressLoop();
      if (playInterval) { clearTimeout(playInterval); playInterval = null; }
      if (!isAutoPlaying) return;
      isAutoPlaying = false;
      const playIcon  = document.getElementById('play-icon');
      const pauseIcon = document.getElementById('pause-icon');
      if (playIcon)  playIcon.style.display  = 'block';
      if (pauseIcon) pauseIcon.style.display = 'none';
    }

    function togglePlayPause() {
      const meta = slideMeta[currentSlide];
      if (meta && meta.hasVideo) {
        const v = document.getElementById('slide-interactive-video');
        if (v) {
          if (v.paused) { v.play(); resumePausedAudio(); }
          else { v.pause(); pauseActiveAudio(); }
        }
        return;
      }

      if (isAutoPlaying) {
        stopAutoPlay();
        pauseActiveAudio();
      } else if (meta && currentStep >= linearLimitOf(meta) - 1 && slideProgressBasePct >= 99.5) {
        replayCurrentSlide();
      } else {
        startContinuousAutoplay();
      }
    }

    function startContinuousAutoplay() {
      if (_resumePromptOpen) return;
      const meta = slideMeta[currentSlide];
      clearAutoStepTimer();
      isAutoPlaying = true;
      resumePausedAudio();
      const playIcon  = document.getElementById('play-icon');
      const pauseIcon = document.getElementById('pause-icon');
      if (playIcon)  playIcon.style.display  = 'none';
      if (pauseIcon) pauseIcon.style.display = 'block';
      if (!slideProgressRaf) startSlideProgressLoop(currentStep === 0 && slideProgressBasePct < 0.5);
      playNextContinuousStep();
    }

    function playNextContinuousStep() {
      if (!isAutoPlaying) return;
      const meta = slideMeta[currentSlide];
      const stepsCount = Math.max(1, linearLimitOf(meta));
      const slideTotalMs = (meta.studioDurationSec && meta.studioDurationSec > 0)
        ? Math.round(meta.studioDurationSec * 1000)
        : 3000;
      const stTimes = Array.isArray(meta.stepTimes) && meta.stepTimes.length >= stepsCount ? meta.stepTimes : null;
      if (currentStep < stepsCount - 1) {
        const nextStepIdx = currentStep + 1;
        const trigger = (meta.stepTriggers && meta.stepTriggers[nextStepIdx]) || 'auto';
        const defaultStepMs = trigger === 'auto' ? ((meta.stepIntervals && meta.stepIntervals[nextStepIdx]) || 650) : 2200;
        const curElapsedSec = (slideProgressBasePct / 100) * (slideTotalMs / 1000);
        const rawInterval = stTimes
          ? Math.max(100, Math.round((Number(stTimes[nextStepIdx]) - Math.max(Number(stTimes[currentStep]), curElapsedSec)) * 1000))
          : ((meta.studioDurationSec && meta.studioDurationSec > 0) ? Math.max(400, Math.round(slideTotalMs / stepsCount)) : defaultStepMs);
        const speed = (typeof playbackSpeed === 'number' && playbackSpeed > 0) ? playbackSpeed : 1;
        const interval = Math.max(80, Math.round(rawInterval / speed));
        playInterval = setTimeout(() => {
          if (!isAutoPlaying) return;
          currentStep = nextStepIdx;
          renderCurrentStep();
          playNextContinuousStep();
        }, interval);
      } else {
        const fill = document.getElementById('module-progress-fill');
        const curPct = (fill && fill.style.width) ? (parseFloat(fill.style.width) || 0) : 0;
        const speed = (typeof playbackSpeed === 'number' && playbackSpeed > 0) ? playbackSpeed : 1;
        const remainingMs = Math.max(0, Math.round(((100 - curPct) / 100) * slideTotalMs / speed));
        if (remainingMs > 60) {
          playInterval = setTimeout(() => {
            if (!isAutoPlaying) return;
            _setSlideProgressPct(100);
            stopAutoPlay();
            stopNonLoopedAudio(true);
            updateNextButtonGate();
          }, remainingMs);
        } else {
          _setSlideProgressPct(100);
          stopAutoPlay();
          stopNonLoopedAudio(true);
          updateNextButtonGate();
        }
        return;
      }
    }

    function manualNext() { nextSlideDirect(); }
    function manualPrev() { prevSlideDirect(); }

    function getAssetUrl(val) {
      if (!val) return '';
      if (val.startsWith('data:') || val.startsWith('http://') || val.startsWith('https://') || val.startsWith('blob:') || val.startsWith('slides/') || val.startsWith('media/')) {
        return val;
      }
      return 'data:image/png;base64,' + val;
    }

    function base64ToBlob(base64, mimeType = 'video/mp4') {
      if (!base64) return null;
      let clean = base64;
      const commaIdx = clean.indexOf(',');
      if (commaIdx !== -1) clean = clean.substring(commaIdx + 1);
      clean = clean.replace(/\\s/g, '');

      try {
        const byteCharacters = atob(clean);
        const sliceSize = 1024 * 512;
        const byteArrays = [];
        for (let offset = 0; offset < byteCharacters.length; offset += sliceSize) {
          const slice = byteCharacters.slice(offset, offset + sliceSize);
          const byteNumbers = new Uint8Array(slice.length);
          for (let i = 0; i < slice.length; i++) {
            byteNumbers[i] = slice.charCodeAt(i);
          }
          byteArrays.push(byteNumbers);
        }
        return new Blob(byteArrays, { type: mimeType });
      } catch (err) {
        console.error("base64ToBlob failed:", err);
        return null;
      }
    }

    function initVideoBlobUrls() {
      for (const key in videoData) {
        if (videoData[key]) {
          const val = videoData[key];
          const isUrl = val.startsWith('http://') || val.startsWith('https://') || 
                        val.startsWith('blob:') || val.startsWith('data:') ||
                        val.startsWith('media/') || val.startsWith('./media/') || 
                        val.endsWith('.mp4') || val.endsWith('.webm') || val.endsWith('.mov');
          if (isUrl) {
            videoUrls[key] = val;
          } else {
            try {
              const blob = base64ToBlob(val, 'video/mp4');
              if (blob) {
                videoUrls[key] = URL.createObjectURL(blob);
              } else {
                videoUrls[key] = 'data:video/mp4;base64,' + val.replace(/\\s/g, '');
              }
            } catch (e) {
              console.error("Failed to create blob for video:", key, e);
              videoUrls[key] = 'data:video/mp4;base64,' + val.replace(/\\s/g, '');
            }
          }
        }
      }
    }

    function getVideoUrl(key) {
      if (!key) return '';
      if (videoUrls[key]) return videoUrls[key];
      const val = videoData[key];
      if (!val) return getAssetUrl(`media/${key}.mp4`);
      const isUrl = val.startsWith('http://') || val.startsWith('https://') || 
                    val.startsWith('blob:') || val.startsWith('data:') ||
                    val.startsWith('media/') || val.startsWith('./media/') || 
                    val.endsWith('.mp4') || val.endsWith('.webm') || val.endsWith('.mov');
      if (isUrl) return val;
      try {
        const blob = base64ToBlob(val, 'video/mp4');
        if (blob) {
          videoUrls[key] = URL.createObjectURL(blob);
          return videoUrls[key];
        }
      } catch (e) {}
      return 'data:video/mp4;base64,' + val.replace(/\\s/g, '');
    }

    function padNum(n) {
      return n < 10 ? '0' + n : n;
    }

    function goToSlide(index, startAtLastStep = false, skipAutoplay = false) {
      if (index < 0 || index >= totalSlides) return;
      stopAutoPlay();
      clearAutoStepTimer();
      stopAllAudio(index);
      if (typeof currentSlide === 'number' && currentSlide >= 0) {
        slideRevealedHistory[currentSlide] = revealed.slice();
      }
      
      const activeSlideVideo = document.getElementById('slide-interactive-video');
      if (activeSlideVideo) activeSlideVideo.pause();

      currentSlide = index;
      visitedSlidesSet.add(index);
      const meta = slideMeta[currentSlide];
      const linearLimit = meta.linearStepsCount || meta.stepsCount;
      currentStep = startAtLastStep ? (linearLimit - 1) : 0;

      slideIndicator.textContent = `${padNum(currentSlide + 1)} / ${padNum(totalSlides)}`;
      const titleEl = document.getElementById('slide-title-bar');
      if (titleEl) {
        const rawT = (meta && meta.title) ? meta.title.trim() : '';
        titleEl.textContent = (rawT && !/^Slide\\s+\\d+$/i.test(rawT)) ? rawT : '';
      }
      const playPauseBtn = document.getElementById('play-pause-btn');
      if (playPauseBtn) {
        playPauseBtn.style.display = 'flex';
      }
      stopSlideProgressLoop();
      updateModuleProgressBar(!startAtLastStep);
      const drawerEl = document.getElementById('toc-drawer');
      if (drawerEl && drawerEl.classList.contains('open')) renderTocDrawer();

      if (!skipAutoplay && typeof reportScormProgress === 'function') {
        reportScormProgress(currentSlide, totalSlides);
      }

      preloadAroundSlide(currentSlide);
      cancelSlideAdvance();
      revealed = (slideRevealedHistory[currentSlide] || []).slice();
      renderOverlays(false);
      renderCurrentStep(false);

      if (skipAutoplay) {
        stopAllAudio();
      } else if (!startAtLastStep) {
        startContinuousAutoplay();
      } else {
        _setSlideProgressPct(100);
      }
    }

    /* Builds the <video> for a slide. No poster is used: the exported slide image
       only contains PowerPoint's (often black) placeholder, so a real frame from the
       video is shown as the preview instead, and playback still starts from 0. */
    function createSlideVideo(meta, slideIndex) {
      const vLeft = (meta.left !== undefined) ? meta.left : 0;
      const vTop = (meta.top !== undefined) ? meta.top : 0;
      const vWidth = (meta.width !== undefined && meta.width > 0) ? meta.width : 100;
      const vHeight = (meta.height !== undefined && meta.height > 0) ? meta.height : 100;

      const v = document.createElement('video');
      v.id = 'slide-interactive-video';
      v.dataset.slide = String(slideIndex);
      v.controls = true;
      v.playsInline = true;
      v.setAttribute('playsinline', '');
      v.preload = 'auto';
      v.muted = isPlayerMuted;
      v.volume = playerVolume;
      v.playbackRate = playbackSpeed;
      v.style.cssText = `position: absolute; left: ${vLeft}%; top: ${vTop}%; width: ${vWidth}%; height: ${vHeight}%; object-fit: contain; background: #000; z-index: 20; pointer-events: auto;`;

      let previewState = 0; // 0 = none, 1 = seeking to preview frame, 2 = preview frame shown
      let hasStarted = false;
      const showPreviewFrame = () => {
        if (hasStarted || previewState !== 0 || !v.paused || v.currentTime !== 0) return;
        if (!isFinite(v.duration) || v.duration <= 1) return;
        previewState = 1;
        v.currentTime = Math.min(2, v.duration * 0.1);
      };
      // Retried on canplay/canplaythrough: servers without HTTP range support (some
      // LMSs) cannot seek until that part of the file has been downloaded.
      ['loadedmetadata', 'canplay', 'canplaythrough'].forEach(evt => v.addEventListener(evt, showPreviewFrame));
      v.addEventListener('seeked', () => { if (previewState === 1) previewState = (v.currentTime > 0) ? 2 : 0; });
      v.addEventListener('seeking', () => { if (previewState === 2) previewState = 0; });
      v.addEventListener('play', () => {
        hasStarted = true;
        if (previewState !== 0) { previewState = 0; v.currentTime = 0; }
      });
      v.addEventListener('error', () => {
        console.error('Slide video failed to load:', meta.videoKey, v.error);
      });

      v.src = getVideoUrl(meta.videoKey);
      return v;
    }

    let mountedDomSlide = -1;

    function scaleDomStage() {
      const stage = document.getElementById('slide-dom-stage');
      const container = document.getElementById('interactive-slide-container');
      const vp = container ? container.parentElement : null;
      if (!stage || !container || !vp) return;
      const meta = slideMeta[currentSlide];
      const sw = (meta && meta.slideWidth) ? meta.slideWidth : 1280;
      const sh = (meta && meta.slideHeight) ? meta.slideHeight : 720;
      const availW = Math.max(100, vp.clientWidth - 20);
      const availH = Math.max(100, vp.clientHeight - 20);
      const scale = Math.min(availW / sw, availH / sh);
      container.style.width = Math.round(sw * scale) + 'px';
      container.style.height = Math.round(sh * scale) + 'px';
      stage.style.width = sw + 'px';
      stage.style.height = sh + 'px';
      stage.style.left = '0px';
      stage.style.top = '0px';
      stage.style.transform = `scale(${scale})`;
    }
    window.addEventListener('resize', scaleDomStage);

    const PRESET_KEYFRAME_MAP = {
      'appear': '', 'disappear': '',
      'fade': 'pptFadeIn', 'fade-out': 'pptFadeOut',
      'pulse': 'pptPulse',
    };
    const EMPH_KEYFRAMES = new Set(['pptPulse']);

    function evalSmilExpr(raw, elX, elY, elW, elH, tNorm = 0) {
      if (typeof raw === 'number') return raw;
      if (typeof raw !== 'string') return NaN;
      const expr = raw
        .replace(/#ppt_x/g, String(elX))
        .replace(/#ppt_y/g, String(elY))
        .replace(/#ppt_w/g, String(elW))
        .replace(/#ppt_h/g, String(elH))
        .replace(/\\$/g, String(tNorm))
        .replace(/\\bpi\\b/g, 'Math.PI')
        .replace(/\\b(sin|cos|abs|sqrt)\\b/g, 'Math.$1');
      if (!/^[\\d\\s+\\-*/().eEMathPIsincobqrt]+$/.test(expr)) return NaN;
      try { return Number(Function('"use strict";return (' + expr + ')')()); }
      catch (_) { return NaN; }
    }

    function smilEase(op) {
      if (op.calc === 'discrete') return 'steps(1, end)';
      if (op.bounceEnd > 0) return 'cubic-bezier(0.34, 1.56, 0.64, 1)';
      const a = Number(op.accel) || 0;
      const d = Number(op.decel) || 0;
      if (a > 0 || d > 0) return `cubic-bezier(${(a * 0.85).toFixed(2)}, 0, ${(1 - d * 0.85).toFixed(2)}, 1)`;
      return 'cubic-bezier(0.22, 1, 0.36, 1)';
    }

    function splitIterTokens(el, iterType) {
      if (!el) return [];
      if (el.dataset.iterSplit === iterType) return Array.from(el.querySelectorAll('.ppt-iter-tok'));
      const walk = document.createTreeWalker(el, NodeFilter.SHOW_TEXT, null);
      const nodes = [];
      let n;
      while ((n = walk.nextNode())) {
        if (n.nodeValue && n.nodeValue.trim().length > 0 && !n.parentElement.closest('svg')) nodes.push(n);
      }
      nodes.forEach(tn => {
        const parts = iterType === 'lt' ? Array.from(tn.nodeValue) : tn.nodeValue.split(/(\\s+)/);
        const frag = document.createDocumentFragment();
        parts.forEach(pt => {
          if (!pt) return;
          if (/^\\s+$/.test(pt)) {
            frag.appendChild(document.createTextNode(pt));
          } else {
            const sp = document.createElement('span');
            sp.className = 'ppt-iter-tok';
            sp.style.display = 'inline-block';
            sp.textContent = pt;
            frag.appendChild(sp);
          }
        });
        tn.parentNode.replaceChild(frag, tn);
      });
      el.dataset.iterSplit = iterType;
      return Array.from(el.querySelectorAll('.ppt-iter-tok'));
    }

    function runSmilOps(el, ops, fallbackDur, sw, sh, extraDelay = 0) {
      if (!el || !el.animate || !Array.isArray(ops) || !ops.length) return false;
      let ran = false;
      ops.forEach(op => {
        const dur = Math.max(120, Number(op.dur) || fallbackDur || 400);
        const delay = Math.max(0, (Number(op.delay) || 0) + (extraDelay || 0));
        const ease = smilEase(op);
        const timing = { duration: dur, delay, easing: ease, fill: 'both' };
        if (op.op === 'effect') {
          const flt = String(op.filter || 'fade').toLowerCase();
          const isOut = (op.dir === 'out');
          let kfs = null;
          if (flt.startsWith('wipe(')) {
            const d = flt.slice(5, -1);
            const map = { right: 'inset(0 100% 0 0)', left: 'inset(0 0 0 100%)', up: 'inset(100% 0 0 0)', down: 'inset(0 0 100% 0)' };
            const edge = map[d] || 'inset(0 100% 0 0)';
            kfs = isOut
              ? [{ opacity: 1, clipPath: 'inset(0 0 0 0)' }, { opacity: 0, clipPath: edge }]
              : [{ opacity: 0, clipPath: edge }, { opacity: 1, clipPath: 'inset(0 0 0 0)' }];
          } else if (flt.startsWith('barn(') || flt.startsWith('split(')) {
            const isH = flt.includes('horizontal');
            const mid = isH ? 'inset(50% 0 50% 0)' : 'inset(0 50% 0 50%)';
            kfs = isOut
              ? [{ opacity: 1, clipPath: 'inset(0 0 0 0)' }, { opacity: 0, clipPath: mid }]
              : [{ opacity: 0, clipPath: mid }, { opacity: 1, clipPath: 'inset(0 0 0 0)' }];
          } else if (flt.startsWith('box(')) {
            kfs = isOut
              ? [{ opacity: 1, clipPath: 'inset(0 0 0 0)' }, { opacity: 0, clipPath: 'inset(50% 50% 50% 50%)' }]
              : [{ opacity: 0, clipPath: 'inset(50% 50% 50% 50%)' }, { opacity: 1, clipPath: 'inset(0 0 0 0)' }];
          } else if (flt.startsWith('circle(')) {
            kfs = isOut
              ? [{ opacity: 1, clipPath: 'circle(75% at 50% 50%)' }, { opacity: 0, clipPath: 'circle(0% at 50% 50%)' }]
              : [{ opacity: 0, clipPath: 'circle(0% at 50% 50%)' }, { opacity: 1, clipPath: 'circle(75% at 50% 50%)' }];
          } else if (flt.startsWith('plus(')) {
            const c0 = 'polygon(45% 0, 55% 0, 55% 45%, 100% 45%, 100% 55%, 55% 55%, 55% 100%, 45% 100%, 45% 55%, 0 55%, 0 45%, 45% 45%)';
            const c1 = 'polygon(0 0, 100% 0, 100% 0, 100% 0, 100% 100%, 100% 100%, 100% 100%, 0 100%, 0 100%, 0 100%, 0 0, 0 0)';
            kfs = isOut ? [{ opacity: 1, clipPath: c1 }, { opacity: 0, clipPath: c0 }] : [{ opacity: 0, clipPath: c0 }, { opacity: 1, clipPath: c1 }];
          } else if (flt.startsWith('blinds(') || flt.startsWith('randombar(')) {
            const isV = flt.includes('vertical');
            const dir = isV ? 'to right' : 'to bottom';
            el.style.webkitMaskImage = el.style.maskImage = `repeating-linear-gradient(${dir}, #000 0% var(--ppt-p), transparent var(--ppt-p) 10%)`;
            const anim = el.animate([{ '--ppt-p': isOut ? '10%' : '0%' }, { '--ppt-p': isOut ? '0%' : '10%' }], timing);
            anim.finished.then(() => { el.style.webkitMaskImage = el.style.maskImage = ''; }, () => {});
            ran = true;
            if (parsed && parsed.w && typeof parsed.w === "object" && typeof widgetResponses === "object") {
            widgetResponses = parsed.w;
          }
          return;
          } else if (flt.startsWith('wheel(') || flt.startsWith('wedge')) {
            const spMatch = flt.match(/wheel\\((\\d+)\\)/);
            const spokes = spMatch ? Math.max(1, Math.min(8, Number(spMatch[1]))) : 1;
            const step = (100 / spokes).toFixed(3);
            el.style.webkitMaskImage = el.style.maskImage = `repeating-conic-gradient(#000 0% var(--ppt-p), transparent var(--ppt-p) ${step}%)`;
            const anim = el.animate([{ '--ppt-p': isOut ? `${step}%` : '0%' }, { '--ppt-p': isOut ? '0%' : `${step}%` }], { ...timing, easing: 'linear' });
            anim.finished.then(() => { el.style.webkitMaskImage = el.style.maskImage = ''; }, () => {});
            ran = true;
            if (parsed && parsed.w && typeof parsed.w === "object" && typeof widgetResponses === "object") {
            widgetResponses = parsed.w;
          }
          return;
          } else if (flt.startsWith('strips(')) {
            const ang = flt.includes('upleft') ? '315deg' : flt.includes('upright') ? '45deg' : flt.includes('downright') ? '135deg' : '225deg';
            el.style.webkitMaskImage = el.style.maskImage = `linear-gradient(${ang}, #000 var(--ppt-p), transparent calc(var(--ppt-p) + 4%))`;
            const anim = el.animate([{ '--ppt-p': isOut ? '100%' : '-4%' }, { '--ppt-p': isOut ? '-4%' : '100%' }], timing);
            anim.finished.then(() => { el.style.webkitMaskImage = el.style.maskImage = ''; }, () => {});
            ran = true;
            if (parsed && parsed.w && typeof parsed.w === "object" && typeof widgetResponses === "object") {
            widgetResponses = parsed.w;
          }
          return;
          } else if (flt.startsWith('checkerboard(')) {
            el.style.webkitMaskImage = el.style.maskImage = 'linear-gradient(90deg, #000 var(--ppt-p), transparent var(--ppt-p))';
            el.style.webkitMaskSize = el.style.maskSize = '48px 48px';
            const anim = el.animate([{ '--ppt-p': isOut ? '100%' : '0%' }, { '--ppt-p': isOut ? '0%' : '100%' }], timing);
            anim.finished.then(() => { el.style.webkitMaskImage = el.style.maskImage = ''; el.style.webkitMaskSize = el.style.maskSize = ''; }, () => {});
            ran = true;
            if (parsed && parsed.w && typeof parsed.w === "object" && typeof widgetResponses === "object") {
            widgetResponses = parsed.w;
          }
          return;
          } else if (flt.startsWith('diamond(')) {
            const pt = 'polygon(50% 50%, 50% 50%, 50% 50%, 50% 50%)';
            const full = 'polygon(50% -50%, 150% 50%, 50% 150%, -50% 50%)';
            kfs = isOut ? [{ opacity: 1, clipPath: full }, { opacity: 0, clipPath: pt }] : [{ opacity: 0, clipPath: pt }, { opacity: 1, clipPath: full }];
          } else if (flt.startsWith('dissolve')) {
            kfs = isOut
              ? [{ opacity: 1, filter: 'blur(0px)' }, { opacity: 0, filter: 'blur(6px)' }]
              : [{ opacity: 0, filter: 'blur(6px)' }, { opacity: 1, filter: 'blur(0px)' }];
          } else {
            kfs = isOut ? [{ opacity: 1 }, { opacity: 0 }] : [{ opacity: 0 }, { opacity: 1 }];
          }
          el.animate(kfs, timing);
          ran = true;
        } else if (op.op === 'scale') {
          const f = op.from || [1, 1];
          const t = op.to || (op.by ? [f[0] * op.by[0], f[1] * op.by[1]] : [1, 1]);
          el.animate([{ transform: `scale(${f[0]}, ${f[1]})` }, { transform: `scale(${t[0]}, ${t[1]})` }], { ...timing, composite: 'add' });
          ran = true;
        } else if (op.op === 'rot') {
          const f = op.from ?? 0;
          const t = op.to ?? (f + (op.by ?? 360));
          el.animate([{ transform: `rotate(${f}deg)` }, { transform: `rotate(${t}deg)` }], { ...timing, composite: 'add' });
          ran = true;
        } else if (op.op === 'motion' && Array.isArray(op.pts) && op.pts.length >= 2) {
          const kfs = op.pts.map(p => ({ transform: `translate(${(p[0] * sw).toFixed(1)}px, ${(p[1] * sh).toFixed(1)}px)` }));
          el.animate(kfs, { ...timing, composite: 'add' });
          ran = true;
        } else if (op.op === 'clr') {
          const prop = (op.attr === 'style.color' || op.attr === 'ppt_c') ? 'color' : (op.attr === 'stroke.color' ? 'borderColor' : 'backgroundColor');
          const cs = getComputedStyle(el);
          const fc = op.from || cs[prop] || 'inherit';
          const tc = op.to || cs[prop] || 'inherit';
          el.animate([{ [prop]: fc }, { [prop]: tc }], timing);
          ran = true;
        } else if (op.op === 'anim') {
          const attr = op.attr;
          const elW = (parseFloat(el.style.width) || el.offsetWidth || 1) / sw;
          const elH = (parseFloat(el.style.height) || el.offsetHeight || 1) / sh;
          const elX = (parseFloat(el.style.left) || el.offsetLeft || 0) / sw + elW / 2;
          const elY = (parseFloat(el.style.top) || el.offsetTop || 0) / sh + elH / 2;
          let rawKfs = op.kfs;
          if (!rawKfs || !rawKfs.length) {
            if (op.from !== undefined && op.to !== undefined) rawKfs = [{ t: 0, v: op.from }, { t: 1, v: op.to }];
            else if (op.by !== undefined) {
              const bv = evalSmilExpr(op.by, elX, elY, elW, elH);
              const base = (attr === 'ppt_x') ? elX : (attr === 'ppt_y') ? elY : (attr === 'ppt_w') ? elW : (attr === 'ppt_h') ? elH : 0;
              if (isFinite(bv)) rawKfs = [{ t: 0, v: base }, { t: 1, v: base + bv }];
            }
          }
          if (rawKfs && rawKfs.length) {
            const kfs = rawKfs.map(kf => {
              const val = evalSmilExpr(kf.v, elX, elY, elW, elH, kf.t || 0);
              if (!isFinite(val)) return null;
              const obj = { offset: kf.t };
              if (attr === 'ppt_x') obj.transform = `translateX(${((val - elX) * sw).toFixed(1)}px)`;
              else if (attr === 'ppt_y') obj.transform = `translateY(${((val - elY) * sh).toFixed(1)}px)`;
              else if (attr === 'ppt_w') obj.transform = `scaleX(${Math.max(0.01, val / Math.max(0.001, elW)).toFixed(4)})`;
              else if (attr === 'ppt_h') obj.transform = `scaleY(${Math.max(0.01, val / Math.max(0.001, elH)).toFixed(4)})`;
              else if (attr === 'style.opacity') obj.opacity = Math.max(0, Math.min(1, val));
              else if (attr === 'style.rotation' || attr === 'r' || attr === 'ppt_r') obj.transform = `rotate(${val}deg)`;
              else if (attr === 'xshear') obj.transform = `skewX(${val}deg)`;
              else if (attr === 'yshear') obj.transform = `skewY(${val}deg)`;
              else if (attr === 'style.fontSize') obj.fontSize = val < 5 ? `${(val * 100).toFixed(1)}%` : `${val}px`;
              return Object.keys(obj).length > 1 ? obj : null;
            }).filter(Boolean);
            if (kfs.length >= 2) {
              const useAdd = (attr !== 'style.opacity' && attr !== 'style.fontSize');
              el.animate(kfs, useAdd ? { ...timing, composite: 'add' } : timing);
              ran = true;
            }
          }
        }
      });
      return ran;
    }

    function replayCurrentStep() {
      const meta = slideMeta[currentSlide];
      if (!meta) return;
      applyNativeDomAnimations(meta, true, true);
      playStepAudio(currentSlide, currentStep);
    }

    function applyNativeDomAnimations(meta, smoothTransition, forceReplay = false) {
      const stage = document.getElementById('slide-dom-stage');
      if (!stage) return;
      const waves = meta.animWaves || [];
      const interEffects = meta.interactiveEffects || {};
      const sw = meta.slideWidth || 1280;
      const sh = meta.slideHeight || 720;

      // Track visibility & path offsets per shapeId (and per-paragraph pRg if present)
      const visMap = {};
      const pVisMap = {};
      const offsetMap = {};
      const activeStepAnims = {};
      const pStepAnims = {};

      const markInit = (e) => {
        const sid = String(e[0]);
        const kind = e[2] || 'entr';
        const prg = e[7];
        if (kind === 'entr') {
          if (Array.isArray(prg)) {
            pVisMap[sid] = pVisMap[sid] || {};
            for (let pi = prg[0]; pi <= prg[1]; pi++) if (!(pi in pVisMap[sid])) pVisMap[sid][pi] = false;
          } else if (!(sid in visMap)) {
            visMap[sid] = false;
          }
        }
      };
      waves.forEach(effs => (effs || []).forEach(markInit));
      Object.values(interEffects).forEach(effs => (effs || []).forEach(markInit));

      const applyEff = (e, isCur) => {
        const sid = String(e[0]);
        const kind = e[2] || 'entr';
        const path = e[3];
        const preset = e[4] || 'fade';
        const dur = Math.max(150, Number(e[5]) || 400);
        const ops = e[6] || [];
        const prg = e[7];
        const iter = e[8];
        const spec = { kf: PRESET_KEYFRAME_MAP[preset] ?? (kind === 'exit' ? 'pptFadeOut' : kind === 'emph' ? 'pptPulse' : 'pptFadeIn'), dur, ops, iter };
        if (Array.isArray(prg)) {
          pVisMap[sid] = pVisMap[sid] || {};
          pStepAnims[sid] = pStepAnims[sid] || {};
          for (let pi = prg[0]; pi <= prg[1]; pi++) {
            if (kind === 'entr') { pVisMap[sid][pi] = true; if (isCur) pStepAnims[sid][pi] = spec; }
            else if (kind === 'exit') { pVisMap[sid][pi] = false; if (isCur) pStepAnims[sid][pi] = spec; }
            else if (kind === 'emph' && isCur) { pStepAnims[sid][pi] = spec; }
          }
          if (parsed && parsed.w && typeof parsed.w === "object" && typeof widgetResponses === "object") {
            widgetResponses = parsed.w;
          }
          return;
        }
        if (kind === 'entr') {
          visMap[sid] = true;
          if (isCur) activeStepAnims[sid] = spec;
        } else if (kind === 'exit') {
          visMap[sid] = false;
          if (isCur) activeStepAnims[sid] = spec;
        } else if (kind === 'emph' && isCur) {
          activeStepAnims[sid] = spec;
        } else if (kind === 'path' && path) {
          const cur = offsetMap[sid] || [0, 0];
          offsetMap[sid] = [cur[0] + path[0], cur[1] + path[1]];
        }
      };

      for (let w = 0; w < Math.min(currentStep, waves.length); w++) {
        const isCurrentWave = (w === currentStep - 1);
        (waves[w] || []).forEach(e => applyEff(e, isCurrentWave));
      }

      const revLookup = {};
      Object.entries(meta.triggerMap || {}).forEach(([tid, stepIdx]) => { revLookup[stepIdx] = tid; });
      const activeTrigStep = (typeof _activeTrigStep !== 'undefined') ? _activeTrigStep : null;
      if (window._interDelayTimers) {
        while (window._interDelayTimers.length) clearTimeout(window._interDelayTimers.pop());
      } else {
        window._interDelayTimers = [];
      }
      const delayedEffs = [];
      revealed.forEach(stepIdx => {
        const tid = revLookup[stepIdx];
        const isCur = (activeTrigStep !== null) ? (Number(stepIdx) === Number(activeTrigStep)) : false;
        (interEffects[tid] || []).forEach(e => {
          const effDelay = Number(e[9]) || 0;
          if (isCur && effDelay > 0) {
            delayedEffs.push({ e, effDelay });
          } else {
            applyEff(e, isCur);
          }
        });
      });

      const runTarget = (targetEl, nowHidden, animSpec) => {
        const wasHidden = targetEl.classList.contains('ppt-hidden');
        if (!smoothTransition) targetEl.classList.add('no-anim');
        else targetEl.classList.remove('no-anim');
        if (nowHidden) targetEl.classList.add('ppt-hidden');
        else targetEl.classList.remove('ppt-hidden');
        const stateChanged = (wasHidden !== nowHidden);
        const isEmphasis = animSpec && EMPH_KEYFRAMES.has(animSpec.kf);
        if (targetEl.getAnimations) targetEl.getAnimations().forEach(a => a.cancel());
        targetEl.classList.remove('ppt-exiting');
        const execSpec = () => {
          if (animSpec && animSpec.iter && animSpec.ops && animSpec.ops.length) {
            const toks = splitIterTokens(targetEl, animSpec.iter.type);
            if (toks.length) {
              toks.forEach((tk, ti) => {
                if (tk.getAnimations) tk.getAnimations().forEach(a => a.cancel());
                runSmilOps(tk, animSpec.ops, animSpec.dur, sw, sh, ti * (animSpec.iter.stepMs || 50));
              });
              if (parsed && parsed.w && typeof parsed.w === "object" && typeof widgetResponses === "object") {
            widgetResponses = parsed.w;
          }
          return;
            }
          }
          if (animSpec && (!runSmilOps(targetEl, animSpec.ops, animSpec.dur, sw, sh)) && animSpec.kf) {
            void targetEl.offsetWidth;
            targetEl.style.animation = `${animSpec.kf} ${animSpec.dur}ms cubic-bezier(0.22, 1, 0.36, 1) both`;
          }
        };
        if (forceReplay) {
          targetEl.style.animation = 'none';
          execSpec();
        } else if (smoothTransition && animSpec && (stateChanged || isEmphasis)) {
          targetEl.style.animation = 'none';
          if (nowHidden) {
            targetEl.classList.add('ppt-exiting');
            const totalMs = animSpec.dur + (animSpec.iter ? (animSpec.iter.stepMs * 24) : 0) + 60;
            setTimeout(() => targetEl.classList.remove('ppt-exiting'), totalMs);
          }
          execSpec();
        } else if (nowHidden) {
          targetEl.style.animation = 'none';
        }
      };

      stage.querySelectorAll('.ppt-slide-layer [data-shape-id]').forEach(el => {
        const sid = String(el.dataset.shapeId);
        runTarget(el, visMap[sid] === false, activeStepAnims[sid]);
        if (pVisMap[sid]) {
          const pEls = el.querySelectorAll('p');
          pEls.forEach((pEl, pi) => {
            if (pi in pVisMap[sid]) runTarget(pEl, pVisMap[sid][pi] === false, pStepAnims[sid] && pStepAnims[sid][pi]);
          });
        }
        const off = offsetMap[sid];
        if (off) {
          el.style.transform = `translate(${(off[0] * sw).toFixed(1)}px, ${(off[1] * sh).toFixed(1)}px)`;
        }
      });

      if (delayedEffs.length) {
        delayedEffs.forEach(({ e, effDelay }) => {
          const tId = setTimeout(() => {
            const sid = String(e[0]);
            const kind = e[2] || 'entr';
            const preset = e[4] || 'fade';
            const dur = Math.max(150, Number(e[5]) || 400);
            const ops = e[6] || [];
            const iter = e[8];
            const spec = { kf: PRESET_KEYFRAME_MAP[preset] ?? (kind === 'exit' ? 'pptFadeOut' : kind === 'emph' ? 'pptPulse' : 'pptFadeIn'), dur, ops, iter };
            stage.querySelectorAll(`.ppt-slide-layer [data-shape-id="${sid}"]`).forEach(el => {
              runTarget(el, kind === 'exit', spec);
            });
          }, effDelay);
          window._interDelayTimers.push(tId);
        });
      }
    }

    const GL_SHADERS = {
      cube: `
        vec2 project(vec2 p) { return p * vec2(1.0, -1.2) + vec2(0.0, -0.02); }
        bool inBounds(vec2 p) { return all(lessThan(vec2(0.0), p)) && all(lessThan(p, vec2(1.0))); }
        vec4 bgColor(vec2 p, vec2 pfr, vec2 pto) {
          vec4 c = vec4(0.0, 0.0, 0.0, 1.0);
          pfr = project(pfr); if (inBounds(pfr)) c += mix(vec4(0.0), getFromColor(pfr), 0.35);
          pto = project(pto); if (inBounds(pto)) c += mix(vec4(0.0), getToColor(pto), 0.35);
          return c;
        }
        vec2 xskew(vec2 p, float persp, float center) {
          float x = mix(p.x, 1.0 - p.x, center);
          return ((vec2(x, (p.y - 0.5 * (1.0 - persp) * x) / (1.0 + (persp - 1.0) * x)) - vec2(0.5 - 0.5 * center, 0.0)) * vec2(0.5 / (0.5 - 0.5 * center), 1.0) + vec2(center, 0.0));
        }
        vec4 transition(vec2 op) {
          float uz = 0.2 * (1.0 - abs(2.0 * progress - 1.0));
          vec2 p = -uz * 0.5 + (1.0 + uz) * op;
          vec2 fromP = xskew((p - vec2(progress, 0.0)) / vec2(1.0 - progress, 1.0), 1.0 - mix(progress, 0.0, 0.7), 0.0);
          vec2 toP = xskew(p / vec2(progress, 1.0), mix(pow(progress, 2.0), 1.0, 0.7), 1.0);
          if (inBounds(fromP)) return getFromColor(fromP);
          if (inBounds(toP)) return getToColor(toP);
          return bgColor(op, fromP, toP);
        }`,
      doorway: `
        bool inBounds(vec2 p) { return all(lessThan(vec2(0.0), p)) && all(lessThan(p, vec2(1.0))); }
        vec4 transition(vec2 uv) {
          vec2 pfr = vec2(-1.0), pto = vec2(-1.0);
          float middleSlit = 2.0 * abs(uv.x - 0.5) - progress;
          if (middleSlit > 0.0) {
            pfr = uv + (uv.x > 0.5 ? -1.0 : 1.0) * vec2(0.5 * progress, 0.0);
            float d = 1.0 / (1.0 + 0.4 * progress * (1.0 - middleSlit));
            pfr.y -= d / 2.0; pfr.y *= d; pfr.y += d / 2.0;
          }
          float size = mix(1.0, 2.4, 1.0 - progress);
          pto = (uv - vec2(0.5)) * size + vec2(0.5);
          if (inBounds(pfr)) return getFromColor(pfr);
          if (inBounds(pto)) return mix(vec4(0.0,0.0,0.0,1.0), getToColor(pto), progress);
          return vec4(0.0, 0.0, 0.0, 1.0);
        }`,
      pagecurl: `
        const float MIN_A = -0.16; const float MAX_A = 1.2;
        const float PI = 3.14159265; const float RAD = 1.0 / 6.0;
        vec4 seeThrough(float yc, vec2 p, mat3 rot, mat3 rrot) {
          if (yc < 0.0) {
            vec3 pt = rrot * vec3(p, 1.0);
            return pt.y > 0.0 ? getFromColor(pt.xy) : getToColor(p);
          }
          return getToColor(p);
        }
        vec4 transition(vec2 uv) {
          float amt = progress * (MAX_A - MIN_A) + MIN_A;
          float cylC = amt; float cylA = amt * 1.5;
          float c = cos(-cylA); float s = sin(-cylA);
          mat3 rot = mat3(c, s, 0.0, -s, c, 0.0, 0.12, 0.258, 1.0);
          c = cos(cylA); s = sin(cylA);
          mat3 rrot = mat3(c, s, 0.0, -s, c, 0.0, 0.15, -0.5, 1.0);
          vec3 pt = rot * vec3(uv, 1.0);
          float yc = pt.y - cylC;
          if (yc < -RAD) return seeThrough(yc, uv, rot, rrot);
          if (yc > RAD) return getToColor(uv);
          float sh = (1.0 - (-yc / RAD)) * 0.35;
          vec4 col = getFromColor(uv);
          return mix(col, getToColor(uv), smoothstep(-RAD, RAD, yc)) * (1.0 - sh * 0.4);
        }`,
      ripple: `
        vec4 transition(vec2 uv) {
          vec2 dir = uv - vec2(0.5);
          float dist = length(dir);
          vec2 offset = dir * (sin(progress * dist * 12.0 - progress * 10.0) + 0.5) / 30.0;
          return mix(getFromColor(uv + offset), getToColor(uv), smoothstep(0.2, 1.0, progress));
        }`,
      swirl: `
        vec4 transition(vec2 uv) {
          float radius = 1.0;
          float T = progress;
          uv -= vec2(0.5);
          float dist = length(uv);
          if (dist < radius) {
            float pct = (radius - dist) / radius;
            float a = (T <= 0.5) ? mix(0.0, 1.0, T / 0.5) : mix(1.0, 0.0, (T - 0.5) / 0.5);
            float theta = pct * pct * a * 8.0 * 3.14159;
            float s = sin(theta); float c = cos(theta);
            uv = vec2(dot(uv, vec2(c, -s)), dot(uv, vec2(s, c)));
          }
          uv += vec2(0.5);
          return mix(getFromColor(uv), getToColor(uv), smoothstep(0.0, 1.0, T));
        }`,
      hexagonalize: `
        float hexDist(vec2 p) {
          p = abs(p); float c = dot(p, normalize(vec2(1.0, 1.73205)));
          return max(c, p.x);
        }
        vec4 transition(vec2 uv) {
          float dist = 2.0 * min(progress, 1.0 - progress);
          float size = mix(1.0, 50.0, dist);
          vec2 r = vec2(1.0, 1.73205);
          vec2 h = r * 0.5;
          vec2 p = uv * size;
          vec2 a = mod(p, r) - h;
          vec2 b = mod(p - h, r) - h;
          vec2 gv = dot(a, a) < dot(b, b) ? a : b;
          vec2 cell = (p - gv) / size;
          return mix(getFromColor(cell), getToColor(cell), progress);
        }`,
      dissolve: `
        float rand(vec2 co) { return fract(sin(dot(co.xy, vec2(12.9898, 78.233))) * 43758.5453); }
        vec4 transition(vec2 uv) {
          vec2 cell = floor(uv * vec2(22.0, 14.0));
          float r = rand(cell);
          float m = smoothstep(0.0, -0.25, r - progress * 1.25);
          return mix(getFromColor(uv), getToColor(uv), m);
        }`,
      mosaic: `
        vec4 transition(vec2 uv) {
          vec2 p = uv + progress * sign(vec2(0.5) - uv) * 0.15;
          vec2 cell = fract(uv * vec2(12.0, 8.0));
          float edge = step(progress, (cell.x + cell.y) * 0.5);
          return mix(getToColor(uv), getFromColor(p), edge * (1.0 - progress));
        }`,
      wind: `
        float rand(vec2 co) { return fract(sin(dot(co.xy, vec2(12.9898, 78.233))) * 43758.5453); }
        vec4 transition(vec2 uv) {
          float r = rand(vec2(0.0, floor(uv.y * 40.0)));
          float m = smoothstep(0.0, -0.45, uv.x * (1.0 - 0.45) + 0.45 * r - progress * (1.0 + 0.45));
          return mix(getFromColor(uv), getToColor(uv), m);
        }`,
      swap: `
        bool inBounds(vec2 p) { return all(lessThan(vec2(0.0), p)) && all(lessThan(p, vec2(1.0))); }
        vec4 transition(vec2 uv) {
          float size = mix(1.0, 0.72, progress);
          vec2 pfr = (uv - vec2(0.5)) * (1.0 / mix(1.0, 0.72, 1.0 - progress)) + vec2(0.5 + progress * 0.35, 0.5) - vec2(0.5);
          vec2 pto = (uv - vec2(0.5)) * (1.0 / size) + vec2(0.5 - (1.0 - progress) * 0.35, 0.5) - vec2(0.5);
          if (progress < 0.5) {
            if (inBounds(pfr)) return getFromColor(pfr);
            if (inBounds(pto)) return getToColor(pto);
          } else {
            if (inBounds(pto)) return getToColor(pto);
            if (inBounds(pfr)) return getFromColor(pfr);
          }
          return vec4(0.0, 0.0, 0.0, 1.0);
        }`,
      flash: `
        vec4 transition(vec2 uv) {
          float intensity = smoothstep(0.0, 0.5, progress) * (1.0 - smoothstep(0.5, 1.0, progress));
          vec4 c = progress < 0.5 ? getFromColor(uv) : getToColor(uv);
          return c + vec4(vec3(intensity * 2.5), 0.0);
        }`,
      zoomrotate: `
        vec4 transition(vec2 uv) {
          float a = (1.0 - progress) * 6.28318;
          float s = max(0.05, progress);
          vec2 p = (uv - 0.5) / s;
          float c = cos(a); float sn = sin(a);
          p = vec2(p.x * c - p.y * sn, p.x * sn + p.y * c) + 0.5;
          if (progress < 0.15) return getFromColor(uv);
          if (p.x < 0.0 || p.x > 1.0 || p.y < 0.0 || p.y > 1.0) return getFromColor(uv);
          return getToColor(p);
        }`
    };

    function domToCanvas(rootEl, w, h) {
      const c = document.createElement('canvas');
      c.width = w; c.height = h;
      const ctx = c.getContext('2d');
      if (!ctx || !rootEl) return c;
      const rCs = getComputedStyle(rootEl);
      ctx.fillStyle = (rCs.backgroundColor && rCs.backgroundColor !== 'rgba(0, 0, 0, 0)') ? rCs.backgroundColor : '#ffffff';
      ctx.fillRect(0, 0, w, h);
      const rRect = rootEl.getBoundingClientRect();
      const sx = rRect.width > 0 ? w / rRect.width : 1;
      const sy = rRect.height > 0 ? h / rRect.height : 1;
      rootEl.querySelectorAll('.ppt-slide-layer [data-shape-id]').forEach(el => {
        if (el.classList.contains('ppt-hidden') && !el.classList.contains('ppt-exiting')) return;
        const cs = getComputedStyle(el);
        if (parseFloat(cs.opacity) === 0) return;
        const rc = el.getBoundingClientRect();
        const x = (rc.left - rRect.left) * sx;
        const y = (rc.top - rRect.top) * sy;
        const ew = rc.width * sx;
        const eh = rc.height * sy;
        if (ew <= 0 || eh <= 0) return;
        ctx.save();
        if (cs.backgroundColor && cs.backgroundColor !== 'rgba(0, 0, 0, 0)' && cs.backgroundColor !== 'transparent') {
          ctx.fillStyle = cs.backgroundColor;
          ctx.fillRect(x, y, ew, eh);
        }
        el.querySelectorAll('img').forEach(img => {
          if (img.complete && img.naturalWidth > 0) {
            try {
              const ir = img.getBoundingClientRect();
              ctx.drawImage(img, (ir.left - rRect.left) * sx, (ir.top - rRect.top) * sy, ir.width * sx, ir.height * sy);
            } catch (_) {}
          }
        });
        const txt = (el.innerText || '').trim();
        if (txt) {
          const fs = Math.max(10, parseFloat(cs.fontSize) || 18);
          ctx.font = `${cs.fontWeight || '400'} ${fs}px ${cs.fontFamily || 'sans-serif'}`;
          ctx.fillStyle = cs.color || '#111111';
          ctx.textBaseline = 'top';
          const padL = parseFloat(cs.paddingLeft) || 6;
          const padT = parseFloat(cs.paddingTop) || 4;
          let ly = y + padT;
          txt.split(/\\r?\\n/).slice(0, 12).forEach(line => {
            if (ly < y + eh) { ctx.fillText(line.slice(0, 120), x + padL, ly, Math.max(10, ew - padL * 2)); ly += fs * 1.25; }
          });
        }
        ctx.restore();
      });
      return c;
    }

    let activeGlCleanup = null;
    function runGlTransition(outRoot, inRoot, inStage, shaderKey, dur, token, getCurToken, onDone) {
      if (activeGlCleanup) { activeGlCleanup(); activeGlCleanup = null; }
      const body = GL_SHADERS[shaderKey];
      if (!body || !outRoot || !inRoot) return false;
      const w = Math.max(1, Math.round(inRoot.offsetWidth || 1280));
      const h = Math.max(1, Math.round(inRoot.offsetHeight || 720));
      const canvas = document.createElement('canvas');
      canvas.width = w; canvas.height = h;
      canvas.style.cssText = 'position:absolute;inset:0;width:100%;height:100%;z-index:20;pointer-events:none;';
      const gl = canvas.getContext('webgl', { premultipliedAlpha: false, alpha: true });
      if (!gl) return false;

      const vsSrc = 'attribute vec2 a_pos; varying vec2 vUv; void main(){ vUv = a_pos * 0.5 + 0.5; gl_Position = vec4(a_pos, 0.0, 1.0); }';
      const fsSrc = `precision mediump float; varying vec2 vUv; uniform sampler2D from, to; uniform float progress, ratio;
        vec4 getFromColor(vec2 uv){ return texture2D(from, clamp(uv, 0.0, 1.0)); }
        vec4 getToColor(vec2 uv){ return texture2D(to, clamp(uv, 0.0, 1.0)); }
        ${body}
        void main(){ gl_FragColor = transition(vUv); }`;
      const compile = (type, src) => {
        const s = gl.createShader(type); gl.shaderSource(s, src); gl.compileShader(s);
        return gl.getShaderParameter(s, gl.COMPILE_STATUS) ? s : null;
      };
      const vs = compile(gl.VERTEX_SHADER, vsSrc);
      const fs = compile(gl.FRAGMENT_SHADER, fsSrc);
      if (!vs || !fs) return false;
      const prog = gl.createProgram();
      gl.attachShader(prog, vs); gl.attachShader(prog, fs); gl.linkProgram(prog);
      if (!gl.getProgramParameter(prog, gl.LINK_STATUS)) return false;

      try {
        const fromC = domToCanvas(outRoot, w, h);
        const toC = domToCanvas(inRoot, w, h);
        inStage.appendChild(canvas);
        let rafId = 0;
        const clean = () => {
          if (rafId) cancelAnimationFrame(rafId);
          if (canvas.parentNode) canvas.parentNode.removeChild(canvas);
          if (activeGlCleanup === clean) activeGlCleanup = null;
        };
        activeGlCleanup = clean;

        gl.useProgram(prog);
        const buf = gl.createBuffer();
        gl.bindBuffer(gl.ARRAY_BUFFER, buf);
        gl.bufferData(gl.ARRAY_BUFFER, new Float32Array([-1,-1, 1,-1, -1,1, 1,1]), gl.STATIC_DRAW);
        const loc = gl.getAttribLocation(prog, 'a_pos');
        gl.enableVertexAttribArray(loc);
        gl.vertexAttribPointer(loc, 2, gl.FLOAT, false, 0, 0);

        const mkTex = (unit, img) => {
          const t = gl.createTexture();
          gl.activeTexture(gl.TEXTURE0 + unit);
          gl.bindTexture(gl.TEXTURE_2D, t);
          gl.pixelStorei(gl.UNPACK_FLIP_Y_WEBGL, true);
          gl.texParameteri(gl.TEXTURE_2D, gl.TEXTURE_WRAP_S, gl.CLAMP_TO_EDGE);
          gl.texParameteri(gl.TEXTURE_2D, gl.TEXTURE_WRAP_T, gl.CLAMP_TO_EDGE);
          gl.texParameteri(gl.TEXTURE_2D, gl.TEXTURE_MIN_FILTER, gl.LINEAR);
          gl.texParameteri(gl.TEXTURE_2D, gl.TEXTURE_MAG_FILTER, gl.LINEAR);
          gl.texImage2D(gl.TEXTURE_2D, 0, gl.RGBA, gl.RGBA, gl.UNSIGNED_BYTE, img);
        };
        mkTex(0, fromC); mkTex(1, toC);
        gl.uniform1i(gl.getUniformLocation(prog, 'from'), 0);
        gl.uniform1i(gl.getUniformLocation(prog, 'to'), 1);
        gl.uniform1f(gl.getUniformLocation(prog, 'ratio'), w / h);
        const uProg = gl.getUniformLocation(prog, 'progress');

        const drawP = (p) => {
          gl.viewport(0, 0, w, h);
          gl.uniform1f(uProg, p);
          gl.drawArrays(gl.TRIANGLE_STRIP, 0, 4);
        };
        drawP(0);
        const t0 = performance.now();
        const frame = (now) => {
          if (token !== getCurToken()) { clean(); return; }
          const raw = Math.min(1, (now - t0) / dur);
          const p = raw < 0.5 ? 2 * raw * raw : 1 - Math.pow(-2 * raw + 2, 2) / 2;
          drawP(p);
          if (raw < 1) rafId = requestAnimationFrame(frame);
          else { clean(); onDone(); }
        };
        rafId = requestAnimationFrame(frame);
        return true;
      } catch (err) {
        if (canvas.parentNode) canvas.parentNode.removeChild(canvas);
        return false;
      }
    }

    let transitionToken = 0;
    function runDualSlideTransition(outStage, inStage, tr) {
      const outRoot = outStage ? outStage.querySelector('.ppt-slide-root') : null;
      const inRoot = inStage ? inStage.querySelector('.ppt-slide-root') : null;
      const type = (tr && tr.type) || 'none';
      const dur = Math.max(150, Number(tr && tr.dur) || 600);
      const token = ++transitionToken;

      const cleanup = () => {
        if (token === transitionToken && outStage) {
          outStage.innerHTML = '';
          outStage.style.zIndex = '1';
        }
      };

      if (!inRoot || type === 'none' || !inRoot.animate) {
        if (activeGlCleanup) activeGlCleanup();
        cleanup();
        return;
      }

      if (type.startsWith('gl:')) {
        outStage.style.zIndex = '1';
        inStage.style.zIndex = '2';
        if (runGlTransition(outRoot, inRoot, inStage, type.slice(3), dur, token, () => transitionToken, cleanup)) return;
      }

      const ease = 'cubic-bezier(0.22, 1, 0.36, 1)';
      outStage.style.zIndex = type.startsWith('uncover-') ? '3' : '1';
      inStage.style.zIndex = '2';

      const finishOn = (anim) => {
        if (anim && anim.finished) anim.finished.then(cleanup, cleanup);
        else setTimeout(cleanup, dur + 50);
      };

      if (type === 'push-left') {
        if (outRoot) outRoot.animate([{ transform: 'translateX(0)' }, { transform: 'translateX(-100%)' }], { duration: dur, easing: ease, fill: 'forwards' });
        finishOn(inRoot.animate([{ transform: 'translateX(100%)' }, { transform: 'translateX(0)' }], { duration: dur, easing: ease }));
      } else if (type === 'push-right') {
        if (outRoot) outRoot.animate([{ transform: 'translateX(0)' }, { transform: 'translateX(100%)' }], { duration: dur, easing: ease, fill: 'forwards' });
        finishOn(inRoot.animate([{ transform: 'translateX(-100%)' }, { transform: 'translateX(0)' }], { duration: dur, easing: ease }));
      } else if (type === 'push-up') {
        if (outRoot) outRoot.animate([{ transform: 'translateY(0)' }, { transform: 'translateY(-100%)' }], { duration: dur, easing: ease, fill: 'forwards' });
        finishOn(inRoot.animate([{ transform: 'translateY(100%)' }, { transform: 'translateY(0)' }], { duration: dur, easing: ease }));
      } else if (type === 'push-down') {
        if (outRoot) outRoot.animate([{ transform: 'translateY(0)' }, { transform: 'translateY(100%)' }], { duration: dur, easing: ease, fill: 'forwards' });
        finishOn(inRoot.animate([{ transform: 'translateY(-100%)' }, { transform: 'translateY(0)' }], { duration: dur, easing: ease }));
      } else if (type.startsWith('cover-')) {
        const fromMap = {
          'cover-left': 'translateX(100%)', 'cover-right': 'translateX(-100%)',
          'cover-up': 'translateY(100%)', 'cover-down': 'translateY(-100%)'
        };
        finishOn(inRoot.animate([{ transform: fromMap[type] || 'translateX(100%)' }, { transform: 'translate(0,0)' }], { duration: dur, easing: ease }));
      } else if (type.startsWith('uncover-') && outRoot) {
        const toMap = {
          'uncover-left': 'translateX(-100%)', 'uncover-right': 'translateX(100%)',
          'uncover-up': 'translateY(-100%)', 'uncover-down': 'translateY(100%)'
        };
        finishOn(outRoot.animate([{ transform: 'translate(0,0)' }, { transform: toMap[type] || 'translateX(-100%)' }], { duration: dur, easing: ease, fill: 'forwards' }));
      } else if (type.startsWith('wipe-')) {
        const clipFrom = {
          'wipe-left': 'inset(0 0 0 100%)', 'wipe-right': 'inset(0 100% 0 0)',
          'wipe-up': 'inset(100% 0 0 0)', 'wipe-down': 'inset(0 0 100% 0)'
        };
        finishOn(inRoot.animate([{ clipPath: clipFrom[type] || 'inset(0 100% 0 0)' }, { clipPath: 'inset(0 0 0 0)' }], { duration: dur, easing: ease }));
      } else if (type === 'split-h-in' || type === 'split-v-in') {
        const clipTo = (type === 'split-h-in') ? 'inset(50% 0 50% 0)' : 'inset(0 50% 0 50%)';
        outStage.style.zIndex = '3';
        if (outRoot) finishOn(outRoot.animate([{ clipPath: 'inset(0 0 0 0)' }, { clipPath: clipTo }], { duration: dur, easing: ease, fill: 'forwards' }));
        else cleanup();
      } else if (type.startsWith('split-')) {
        const clipFrom = (type === 'split-h-out') ? 'inset(50% 0 50% 0)' : 'inset(0 50% 0 50%)';
        finishOn(inRoot.animate([{ clipPath: clipFrom }, { clipPath: 'inset(0 0 0 0)' }], { duration: dur, easing: ease }));
      } else if (type === 'circle') {
        finishOn(inRoot.animate([{ clipPath: 'circle(0% at 50% 50%)' }, { clipPath: 'circle(75% at 50% 50%)' }], { duration: dur, easing: ease }));
      } else if (type === 'diamond') {
        finishOn(inRoot.animate([{ clipPath: 'polygon(50% 50%, 50% 50%, 50% 50%, 50% 50%)' }, { clipPath: 'polygon(50% -50%, 150% 50%, 50% 150%, -50% 50%)' }], { duration: dur, easing: ease }));
      } else if (type === 'plus') {
        finishOn(inRoot.animate([
          { clipPath: 'polygon(45% 0, 55% 0, 55% 45%, 100% 45%, 100% 55%, 55% 55%, 55% 100%, 45% 100%, 45% 55%, 0 55%, 0 45%, 45% 45%)' },
          { clipPath: 'polygon(0 0, 100% 0, 100% 0, 100% 0, 100% 100%, 100% 100%, 100% 100%, 0 100%, 0 100%, 0 100%, 0 0, 0 0)' }
        ], { duration: dur, easing: ease }));
      } else if (type === 'wheel') {
        inRoot.style.webkitMaskImage = inRoot.style.maskImage = 'conic-gradient(#000 var(--ppt-p), transparent var(--ppt-p))';
        const anim = inRoot.animate([{ '--ppt-p': '0%' }, { '--ppt-p': '100%' }], { duration: dur, easing: 'linear' });
        anim.finished.then(() => { inRoot.style.webkitMaskImage = inRoot.style.maskImage = ''; }, () => {});
        finishOn(anim);
      } else if (type === 'blinds-h' || type === 'blinds-v' || type === 'bars-h' || type === 'bars-v') {
        const dir = type.endsWith('-v') ? 'to right' : 'to bottom';
        inRoot.style.webkitMaskImage = inRoot.style.maskImage = `repeating-linear-gradient(${dir}, #000 0% var(--ppt-p), transparent var(--ppt-p) 10%)`;
        const anim = inRoot.animate([{ '--ppt-p': '0%' }, { '--ppt-p': '10%' }], { duration: dur, easing: ease });
        anim.finished.then(() => { inRoot.style.webkitMaskImage = inRoot.style.maskImage = ''; }, () => {});
        finishOn(anim);
      } else if (type === 'checker-h' || type === 'checker-v') {
        inRoot.style.webkitMaskImage = inRoot.style.maskImage = 'linear-gradient(90deg, #000 var(--ppt-p), transparent var(--ppt-p))';
        inRoot.style.webkitMaskSize = inRoot.style.maskSize = '64px 64px';
        const anim = inRoot.animate([{ '--ppt-p': '0%' }, { '--ppt-p': '100%' }], { duration: dur, easing: ease });
        anim.finished.then(() => { inRoot.style.webkitMaskImage = inRoot.style.maskImage = ''; inRoot.style.webkitMaskSize = inRoot.style.maskSize = ''; }, () => {});
        finishOn(anim);
      } else if (type === 'zoom-in') {
        if (outRoot) outRoot.animate([{ opacity: 1, transform: 'scale(1)' }, { opacity: 0, transform: 'scale(1.1)' }], { duration: dur, easing: ease, fill: 'forwards' });
        finishOn(inRoot.animate([{ opacity: 0, transform: 'scale(0.82)' }, { opacity: 1, transform: 'scale(1)' }], { duration: dur, easing: ease }));
      } else if (type === 'zoom-out') {
        if (outRoot) outRoot.animate([{ opacity: 1, transform: 'scale(1)' }, { opacity: 0, transform: 'scale(0.82)' }], { duration: dur, easing: ease, fill: 'forwards' });
        finishOn(inRoot.animate([{ opacity: 0, transform: 'scale(1.12)' }, { opacity: 1, transform: 'scale(1)' }], { duration: dur, easing: ease }));
      } else if (type.startsWith('reveal-black-')) {
        const dx = type.endsWith('-right') ? '100%' : '-100%';
        if (outRoot) outRoot.animate([{ opacity: 1, filter: 'brightness(1)', transform: 'translateX(0)' }, { opacity: 0, filter: 'brightness(0)', transform: `translateX(${dx})` }], { duration: dur * 0.5, easing: 'ease-in', fill: 'forwards' });
        finishOn(inRoot.animate([{ opacity: 0, filter: 'brightness(0)' }, { opacity: 1, filter: 'brightness(1)' }], { duration: dur * 0.5, delay: dur * 0.5, easing: 'ease-out', fill: 'both' }));
      } else if (type.startsWith('reveal-')) {
        const outDx = (type === 'reveal-right') ? '18%' : '-18%';
        const inDx = (type === 'reveal-right') ? '-12%' : '12%';
        outStage.style.zIndex = '3';
        if (outRoot) outRoot.animate([{ opacity: 1, transform: 'translateX(0)' }, { opacity: 0, transform: `translateX(${outDx})` }], { duration: dur * 0.55, easing: 'ease-in', fill: 'forwards' });
        finishOn(inRoot.animate([{ opacity: 0, transform: `translateX(${inDx})` }, { opacity: 1, transform: 'translateX(0)' }], { duration: dur * 0.55, delay: dur * 0.45, easing: 'ease-out', fill: 'both' }));
      } else if (type === 'fade-black') {
        if (outRoot) outRoot.animate([{ opacity: 1, filter: 'brightness(1)' }, { opacity: 0, filter: 'brightness(0)' }], { duration: dur * 0.5, easing: 'ease-in', fill: 'forwards' });
        finishOn(inRoot.animate([{ opacity: 0, filter: 'brightness(0)' }, { opacity: 1, filter: 'brightness(1)' }], { duration: dur * 0.5, delay: dur * 0.5, easing: 'ease-out', fill: 'both' }));
      } else if (type === 'morph' && outRoot) {
        const outShapes = {};
        outRoot.querySelectorAll('[data-shape-name]').forEach(el => {
          const nm = el.dataset.shapeName;
          if (nm && nm.startsWith('!!')) outShapes[nm] = el;
          else if (nm && !outShapes[nm]) outShapes[nm] = el;
        });
        inRoot.querySelectorAll('[data-shape-name]').forEach(inEl => {
          const nm = inEl.dataset.shapeName;
          const oEl = nm ? outShapes[nm] : null;
          if (oEl && !inEl.classList.contains('ppt-hidden')) {
            const dx = parseFloat(oEl.style.left || 0) - parseFloat(inEl.style.left || 0);
            const dy = parseFloat(oEl.style.top || 0) - parseFloat(inEl.style.top || 0);
            const sw = (parseFloat(oEl.style.width || 1) / Math.max(1, parseFloat(inEl.style.width || 1)));
            const sh = (parseFloat(oEl.style.height || 1) / Math.max(1, parseFloat(inEl.style.height || 1)));
            if (isFinite(dx) && isFinite(dy)) {
              inEl.animate([
                { transform: `translate(${dx}px, ${dy}px) scale(${isFinite(sw) ? sw : 1}, ${isFinite(sh) ? sh : 1})` },
                { transform: 'translate(0, 0) scale(1, 1)' }
              ], { duration: dur, easing: ease });
            }
          }
        });
        finishOn(inRoot.animate([{ opacity: 0.25 }, { opacity: 1 }], { duration: dur, easing: ease }));
      } else {
        finishOn(inRoot.animate([{ opacity: 0 }, { opacity: 1 }], { duration: dur, easing: ease }));
      }
    }

    function _gradeExportWidget(w, val) {
      if (!w) return false;
      if (w.type === 'mcq' || w.type === 'dropdown') {
        const correctIds = (w.options || []).filter(o => o.isCorrect).map(o => o.id);
        return !!val && correctIds.indexOf(val) !== -1;
      }
      if (w.type === 'multi_select') {
        const sel = Array.isArray(val) ? val : [];
        const correctIds = (w.options || []).filter(o => o.isCorrect).map(o => o.id);
        if (!correctIds.length) return false;
        return sel.length === correctIds.length && correctIds.every(id => sel.indexOf(id) !== -1);
      }
      if (w.type === 'fill_blank') {
        const raw = String(val || '').trim();
        if (!raw) return false;
        const accepted = String(w.acceptedAnswers || '').split(',').map(s => s.trim()).filter(Boolean);
        if (!accepted.length) return false;
        return accepted.some(ans => w.caseSensitive ? raw === ans : raw.toLowerCase() === ans.toLowerCase());
      }
      if (w.type === 'matching') {
        const map = (val && typeof val === 'object') ? val : {};
        const pairs = w.pairs || [];
        if (!pairs.length) return false;
        return pairs.every(p => String(map[p.id] || '') === String(p.match || ''));
      }
      return false;
    }

    function getExportQuizScore() {
      let totalPts = 0;
      let earnedPts = 0;
      slideMeta.forEach((m, idx) => {
        const widgets = Array.isArray(m && m.interactiveWidgets) ? m.interactiveWidgets : [];
        const sResp = widgetResponses[idx] || {};
        widgets.forEach(w => {
          const pts = Number(w.points || 0);
          if (pts > 0) {
            totalPts += pts;
            if (sResp[w.id] && sResp[w.id].submitted && sResp[w.id].correct) {
              earnedPts += pts;
            }
          }
        });
      });
      if (totalPts <= 0) return null;
      const ratio = Math.min(1, Math.max(0, earnedPts / totalPts));
      return { earned: earnedPts, total: totalPts, ratio, pct: Math.round(ratio * 100) };
    }

    function renderExportInteractiveLayer(stage, meta) {
      if (!stage) return;
      const old = stage.querySelector('#scorm-interactive-layer');
      if (old) old.remove();
      const widgets = (meta && Array.isArray(meta.interactiveWidgets)) ? meta.interactiveWidgets : [];
      if (!widgets.length) return;

      const layer = document.createElement('div');
      layer.id = 'scorm-interactive-layer';
      layer.className = 'scorm-iw-layer';
      const sResp = widgetResponses[currentSlide] || (widgetResponses[currentSlide] = {});

      widgets.forEach(w => {
        const card = document.createElement('div');
        card.className = `iw-card iw-theme-${w.theme || 'light'}`;
        card.style.left = `${w.x}%`;
        card.style.top = `${w.y}%`;
        card.style.width = `${w.width}%`;
        card.addEventListener('click', (ev) => ev.stopPropagation());

        const resp = sResp[w.id] || { value: null, submitted: false, correct: false, attempts: 0 };

        if (w.title) {
          const tEl = document.createElement('div');
          tEl.className = 'iw-title';
          tEl.textContent = w.title;
          card.appendChild(tEl);
        }
        if (w.question) {
          const qEl = document.createElement('div');
          qEl.className = 'iw-question';
          qEl.textContent = w.question;
          card.appendChild(qEl);
        }

        const inputWrap = document.createElement('div');
        inputWrap.className = 'iw-inputs';

        if (w.type === 'mcq' || w.type === 'multi_select') {
          const isMulti = w.type === 'multi_select';
          const curArr = Array.isArray(resp.value) ? resp.value : [];
          (w.options || []).forEach(opt => {
            const lbl = document.createElement('label');
            lbl.className = 'iw-opt';
            const checked = isMulti ? curArr.indexOf(opt.id) !== -1 : resp.value === opt.id;
            if (checked) lbl.classList.add('is-checked');
            if (resp.submitted) {
              if (opt.isCorrect) lbl.classList.add('is-correct-opt');
              else if (checked) lbl.classList.add('is-wrong-opt');
            }
            const inp = document.createElement('input');
            inp.type = isMulti ? 'checkbox' : 'radio';
            inp.name = `scorm_iw_${currentSlide}_${w.id}`;
            inp.value = opt.id;
            inp.checked = checked;
            inp.onchange = () => {
              if (isMulti) {
                const prev = Array.isArray(resp.value) ? resp.value.slice() : [];
                resp.value = inp.checked ? [...prev, opt.id] : prev.filter(id => id !== opt.id);
              } else {
                resp.value = opt.id;
              }
              resp.submitted = false;
              sResp[w.id] = resp;
              renderExportInteractiveLayer(stage, meta);
            };
            const sp = document.createElement('span');
            sp.textContent = opt.text;
            lbl.appendChild(inp);
            lbl.appendChild(sp);
            inputWrap.appendChild(lbl);
          });
        } else if (w.type === 'dropdown') {
          const sel = document.createElement('select');
          sel.className = 'iw-select';
          const ph = document.createElement('option');
          ph.value = '';
          ph.textContent = w.placeholder || 'Select an option...';
          sel.appendChild(ph);
          (w.options || []).forEach(opt => {
            const o = document.createElement('option');
            o.value = opt.id;
            o.textContent = opt.text;
            if (resp.value === opt.id) o.selected = true;
            sel.appendChild(o);
          });
          sel.onchange = () => {
            resp.value = sel.value;
            resp.submitted = false;
            sResp[w.id] = resp;
          };
          inputWrap.appendChild(sel);
        } else if (w.type === 'fill_blank') {
          const inp = document.createElement('input');
          inp.type = 'text';
          inp.className = 'iw-text-input';
          inp.placeholder = w.placeholder || 'Type your answer...';
          inp.value = typeof resp.value === 'string' ? resp.value : '';
          inp.oninput = () => {
            resp.value = inp.value;
            resp.submitted = false;
            sResp[w.id] = resp;
          };
          inputWrap.appendChild(inp);
        } else if (w.type === 'matching') {
          const pairs = w.pairs || [];
          const matchChoices = pairs.map(p => p.match).filter(Boolean);
          const curMap = (resp.value && typeof resp.value === 'object') ? resp.value : {};
          pairs.forEach(pr => {
            const row = document.createElement('div');
            row.className = 'iw-match-row';
            const left = document.createElement('span');
            left.className = 'iw-match-prompt';
            left.textContent = pr.prompt;
            const sel = document.createElement('select');
            sel.className = 'iw-select iw-match-select';
            const ph = document.createElement('option');
            ph.value = '';
            ph.textContent = 'Match...';
            sel.appendChild(ph);
            matchChoices.forEach(mc => {
              const o = document.createElement('option');
              o.value = mc;
              o.textContent = mc;
              if (curMap[pr.id] === mc) o.selected = true;
              sel.appendChild(o);
            });
            sel.onchange = () => {
              const nextMap = Object.assign({}, (resp.value && typeof resp.value === 'object') ? resp.value : {});
              nextMap[pr.id] = sel.value;
              resp.value = nextMap;
              resp.submitted = false;
              sResp[w.id] = resp;
            };
            row.appendChild(left);
            row.appendChild(sel);
            inputWrap.appendChild(row);
          });
        }
        card.appendChild(inputWrap);

        const footer = document.createElement('div');
        footer.className = 'iw-footer';
        const submitBtn = document.createElement('button');
        submitBtn.type = 'button';
        submitBtn.className = 'iw-submit-btn';
        submitBtn.textContent = resp.submitted && !resp.correct ? 'Retry' : 'Submit';
        submitBtn.onclick = (ev) => {
          ev.stopPropagation();
          if (resp.submitted && !resp.correct) {
            resp.submitted = false;
            sResp[w.id] = resp;
            renderExportInteractiveLayer(stage, meta);
            return;
          }
          resp.attempts = (resp.attempts || 0) + 1;
          resp.correct = _gradeExportWidget(w, resp.value);
          resp.submitted = true;
          sResp[w.id] = resp;
          renderExportInteractiveLayer(stage, meta);
          if (typeof updateNextButtonGate === 'function') updateNextButtonGate();
          if (typeof reportScormProgress === 'function') reportScormProgress(currentSlide, totalSlides);
        };
        footer.appendChild(submitBtn);

        if (resp.submitted) {
          const fb = document.createElement('div');
          fb.className = `iw-feedback ${resp.correct ? 'is-ok' : 'is-err'}`;
          fb.textContent = resp.correct ? (w.feedbackCorrect || 'Correct!') : (w.feedbackIncorrect || 'Try again.');
          footer.appendChild(fb);
        }
        card.appendChild(footer);
        layer.appendChild(card);
      });

      stage.appendChild(layer);
    }

    function renderCurrentStep(smoothTransition = true) {
      const meta = slideMeta[currentSlide];
      const stage = document.getElementById('slide-dom-stage');
      const outStage = document.getElementById('slide-dom-outgoing');
      if (meta && meta.domHtml && stage) {
        if (mountedDomSlide !== currentSlide) {
          const hadPrev = (mountedDomSlide !== -1 && stage.innerHTML.trim().length > 0);
          if (hadPrev && outStage) {
            outStage.innerHTML = stage.innerHTML;
            outStage.style.width = stage.style.width;
            outStage.style.height = stage.style.height;
            outStage.style.transform = stage.style.transform;
          }
          mountedDomSlide = currentSlide;
          stage.style.visibility = 'hidden';
          stage.innerHTML = meta.domHtml;
          stage.querySelectorAll('img[data-img-key]').forEach(imgEl => {
            const key = imgEl.dataset.imgKey;
            if (imageData[key]) imgEl.src = imageData[key];
          });
          // Wire native shape & text hyperlinks
          stage.querySelectorAll('[data-href], [data-jump-slide], [data-jump-action]').forEach(el => {
            el.addEventListener('click', (ev) => {
              ev.stopPropagation();
              if (el.dataset.href) window.open(el.dataset.href, '_blank', 'noopener,noreferrer');
              else if (el.dataset.jumpSlide !== undefined) goToSlide(parseInt(el.dataset.jumpSlide, 10));
              else if (el.dataset.jumpAction === 'next') nextSlideDirect();
              else if (el.dataset.jumpAction === 'prev') prevSlideDirect();
              else if (el.dataset.jumpAction === 'first') goToSlide(0);
              else if (el.dataset.jumpAction === 'last') goToSlide(totalSlides - 1);
            });
          });
          // Wire click-to-reveal triggers directly on the DOM shapes
          Object.entries(meta.triggerMap || {}).forEach(([tid, interStepIdx]) => {
            const trigEl = stage.querySelector(`[data-shape-id="${tid}"]`);
            if (trigEl) {
              trigEl.style.cursor = 'pointer';
              trigEl.addEventListener('click', (ev) => {
                ev.stopPropagation();
                revealTrigger(interStepIdx);
              });
            }
          });
          // Wire embedded PPTX media control buttons (e.g. Sound on/off togglePause)
          Object.entries(meta.mediaControlTriggers || {}).forEach(([tid, actions]) => {
            const ctrlEl = stage.querySelector(`[data-shape-id="${tid}"]`);
            if (ctrlEl && Array.isArray(actions) && actions.length) {
              ctrlEl.classList.add('ppt-media-ctrl');
              ctrlEl.setAttribute('role', 'button');
              ctrlEl.setAttribute('tabindex', '0');
              ctrlEl.addEventListener('click', (ev) => {
                ev.stopPropagation();
                handleMediaControlTrigger(ctrlEl, actions, currentSlide);
              });
              ctrlEl.addEventListener('keydown', (ev) => {
                if (ev.key === 'Enter' || ev.key === ' ') {
                  ev.preventDefault();
                  ev.stopPropagation();
                  handleMediaControlTrigger(ctrlEl, actions, currentSlide);
                }
              });
            }
          });
          scaleDomStage();
          applyNativeDomAnimations(meta, false);
          renderExportInteractiveLayer(stage, meta);
          void stage.offsetHeight;
          stage.style.visibility = 'visible';
          if (hadPrev) {
            runDualSlideTransition(outStage, stage, meta.transition);
          }
        } else {
          applyNativeDomAnimations(meta, smoothTransition);
        }
      }
      const hotspotsContainer = document.getElementById('slide-hotspots-container');

      // Keep this slide's video element alive across animation steps so a step
      // change never restarts or blanks a video that is loaded or playing.
      const existingVideo = document.getElementById('slide-interactive-video');
      const keepVideo = (meta.hasVideo && existingVideo && existingVideo.dataset.slide === String(currentSlide)) ? existingVideo : null;
      if (hotspotsContainer) {
        Array.from(hotspotsContainer.childNodes).forEach(node => { if (node !== keepVideo) node.remove(); });
      }

      if (meta.hasVideo && !keepVideo && hotspotsContainer) {
        const v = createSlideVideo(meta, currentSlide);
        hotspotsContainer.appendChild(v);
        // Media the deck starts by itself (After / With Previous) starts on slide entry;
        // browsers may refuse sound without a gesture, then the viewer just presses play.
        if (meta.videoAutoplay) {
          try { const pr = v.play(); if (pr && pr.catch) pr.catch(() => {}); } catch (e) {}
        }
        if (v) {
          v.onplay = () => {
            isAutoPlaying = true;
            const playIcon  = document.getElementById('play-icon');
            const pauseIcon = document.getElementById('pause-icon');
            if (playIcon)  playIcon.style.display  = 'none';
            if (pauseIcon) pauseIcon.style.display = 'block';
          };
          v.onpause = () => {
            isAutoPlaying = false;
            const playIcon  = document.getElementById('play-icon');
            const pauseIcon = document.getElementById('pause-icon');
            if (playIcon)  playIcon.style.display  = 'block';
            if (pauseIcon) pauseIcon.style.display = 'none';
          };
          v.onended = () => {
            isAutoPlaying = false;
            const playIcon  = document.getElementById('play-icon');
            const pauseIcon = document.getElementById('pause-icon');
            if (playIcon)  playIcon.style.display  = 'block';
            if (pauseIcon) pauseIcon.style.display = 'none';
          };
        }
      }

      buildHotspots();
      updateNextButtonGate();
      playStepAudio(currentSlide, currentStep);
    }

    /* (Re)builds the clickable link areas for the current slide state. Called after every
       step and after every click-to-reveal, so links only exist while their shape is visible. */
    function buildHotspots() {
      const meta = slideMeta[currentSlide];
      const hotspotsContainer = document.getElementById('slide-hotspots-container');
      if (!meta || !hotspotsContainer) return;
      Array.from(hotspotsContainer.querySelectorAll('.hyperlink-hotspot')).forEach(n => n.remove());
      if (meta.hyperlinks && meta.hyperlinks.length > 0) {
        meta.hyperlinks.forEach(hl => {
          if (!hl.url && !hl.subAddress && (hl.jumpStepIndex === undefined || hl.jumpStepIndex === -1)) return;
          // Like PowerPoint: a link can only be clicked while its shape is on screen.
          if (!isLinkVisibleAtStep(hl, meta, currentStep)) return;

          const a = document.createElement('a');
          a.className = 'hyperlink-hotspot';
          a.style.position = 'absolute';
          // Small text links get a slightly larger, centred hit area so they are easy to click.
          const w = Math.max(hl.width, 3);
          const h = Math.max(hl.height, 4);
          a.style.left = (hl.left - (w - hl.width) / 2) + '%';
          a.style.top = (hl.top - (h - hl.height) / 2) + '%';
          a.style.width = w + '%';
          a.style.height = h + '%';
          a.style.zIndex = '100';
          a.style.cursor = 'pointer';
          a.style.display = 'block';

          if (hl.jumpStepIndex !== undefined && hl.jumpStepIndex !== null && hl.jumpStepIndex !== -1) {
            a.href = '#';
            a.title = 'Click to reveal';
            a.onclick = (e) => {
              e.preventDefault();
              e.stopPropagation();
              goToStep(hl.jumpStepIndex);
            };
          } else if (hl.url) {
            let targetUrl = hl.url;
            if (!targetUrl.startsWith('http://') && !targetUrl.startsWith('https://') && !targetUrl.startsWith('mailto:')) {
              targetUrl = 'https://' + targetUrl;
            }
            a.href = targetUrl;
            a.target = '_blank';
            a.rel = 'noopener noreferrer';
            a.title = hl.tooltip || ('Open link: ' + targetUrl);
          } else if (hl.subAddress) {
            const targetIdx = (typeof hl.jumpSlideIndex === 'number' && hl.jumpSlideIndex >= 0)
              ? hl.jumpSlideIndex : (parseInt(hl.subAddress, 10) - 1);
            a.href = '#';
            a.title = hl.tooltip || ('Go to slide ' + (targetIdx + 1));
            a.onclick = (e) => {
              e.preventDefault();
              e.stopPropagation();
              if (!isNaN(targetIdx)) { stopAutoPlay(); goToSlide(targetIdx); }
            };
          }

          a.addEventListener('click', (e) => {
            e.stopPropagation();
          });

          hotspotsContainer.appendChild(a);
        });
      }
    }

    /* Mirrors the step-image exporter: a link can be clicked only while its shape is on
       screen at the current build step, or (for content shown by a click-to-reveal) once
       that reveal has been made. */
    function isLinkVisibleAtStep(hl, meta, step) {
      const linearLimit = linearLimitOf(meta);
      if (hl.interactiveSteps && hl.interactiveSteps.length) {
        if (meta.interactiveOverlay) return hl.interactiveSteps.some(i => revealed.indexOf(i) !== -1);
        return hl.interactiveSteps.indexOf(step) !== -1;
      }
      const linearStep = step >= linearLimit ? linearLimit - 1 : step;
      if (hl.visibleAt && hl.visibleAt.length) {
        return !!hl.visibleAt[Math.min(linearStep, hl.visibleAt.length - 1)];
      }
      if (typeof hl.visibleFrom === 'number' && linearStep < hl.visibleFrom) return false;
      if (typeof hl.hiddenFrom === 'number' && hl.hiddenFrom >= 0 && linearStep >= hl.hiddenFrom) return false;
      return true;
    }

    /* ---- Click-to-reveal ------------------------------------------------------
       Each trigger's content is a transparent picture. Revealing a second trigger
       adds its picture on top; the first stays visible. Previous undoes the last one. */
    let revealed = [];   // interactive step indexes, in the order the viewer revealed them

    function renderOverlays(animate) {
      const box = document.getElementById('slide-overlays-container');
      if (!box) return;
      const meta = slideMeta[currentSlide];
      const wanted = (meta && meta.interactiveOverlay) ? revealed.slice() : [];
      Array.from(box.children).forEach(el => {
        if (wanted.indexOf(parseInt(el.dataset.step, 10)) === -1) el.remove();
      });
      wanted.forEach(idx => {
        if (box.querySelector('[data-step="' + idx + '"]')) return;
        const el = document.createElement('div');
        el.className = 'reveal-overlay';
        el.dataset.step = String(idx);
        const url = stepImageUrl(currentSlide, idx);
        el.style.backgroundImage = url ? 'url("' + url + '")' : 'none';
        box.appendChild(el);
        const slideAtStart = currentSlide;
        const show = () => {
          if (currentSlide !== slideAtStart || !el.parentNode) return;
          el.style.transition = animate ? ('opacity ' + stepFadeMs(meta, idx) + 'ms ease-in-out') : 'none';
          void el.offsetWidth;
          el.classList.add('shown');
        };
        if (isImageReady(url)) { show(); } else { preloadImage(url).then(show); }
      });
    }

    let _activeTrigStep = null;
    function revealTrigger(stepIdx) {
      const meta = slideMeta[currentSlide];
      if (!meta) return false;
      if (!(stepIdx >= linearLimitOf(meta) && stepIdx < meta.stepsCount)) return false;
      clearAutoStepTimer();
      cancelSlideAdvance();
      const idx = revealed.indexOf(stepIdx);
      if (idx !== -1) {
        revealed.splice(idx, 1);
        _activeTrigStep = null;
        applyNativeDomAnimations(meta, false);
        const stEl = document.getElementById('slide-dom-stage');
        if (stEl) void stEl.offsetWidth;
      }
      revealed.push(stepIdx);
      slideRevealedHistory[currentSlide] = revealed.slice();
      if (typeof saveScormSuspendData === 'function') saveScormSuspendData();
      _activeTrigStep = stepIdx;
      applyNativeDomAnimations(meta, true);
      _activeTrigStep = null;
      buildHotspots();
      updateNextButtonGate();
      if (currentSlide === totalSlides - 1 && isSlideInteractionComplete(currentSlide) && typeof reportScormProgress === 'function') {
        reportScormProgress(currentSlide, totalSlides);
      }
      playTriggerAudio(currentSlide, stepIdx);
      if (!isAutoPlaying) scheduleNextAutoStep();
      return true;
    }

    function goToStep(stepIdx) {
      if (revealTrigger(stepIdx)) return;
      clearAutoStepTimer();
      cancelSlideAdvance();
      const meta = slideMeta[currentSlide];
      if (meta && stepIdx >= 0 && stepIdx < meta.stepsCount) {
        currentStep = stepIdx;
        renderCurrentStep(true);
      }
    }

    function nextStep() {
      clearAutoStepTimer();
      cancelSlideAdvance();
      const meta = slideMeta[currentSlide];
      const linearLimit = linearLimitOf(meta);
      if (currentStep < linearLimit - 1) {
        let target = currentStep + 1;
        if (AUTO_ADVANCE_BUILD_STEPS && isAutoStepAt(meta, target)) {
          // The viewer moved on while automatic builds were still arriving: finish that
          // cascade now. It never skips a click step, and never skips the slide.
          while (target + 1 < linearLimit && isAutoStepAt(meta, target + 1)) target++;
        }
        currentStep = target;
        renderCurrentStep(true);
        if (!isAutoPlaying) {
          scheduleNextAutoStep();
        }
      } else {
        if (!isSlideInteractionComplete(currentSlide)) {
          updateNextButtonGate();
          if (parsed && parsed.w && typeof parsed.w === "object" && typeof widgetResponses === "object") {
            widgetResponses = parsed.w;
          }
          return;
        }
        goToSlide(currentSlide + 1, false);
      }
    }

    function prevStep() {
      clearAutoStepTimer();
      cancelSlideAdvance();
      if (revealed.length > 0) {
        // Undo the last click-to-reveal first
        revealed.pop();
        renderOverlays(true);
        buildHotspots();
        return;
      }
      const meta = slideMeta[currentSlide];
      const linearLimit = linearLimitOf(meta);
      if (currentStep >= linearLimit) {
        currentStep = linearLimit - 1;
        renderCurrentStep(true);
      } else if (currentStep > 0) {
        currentStep--;
        renderCurrentStep(true);
      } else if (currentSlide > 0) {
        goToSlide(currentSlide - 1, true);
      }
    }

    function nextSlideDirect() {
      if (!isSlideInteractionComplete(currentSlide)) {
        const meta = slideMeta[currentSlide];
        const linearLimit = linearLimitOf(meta);
        if (currentStep < linearLimit - 1 || slideProgressBasePct < 99.5) {
          stopAutoPlay();
          clearAutoStepTimer();
          seekSlideToPct(100);
        }
        updateNextButtonGate();
        return;
      }
      clearAutoStepTimer();
      goToSlide(currentSlide + 1, false);
    }
    
    function prevSlideDirect() {
      clearAutoStepTimer();
      goToSlide(currentSlide - 1, false);
    }

    function triggerAdvance() {
      const meta = slideMeta[currentSlide];
      if (meta && meta.hasVideo) {
        const slideVideo = document.getElementById('slide-interactive-video');
        if (slideVideo) {
          if (slideVideo.paused) slideVideo.play(); else slideVideo.pause();
        }
      } else if (meta && currentStep < linearLimitOf(meta) - 1) {
        stopAutoPlay();
        nextStep();
      }
    }

    function showResumePrompt(savedSlide) {
      const targetSlide = Math.max(0, Math.min(totalSlides - 1, Number(savedSlide) || 0));
      _resumePromptOpen = true;
      stopAutoPlay();
      stopAllAudio();
      clearAutoStepTimer();
      const existing = document.getElementById('scorm-resume-overlay');
      if (existing) existing.remove();
      const ov = document.createElement('div');
      ov.id = 'scorm-resume-overlay';
      ov.style.cssText = 'position:fixed;inset:0;z-index:9999;background:rgba(15,23,42,0.45);backdrop-filter:blur(6px);display:flex;align-items:center;justify-content:center;padding:16px;';
      ov.innerHTML = `<div style="background:#ffffff;color:#0f172a;border:1px solid #e2e8f0;border-radius:16px;padding:24px 26px;max-width:370px;width:100%;box-shadow:0 20px 50px rgba(15,23,42,0.18);font-family:inherit;text-align:center;">
        <div style="width:42px;height:42px;margin:0 auto 12px;border-radius:12px;background:#eff6ff;color:#2563eb;display:flex;align-items:center;justify-content:center;">
          <svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"><polygon points="5 3 19 12 5 21 5 3"/></svg>
        </div>
        <div style="font-size:16px;font-weight:700;color:#0f172a;margin-bottom:6px;">Resume where you left off?</div>
        <div style="font-size:13px;color:#475569;margin-bottom:20px;">You were on <strong style="color:#0f172a;">Page ${targetSlide + 1}</strong> of ${totalSlides}.</div>
        <div style="display:flex;gap:10px;">
          <button type="button" id="scorm-resume-no" style="flex:1;padding:9px 14px;border-radius:9px;border:1px solid #cbd5e1;background:#ffffff;color:#334155;font-size:13px;font-weight:600;cursor:pointer;">Start Over</button>
          <button type="button" id="scorm-resume-yes" style="flex:1;padding:9px 16px;border-radius:9px;border:none;background:linear-gradient(135deg,#2563eb,#0ea5e9);color:#ffffff;font-weight:600;font-size:13px;cursor:pointer;box-shadow:0 4px 12px rgba(37,99,235,0.28);">Resume</button>
        </div>
      </div>`;
      document.body.appendChild(ov);
      document.getElementById('scorm-resume-yes').onclick = () => {
        _resumePromptOpen = false;
        ov.remove();
        goToSlide(targetSlide);
        showPlayerToast(`resumed at page ${targetSlide + 1} / ${totalSlides}`);
      };
      document.getElementById('scorm-resume-no').onclick = () => {
        _resumePromptOpen = false;
        ov.remove();
        goToSlide(0);
      };
    }

    window.onload = function() {
      initVideoBlobUrls();
      initProgressBarScrubber();
      if (playerSettings) {
        const tocBtn = document.getElementById('toc-btn');
        const speedBtn = document.getElementById('speed-btn');
        if (tocBtn && playerSettings.showMenu === false) tocBtn.style.display = 'none';
        if (speedBtn && playerSettings.showSpeed) speedBtn.style.display = 'inline-flex';
      }
      const resumeMode = (playerSettings && playerSettings.resumeMode) || 'always';
      const savedSlide = (resumeMode === 'restart') ? 0 : ((typeof getScormBookmarkIndex === 'function') ? getScormBookmarkIndex() : 0);
      if (resumeMode === 'prompt' && savedSlide > 0) {
        goToSlide(0, false, true);
        showResumePrompt(savedSlide);
      } else {
        goToSlide(savedSlide);
        if (savedSlide > 0) {
          showPlayerToast(`resumed at page ${savedSlide + 1} / ${totalSlides}`);
        }
      }

      document.addEventListener('keydown', (e) => {
        if (_resumePromptOpen) return;
        const tag = (e.target && e.target.tagName) ? e.target.tagName.toUpperCase() : '';
        if (tag === 'INPUT' || tag === 'TEXTAREA' || tag === 'SELECT') return;
        if (e.key === ' ' || e.code === 'Space') {
          e.preventDefault();
          togglePlayPause();
        } else if (e.key === 'ArrowRight' || e.key === 'Enter') {
          e.preventDefault();
          manualNext();
        } else if (e.key === 'ArrowLeft' || e.key === 'Backspace') {
          e.preventDefault();
          manualPrev();
        } else if (e.key === 'PageDown') {
          e.preventDefault();
          nextSlideDirect();
        } else if (e.key === 'PageUp') {
          e.preventDefault();
          prevSlideDirect();
        } else if (e.key === 'Escape') {
          const dr = document.getElementById('toc-drawer');
          if (dr && dr.classList.contains('open')) toggleTocDrawer();
        } else if (e.key === 'm' || e.key === 'M') {
          toggleMute();
        }
      });
    };
  </script>
</body>
</html>'''

    html_content = html_template.replace("__PPTX_NAME__", pptx_name)
    html_content = html_content.replace("__NUM_SLIDES__", str(len(slide_meta_list)))
    html_content = html_content.replace("__SLIDE_META_JSON__", js_safe_json(slide_meta_list))
    html_content = html_content.replace("__VIDEO_DATA_JSON__", js_safe_json(clean_videos))
    html_content = html_content.replace("__IMAGE_DATA_JSON__", js_safe_json(image_data_obj))
    html_content = html_content.replace("__AUDIO_DATA_JSON__", js_safe_json(audio_data_obj))
    html_content = html_content.replace("__PLAYER_SETTINGS_JSON__", js_safe_json(player_settings))

    return html_content

def build_b2b_scorm_zip_package(pptx_name, html_content, output_zip_path, slide_meta_list=None, video_data_obj=None, scorm_version="2004", audio_data_obj=None, image_data_obj=None):
    """
    Builds the SCORM ZIP package (SCORM 2004 4th Edition by default, or SCORM 1.2):
    - Extracts embedded images, videos, and studio MP3s into 'media/' inside the ZIP.
    - Bundles zero-alert, cross-origin-safe SCORM 2004 / 1.2 adapter.
    - Generates compliant imsmanifest.xml with sequencing/mastery threshold and file enumeration.
    """
    if slide_meta_list is None:
        return False
    if video_data_obj is None:
        video_data_obj = {}
    if audio_data_obj is None:
        audio_data_obj = {}
    if image_data_obj is None:
        image_data_obj = video_data_obj.get("__images__", {}) if isinstance(video_data_obj, dict) else {}

    scorm_slides = copy.deepcopy(slide_meta_list)
    scorm_videos = {k: v for k, v in video_data_obj.items() if k not in ("__images__", "__audio__")}
    scorm_images = dict(image_data_obj)
    scorm_audios = dict(video_data_obj.get("__audio__", {}) or {}) if isinstance(video_data_obj, dict) else {}
    scorm_audios.update(audio_data_obj)
    file_entries = []

    def js_safe_json(data):
        s = json.dumps(data, ensure_ascii=False)
        return s.replace('<', '\\u003c').replace('>', '\\u003e').replace('&', '\\u0026')

    with zipfile.ZipFile(output_zip_path, 'w', zipfile.ZIP_DEFLATED) as zf:
        # 1. Extract slide PNGs into 'slides/' directory inside the zip
        for idx, slide in enumerate(scorm_slides):
            step_bgs = slide.get("stepBgs", [])
            new_step_bgs = []
            for s_idx, b64_img in enumerate(step_bgs):
                rel_path = f"slides/slide_{idx + 1}_step_{s_idx}.png"
                if b64_img:
                    raw_b64 = b64_img
                    if "," in raw_b64 and "base64" in raw_b64:
                        raw_b64 = raw_b64.split(",", 1)[1]
                    try:
                        img_bytes = base64.b64decode(raw_b64)
                        zf.writestr(rel_path, img_bytes)
                        file_entries.append(rel_path)
                    except Exception as e:
                        print(f"[SCORM] Warning decoding slide {idx + 1} step {s_idx}: {e}", flush=True)
                new_step_bgs.append(rel_path)

            slide["stepBgs"] = new_step_bgs
            slide["bg"] = new_step_bgs[0] if new_step_bgs else ""

        # 2. Extract media into 'media/'
        for v_key, b64_vid in list(scorm_videos.items()):
            if b64_vid:
                rel_v_path = f"media/{v_key}.mp4"
                raw_b64 = b64_vid
                if "," in raw_b64 and "base64" in raw_b64:
                    raw_b64 = raw_b64.split(",", 1)[1]
                try:
                    vid_bytes = base64.b64decode(raw_b64)
                    zf.writestr(rel_v_path, vid_bytes)
                    file_entries.append(rel_v_path)
                    scorm_videos[v_key] = rel_v_path
                except Exception as e:
                    print(f"[SCORM] Warning decoding video {v_key}: {e}", flush=True)
                    scorm_videos[v_key] = ""

        # 2b. Extract embedded images into 'media/'
        for i_key, b64_img in list(scorm_images.items()):
            if b64_img:
                ext = "png"
                if "image/jpeg" in b64_img or "image/jpg" in b64_img:
                    ext = "jpg"
                elif "image/svg" in b64_img:
                    ext = "svg"
                elif "image/gif" in b64_img:
                    ext = "gif"
                rel_i_path = f"media/{i_key}.{ext}"
                raw_b64 = b64_img.split(",", 1)[1] if ("," in b64_img and "base64" in b64_img) else b64_img
                try:
                    zf.writestr(rel_i_path, base64.b64decode(raw_b64))
                    file_entries.append(rel_i_path)
                    scorm_images[i_key] = rel_i_path
                except Exception as e:
                    print(f"[SCORM] Warning decoding image {i_key}: {e}", flush=True)
                    scorm_images[i_key] = ""

        # 2c. Extract studio & embedded PPTX audio into 'media/'
        for a_key, b64_aud in list(scorm_audios.items()):
            if b64_aud:
                a_ext = "mp3"
                hdr_low = b64_aud[:40].lower()
                if "audio/wav" in hdr_low or "audio/x-wav" in hdr_low:
                    a_ext = "wav"
                elif "audio/mp4" in hdr_low or "audio/m4a" in hdr_low or "audio/x-m4a" in hdr_low:
                    a_ext = "m4a"
                elif "audio/ogg" in hdr_low:
                    a_ext = "ogg"
                elif "audio/aac" in hdr_low:
                    a_ext = "aac"
                rel_a_path = f"media/{a_key}.{a_ext}"
                raw_b64 = b64_aud
                if "," in raw_b64 and "base64" in raw_b64:
                    raw_b64 = raw_b64.split(",", 1)[1]
                try:
                    aud_bytes = base64.b64decode(raw_b64)
                    zf.writestr(rel_a_path, aud_bytes)
                    file_entries.append(rel_a_path)
                    scorm_audios[a_key] = rel_a_path
                except Exception as e:
                    print(f"[SCORM] Warning decoding audio {a_key}: {e}", flush=True)
                    scorm_audios[a_key] = ""

        # 3. Assemble lightweight index.html
        scorm_html = html_content
        scorm_html = re.sub(
            r'const\s+slideMeta\s*=\s*\[.*?\];\s*const\s+videoData',
            lambda m: f'const slideMeta = {js_safe_json(scorm_slides)};\n    const videoData',
            scorm_html,
            flags=re.DOTALL
        )
        scorm_html = re.sub(
            r'const\s+videoData\s*=\s*\{.*?\};\s*const\s+videoUrls',
            lambda m: f'const videoData = {js_safe_json(scorm_videos)};\n    const videoUrls',
            scorm_html,
            flags=re.DOTALL
        )
        scorm_html = re.sub(
            r'const\s+imageData\s*=\s*\{.*?\};\s*const\s+playerSettings',
            lambda m: f'const imageData = {js_safe_json(scorm_images)};\n    const playerSettings',
            scorm_html,
            flags=re.DOTALL
        )
        scorm_html = re.sub(
            r'const\s+audioData\s*=\s*\{.*?\};\s*const\s+activeAudioPlayers',
            lambda m: f'const audioData = {js_safe_json(scorm_audios)};\n    const activeAudioPlayers',
            scorm_html,
            flags=re.DOTALL
        )

        # Inject modern, safe SCORM 2004 / 1.2 initialization before </head>
        scorm_tracking_script = '''  <script src="APIWrapper.js"></script>
  <script>
    var scormInitialized = false;
    var scormFinished = false;
    var scormCompleted = false;
    var scormSessionStartMs = Date.now();
    var scormVisitedSlides = new Set();

    function is2004() {
      return typeof getSCORMVersion === 'function' && getSCORMVersion() === "2004";
    }

    function _formatScormSessionTime(ms, use2004) {
      var totalSec = Math.max(0, Math.floor((ms || 0) / 1000));
      var h = Math.floor(totalSec / 3600);
      var m = Math.floor((totalSec % 3600) / 60);
      var s = totalSec % 60;
      if (use2004) return "PT" + h + "H" + m + "M" + s + "S";
      var pad = function(n) { return (n < 10 ? "0" : "") + n; };
      return pad(Math.min(9999, h)) + ":" + pad(m) + ":" + pad(s);
    }

    function _restoreScormSuspendData() {
      if (!scormInitialized) return;
      try {
        var raw = doLMSGetValue("cmi.suspend_data");
        if (!raw) return;
        if (raw.charAt(0) === "{") {
          var parsed = JSON.parse(raw);
          if (parsed && Array.isArray(parsed.v)) {
            parsed.v.forEach(function(idx) {
              var n = Number(idx);
              scormVisitedSlides.add(n);
              if (typeof visitedSlidesSet !== "undefined") visitedSlidesSet.add(n);
            });
          }
          if (parsed && parsed.r && typeof parsed.r === "object" && typeof slideRevealedHistory === "object") {
            Object.keys(parsed.r).forEach(function(k) {
              if (Array.isArray(parsed.r[k])) {
                slideRevealedHistory[k] = parsed.r[k].slice();
                if (typeof getSlideInteractionStatus === "function") getSlideInteractionStatus(Number(k));
              }
            });
          }
          if (parsed && parsed.w && typeof parsed.w === "object" && typeof widgetResponses === "object") {
            widgetResponses = parsed.w;
          }
          return;
        }
        raw.split(";").forEach(function(part) {
          if (part.indexOf("v=") === 0) {
            part.slice(2).split(",").forEach(function(s) {
              if (s !== "") {
                var n = Number(s);
                if (!isNaN(n)) {
                  scormVisitedSlides.add(n);
                  if (typeof visitedSlidesSet !== "undefined") visitedSlidesSet.add(n);
                }
              }
            });
          } else if (part.indexOf("r=") === 0 && typeof slideRevealedHistory === "object") {
            part.slice(2).split("|").forEach(function(entry) {
              var kv = entry.split(":");
              if (kv.length === 2 && kv[1]) {
                slideRevealedHistory[kv[0]] = kv[1].split(".").map(Number).filter(function(x) { return !isNaN(x); });
                if (typeof getSlideInteractionStatus === "function") getSlideInteractionStatus(Number(kv[0]));
              }
            });
          }
        });
      } catch(e) {}
    }

    function saveScormSuspendData() {
      if (!scormInitialized || scormFinished) return;
      try {
        var revObj = (typeof slideRevealedHistory === "object") ? slideRevealedHistory : {};
        var vPart = "v=" + Array.from(scormVisitedSlides).sort(function(a, b) { return a - b; }).join(",");
        var rParts = [];
        Object.keys(revObj).forEach(function(k) {
          if (Array.isArray(revObj[k]) && revObj[k].length) {
            rParts.push(k + ":" + revObj[k].join("."));
          }
        });
        var hasW = (typeof widgetResponses === "object" && Object.keys(widgetResponses).length > 0);
        var payload = hasW
          ? JSON.stringify({ v: Array.from(scormVisitedSlides), r: revObj, w: widgetResponses })
          : (rParts.length ? (vPart + ";r=" + rParts.join("|")) : vPart);
        if (payload.length > 3950) {
          payload = rParts.length ? (vPart + ";r=" + rParts.join("|")) : vPart;
        }
        if (payload.length > 3950) payload = vPart;
        doLMSSetValue("cmi.suspend_data", payload);
      } catch(e) {}
    }

    function getScormBookmarkIndex() {
      if (!scormInitialized) initScorm();
      if (!scormInitialized) return 0;
      try {
        var raw = is2004() ? doLMSGetValue("cmi.location") : doLMSGetValue("cmi.core.lesson_location");
        var n = parseInt(raw, 10);
        if (!isNaN(n) && n >= 1 && n <= totalSlides) return n - 1;
      } catch(e) {}
      return 0;
    }

    function initScorm() {
      if (scormInitialized) return;
      try {
        if (typeof doLMSInitialize === 'function') {
          var res = doLMSInitialize();
          if (res === "true" || res === true) {
            scormInitialized = true;
            scormSessionStartMs = Date.now();
            try {
              if (is2004()) {
                var cur = doLMSGetValue("cmi.completion_status");
                if (cur !== "completed") {
                  doLMSSetValue("cmi.completion_status", "incomplete");
                  doLMSSetValue("cmi.exit", "suspend");
                } else {
                  scormCompleted = true;
                }
              } else {
                var cur12 = doLMSGetValue("cmi.core.lesson_status");
                if (cur12 === "completed" || cur12 === "passed") {
                  scormCompleted = true;
                } else {
                  doLMSSetValue("cmi.core.lesson_status", "incomplete");
                  doLMSSetValue("cmi.core.exit", "suspend");
                }
              }
              _restoreScormSuspendData();
              doLMSCommit();
            } catch(e) {}
          }
        }
      } catch(e) {
        console.warn("[SCORM] init error:", e);
      }
    }

    function _isCourseCompleteForSlide(slideIndex, totalSlides) {
      var interactionOk = (typeof isSlideInteractionComplete !== 'function' || isSlideInteractionComplete(slideIndex));
      if (!interactionOk) return false;
      return scormVisitedSlides.size >= totalSlides;
    }

    function reportScormProgress(slideIndex, totalSlides) {
      if (!scormInitialized || scormFinished) return;
      try {
        scormVisitedSlides.add(Number(slideIndex));
        var progressRatio = Math.min(1, Math.max(0, scormVisitedSlides.size / Math.max(1, totalSlides)));
        var quizScore = (typeof getExportQuizScore === "function") ? getExportQuizScore() : null;
        var scoreRatio = quizScore ? quizScore.ratio : progressRatio;
        var pct = quizScore ? quizScore.pct : Math.min(100, Math.max(0, Math.round(progressRatio * 100)));
        var shouldReportScore = !!(typeof playerSettings === "object" && playerSettings && playerSettings.reportScore);
        var doneCourse = _isCourseCompleteForSlide(slideIndex, totalSlides);
        if (is2004()) {
          doLMSSetValue("cmi.location", String(slideIndex + 1));
          doLMSSetValue("cmi.progress_measure", progressRatio.toFixed(4));
          if (shouldReportScore) {
            doLMSSetValue("cmi.score.raw", pct.toString());
            doLMSSetValue("cmi.score.min", "0");
            doLMSSetValue("cmi.score.max", "100");
            doLMSSetValue("cmi.score.scaled", scoreRatio.toFixed(4));
          }
          if (doneCourse) {
            scormCompleted = true;
            doLMSSetValue("cmi.completion_status", "completed");
            if (shouldReportScore) doLMSSetValue("cmi.success_status", (!quizScore || pct >= 70) ? "passed" : "failed");
            doLMSSetValue("cmi.exit", "normal");
          }
        } else {
          doLMSSetValue("cmi.core.lesson_location", String(slideIndex + 1));
          if (shouldReportScore) {
            doLMSSetValue("cmi.core.score.raw", pct.toString());
            doLMSSetValue("cmi.core.score.min", "0");
            doLMSSetValue("cmi.core.score.max", "100");
          }
          if (doneCourse) {
            scormCompleted = true;
            doLMSSetValue("cmi.core.lesson_status", "completed");
            doLMSSetValue("cmi.core.exit", "");
          }
        }
        saveScormSuspendData();
        doLMSCommit();
      } catch(e) {
        console.warn("[SCORM] progress error:", e);
      }
    }

    function finishScorm() {
      if (!scormInitialized || scormFinished) return;
      scormFinished = true;
      try {
        var elapsed = Date.now() - scormSessionStartMs;
        saveScormSuspendData();
        if (is2004()) {
          doLMSSetValue("cmi.session_time", _formatScormSessionTime(elapsed, true));
          if (scormCompleted) {
            doLMSSetValue("cmi.completion_status", "completed");
            if (typeof playerSettings === "object" && playerSettings && playerSettings.reportScore) {
              doLMSSetValue("cmi.success_status", "passed");
            }
            doLMSSetValue("cmi.exit", "normal");
          } else {
            doLMSSetValue("cmi.exit", "suspend");
          }
        } else {
          doLMSSetValue("cmi.core.session_time", _formatScormSessionTime(elapsed, false));
          if (scormCompleted) {
            doLMSSetValue("cmi.core.lesson_status", "completed");
            doLMSSetValue("cmi.core.exit", "");
          } else {
            doLMSSetValue("cmi.core.lesson_status", "incomplete");
            doLMSSetValue("cmi.core.exit", "suspend");
          }
        }
        doLMSCommit();
        doLMSFinish();
      } catch(e) {
        console.warn("[SCORM] finish error:", e);
      }
    }

    if (document.readyState === 'complete') {
      initScorm();
    } else {
      window.addEventListener('load', initScorm);
    }
    window.addEventListener('pagehide', finishScorm);
    window.addEventListener('beforeunload', finishScorm);
    window.addEventListener('unload', finishScorm);
  </script>
</head>'''

        scorm_html = scorm_html.replace('</head>', scorm_tracking_script)
        zf.writestr("index.html", scorm_html)
        file_entries.insert(0, "index.html")

        # 4. Write APIWrapper.js
        zf.writestr("APIWrapper.js", MODERN_API_WRAPPER_JS)
        file_entries.insert(1, "APIWrapper.js")

        # 5. Package XSD Schemas (for SCORM 1.2)
        if scorm_version == "1.2":
            schema_dirs = [
                os.path.join(ENGINE_DIR, "schemas"),
                os.path.join(os.path.dirname(os.path.abspath(__file__)), "schemas"),
                os.path.join(ENGINE_DIR, "..", "desktop_app", "schemas")
            ]
            active_schema_dir = next((d for d in schema_dirs if os.path.exists(d)), None)
            xsd_list = ["adlcp_rootv1p2.xsd", "imscp_rootv1p1p2.xsd", "imsmd_rootv1p2p1.xsd", "ims_xml.xsd"]
            for xsd in xsd_list:
                if active_schema_dir:
                    xpath = os.path.join(active_schema_dir, xsd)
                    if os.path.exists(xpath):
                        zf.write(xpath, xsd)
                        file_entries.append(xsd)

        # 6. Generate imsmanifest.xml (SCORM 2004 4th Edition or SCORM 1.2)
        safe_id = "".join([c if c.isalnum() else "_" for c in pptx_name])
        clean_title = pptx_name.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
        files_xml_lines = "\n".join([f'      <file href="{f}"/>' for f in file_entries])

        if scorm_version == "2004":
            schema_dirs = [
                os.path.join(ENGINE_DIR, "schemas", "2004"),
                os.path.join(ENGINE_DIR, "schemas"),
                os.path.join(os.path.dirname(os.path.abspath(__file__)), "schemas", "2004"),
                os.path.join(os.path.dirname(os.path.abspath(__file__)), "schemas"),
            ]
            has_2004_xsds = False
            xsd_2004 = ["imscp_v1p1.xsd", "adlcp_v1p3.xsd", "adlseq_v1p3.xsd", "adlnav_v1p3.xsd", "imsss_v1p0.xsd"]
            active_2004_dir = next((d for d in schema_dirs if os.path.exists(d) and all(os.path.exists(os.path.join(d, x)) for x in xsd_2004)), None)
            if active_2004_dir:
                has_2004_xsds = True
                for xsd in xsd_2004:
                    zf.write(os.path.join(active_2004_dir, xsd), xsd)
                    file_entries.append(xsd)
                files_xml_lines = "\n".join([f'      <file href="{f}"/>' for f in file_entries])
            schema_loc_attr = (
                '\n          xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"'
                '\n          xsi:schemaLocation="http://www.imsglobal.org/xsd/imscp_v1p1 imscp_v1p1.xsd http://www.adlnet.org/xsd/adlcp_v1p3 adlcp_v1p3.xsd http://www.adlnet.org/xsd/adlseq_v1p3 adlseq_v1p3.xsd http://www.adlnet.org/xsd/adlnav_v1p3 adlnav_v1p3.xsd http://www.imsglobal.org/xsd/imsss imsss_v1p0.xsd"'
            ) if has_2004_xsds else ""
            manifest_xml = f'''<?xml version="1.0" encoding="UTF-8"?>
<manifest identifier="manifest_{safe_id}" version="1.0"
          xmlns="http://www.imsglobal.org/xsd/imscp_v1p1"
          xmlns:adlcp="http://www.adlnet.org/xsd/adlcp_v1p3"
          xmlns:adlseq="http://www.adlnet.org/xsd/adlseq_v1p3"
          xmlns:adlnav="http://www.adlnet.org/xsd/adlnav_v1p3"
          xmlns:imsss="http://www.imsglobal.org/xsd/imsss"{schema_loc_attr}>
  <metadata>
    <schema>ADL SCORM</schema>
    <schemaversion>2004 4th Edition</schemaversion>
  </metadata>
  <organizations default="org_default">
    <organization identifier="org_default">
      <title>{clean_title}</title>
      <item identifier="item_1" identifierref="res_1">
        <title>{clean_title}</title>
      </item>
    </organization>
  </organizations>
  <resources>
    <resource identifier="res_1" type="webcontent" adlcp:scormType="sco" href="index.html">
{files_xml_lines}
    </resource>
  </resources>
</manifest>'''
        else:
            manifest_xml = f'''<?xml version="1.0" encoding="UTF-8"?>
<manifest identifier="manifest_{safe_id}" version="1.1"
          xmlns="http://www.imsproject.org/xsd/imscp_rootv1p1p2"
          xmlns:adlcp="http://www.adlnet.org/xsd/adlcp_rootv1p2"
          xmlns:imsmd="http://www.imsglobal.org/xsd/imsmd_rootv1p2p1"
          xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"
          xsi:schemaLocation="http://www.imsproject.org/xsd/imscp_rootv1p1p2 imscp_rootv1p1p2.xsd http://www.imsglobal.org/xsd/imsmd_rootv1p2p1 imsmd_rootv1p2p1.xsd http://www.adlnet.org/xsd/adlcp_rootv1p2 adlcp_rootv1p2.xsd">
  <metadata>
    <schema>ADL SCORM</schema>
    <schemaversion>1.2</schemaversion>
  </metadata>
  <organizations default="org_default">
    <organization identifier="org_default" structure="hierarchical">
      <title>{clean_title}</title>
      <item identifier="item_1" identifierref="res_1">
        <title>{clean_title}</title>
      </item>
    </organization>
  </organizations>
  <resources>
    <resource identifier="res_1" type="webcontent" adlcp:scormtype="sco" href="index.html">
{files_xml_lines}
    </resource>
  </resources>
</manifest>'''

        zf.writestr("imsmanifest.xml", manifest_xml)

    return True

def convert_b2b_pptx(pptx_file_path, output_dir=None, status_callback=None):
    """
    Main conversion entrypoint for B2B presentations:
    1. Parses multi-wave progressive animation timeline & delay intervals.
    2. Extracts facilitator/speaker notes for learner retention.
    3. Extracts interactive slide-to-slide jump hyperlinks.
    4. Extracts embedded media.
    5. Runs PowerShell COM to export 1920x1080 Full HD PNGs for all progressive steps.
    6. Assembles standalone interactive HTML deck and outputs metadata for SCORM export.
    """
    def log(msg):
        if status_callback:
            status_callback(msg)

    pptx_name = os.path.splitext(os.path.basename(pptx_file_path))[0]
    if not output_dir:
        output_dir = os.path.dirname(os.path.abspath(pptx_file_path))
    os.makedirs(output_dir, exist_ok=True)

    log("Analyzing multi-wave animation timeline & delay pacing...")
    anim_info = parse_b2b_slide_animations(pptx_file_path)

    log("Extracting facilitator speaker notes...")
    notes = extract_b2b_notes(pptx_file_path)

    log("Extracting interactive slide jump hotspots...")
    hyperlinks = extract_b2b_hyperlinks(pptx_file_path, anim_info=anim_info)

    log("Extracting embedded media assets...")
    media = extract_b2b_media(pptx_file_path)

    log("Scanning presentation structure and detecting slide video elements...")
    slide_videos = extract_b2b_slide_videos(pptx_file_path)

    log("Extracting embedded slide audio & play/pause triggers...")
    slide_audio_map, embedded_audio_data = extract_b2b_slide_audio(pptx_file_path)
    # Remove raw audio keys from video dict so SCORM video export stays clean
    for _ak in list(embedded_audio_data.keys()):
        if isinstance(media, dict) and _ak in media:
            del media[_ak]

    log("Rendering slides to native HTML/CSS/SVG DOM...")
    from native_renderer import render_pptx_to_native_dom
    from pptx import Presentation as _PptxPres
    slide_w_px, slide_h_px, slides_html_list, image_data_obj = render_pptx_to_native_dom(pptx_file_path)

    # Extract readable labels for interactive click-to-reveal trigger shapes (including grouped/overlapping text)
    _prs_labels = _PptxPres(pptx_file_path)
    _shape_labels_by_slide = []
    _shape_texts_by_slide = []
    _shape_boxes_by_slide = []

    def _collect_shape_info(shapes_iter, texts_out, boxes_out, names_out):
        for _sh in shapes_iter:
            try:
                sid = str(_sh.shape_id)
                names_out[sid] = getattr(_sh, "name", "") or ""
                txt = ""
                if getattr(_sh, "has_text_frame", False) and (_sh.text or "").strip():
                    txt = " ".join(ln.strip() for ln in _sh.text.strip().splitlines() if ln.strip())[:48]
                if txt:
                    texts_out[sid] = txt
                l = getattr(_sh, "left", None)
                t = getattr(_sh, "top", None)
                w = getattr(_sh, "width", None)
                h = getattr(_sh, "height", None)
                if None not in (l, t, w, h):
                    boxes_out[sid] = (l, t, l + w, t + h)
                if hasattr(_sh, "shapes"):
                    _collect_shape_info(_sh.shapes, texts_out, boxes_out, names_out)
            except Exception:
                pass

    for _s in _prs_labels.slides:
        _texts, _boxes, _names = {}, {}, {}
        _collect_shape_info(_s.shapes, _texts, _boxes, _names)
        _lbls = {}
        for sid, nm in _names.items():
            if sid in _texts:
                _lbls[sid] = _texts[sid]
            elif sid in _boxes:
                bl, bt, br, bb = _boxes[sid]
                cx, cy = (bl + br) / 2, (bt + bb) / 2
                # Find any overlapping text shape whose center lies inside this hitbox (e.g. transparent overlay)
                hit_txt = next(
                    (t for osid, t in _texts.items()
                     if osid in _boxes and _boxes[osid][0] <= cx <= _boxes[osid][2] and _boxes[osid][1] <= cy <= _boxes[osid][3]),
                    None,
                )
                _lbls[sid] = hit_txt or nm or f"Item {sid}"
            else:
                _lbls[sid] = nm or f"Item {sid}"
        _shape_labels_by_slide.append(_lbls)
        _shape_texts_by_slide.append(_texts)
        _shape_boxes_by_slide.append(_boxes)

    log("Building slide metadata models...")
    slide_meta_list = []
    for idx in range(len(anim_info)):
        s_anim = anim_info[idx]
        tot_steps = s_anim['total_steps']
        v_info = slide_videos.get(idx, {'hasVideo': False, 'videoKey': '', 'left': 0, 'top': 0, 'width': 100, 'height': 100})

        _trig_map = s_anim.get('trigger_map', {})
        _lbl_src = _shape_labels_by_slide[idx] if idx < len(_shape_labels_by_slide) else {}
        _txt_src = _shape_texts_by_slide[idx] if idx < len(_shape_texts_by_slide) else {}
        _inter_eff = s_anim.get('interactive_effects', {}) or {}
        _trig_labels = {}
        for tid in _trig_map:
            lbl = _lbl_src.get(str(tid), f"Item {tid}")
            if str(tid) not in _txt_src:
                # If trigger hitbox had no overlapping text, fallback to first text-bearing target it reveals
                for eff in _inter_eff.get(str(tid), []):
                    t_txt = _txt_src.get(str(eff[0]))
                    if t_txt:
                        lbl = t_txt
                        break
            _trig_labels[tid] = lbl

        slide_meta_list.append({
            "index": idx,
            "domHtml": slides_html_list[idx] if idx < len(slides_html_list) else "",
            "slideWidth": slide_w_px,
            "slideHeight": slide_h_px,
            "animWaves": s_anim.get('waves', []),
            "interactiveEffects": s_anim.get('interactive_effects', {}),
            "triggerMap": _trig_map,
            "triggerLabels": _trig_labels,
            "mediaControlTriggers": slide_audio_map.get(idx, {}).get('mediaControlTriggers', {}),
            "audioCues": slide_audio_map.get(idx, {}).get('audioCues', []),
            "transition": s_anim.get('transition', {'type': 'none', 'dur': 600}),
            "hasVideo": v_info.get('hasVideo', False),
            "stepsCount": tot_steps,
            "linearStepsCount": s_anim.get('linear_steps_count', tot_steps),
            "stepDelays": s_anim.get('step_delays', [0] * tot_steps),
            "stepTriggers": s_anim.get('step_triggers', ['auto'] * tot_steps),
            "stepIntervals": s_anim.get('step_intervals', [650] * tot_steps),
            "stepDurations": s_anim.get('step_durations', [400] * tot_steps),
            "interactiveOverlay": bool(s_anim.get('trigger_map')),
            "advanceAfterMs": int(s_anim.get('advance_after_ms', 0) or 0),
            "advanceOnClick": bool(s_anim.get('advance_on_click', True)),
            "videoAutoplay": bool(s_anim.get('media_autoplay', False)) and bool(v_info.get('hasVideo', False)),
            "bg": "",
            "stepBgs": [],
            "videoKey": v_info.get('videoKey', ''),
            "left": v_info.get('left', 0),
            "top": v_info.get('top', 0),
            "width": v_info.get('width', 100),
            "height": v_info.get('height', 100),
            "notes": notes[idx] if idx < len(notes) else "",
            "hyperlinks": hyperlinks[idx] if idx < len(hyperlinks) else []
        })

    if isinstance(media, dict):
        media["__images__"] = image_data_obj
        if embedded_audio_data:
            media["__audio__"] = embedded_audio_data

    log("Generating standalone interactive HTML presentation...")
    html_content = generate_b2b_html(
        pptx_name,
        slide_meta_list,
        video_data_obj=media,
        audio_data_obj=embedded_audio_data,
        image_data_obj=image_data_obj,
    )

    output_html_path = os.path.join(output_dir, f"{pptx_name}.html")
    with open(output_html_path, "w", encoding="utf-8") as f:
        f.write(html_content)

    log(f"Conversion complete! Standalone HTML created: {output_html_path}")
    return output_html_path, slide_meta_list, media
