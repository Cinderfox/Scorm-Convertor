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

try:
    import win32com.client
    HAS_WIN32COM = True
except ImportError:
    HAS_WIN32COM = False

def get_no_window_kwargs():
    kwargs = {}
    if os.name == 'nt':
        kwargs['creationflags'] = subprocess.CREATE_NO_WINDOW
    return kwargs

def cleanup_orphan_powerpoint():
    """Clean up hanging background PowerPoint COM processes on Windows."""
    try:
        if os.name == 'nt':
            subprocess.run(
                ["powershell", "-Command", "Get-Process POWERPNT -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue"],
                capture_output=True,
                text=True,
                **get_no_window_kwargs()
            )
    except Exception:
        pass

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
B2B_MAX_INTERACTIVE_PER_SLIDE = 24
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


def _xml_effects_in(container):
    """Effects (document order) under a main sequence / interactive sequence node."""
    out = []
    for c in container.iter('{%s}cTn' % _NS_P):
        preset_class = c.attrib.get('presetClass')
        if not preset_class:
            continue
        preset_id = c.attrib.get('presetID', '')
        preset_subtype = c.attrib.get('presetSubtype', '')
        node_type = c.attrib.get('nodeType', '')
        trig = 'click' if node_type == 'clickEffect' else ('after' if node_type == 'afterEffect' else 'with')
        sids = []
        prg = None
        for s in c.iter('{%s}spTgt' % _NS_P):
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
        if not sids:
            continue
        cond = c.find('p:stCondLst/p:cond', _PNS)
        delay = _to_ms(cond.attrib.get('delay')) if cond is not None else 0
        dur = 0
        for d in c.iter('{%s}cTn' % _NS_P):
            if d is c:
                continue
            v = d.attrib.get('dur')
            if v and v.isdigit():
                dur = max(dur, int(v))
        path = None
        for am in c.iter('{%s}animMotion' % _NS_P):
            path = _parse_motion_path_end(am.attrib.get('path'))
            if path:
                break
        try:
            sid = int(sids[0])
        except ValueError:
            continue
        ops = _extract_smil_ops(c)
        iter_info = None
        it_el = c.find('.//p:iterate', _PNS)
        if it_el is not None and it_el.attrib.get('type') in ('wd', 'lt'):
            step_ms = 50
            pct_el = it_el.find('p:tmPct', _PNS)
            abs_el = it_el.find('p:tmAbs', _PNS)
            if abs_el is not None and abs_el.attrib.get('val', '').isdigit():
                step_ms = int(abs_el.attrib['val'])
            elif pct_el is not None and pct_el.attrib.get('val', '').isdigit():
                step_ms = max(20, int(round((dur or 400) * int(pct_el.attrib['val']) / 100000.0)))
            iter_info = {'type': it_el.attrib['type'], 'stepMs': step_ms}
        out.append({'sid': sid, 'trig': trig, 'delay': delay, 'dur': dur or 400,
                    'kind': _norm_effect_kind(preset_class), 'path': path,
                    'preset': _map_ppt_preset(preset_class, preset_id, preset_subtype),
                    'media': preset_class == 'mediacall',
                    'ops': ops, 'prg': prg, 'iter': iter_info})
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
        effs = [(e['sid'], e['kind'] == 'exit', e['kind'], e['path'], e.get('preset', 'fade'), e.get('dur', 400), e.get('ops', []), e.get('prg'), e.get('iter'))
                for e in item.get('effects', []) if not e.get('media')]
        if effs:
            interactive_effects.setdefault(str(trig_id), []).extend(effs)
    if len(interactive_effects) > B2B_MAX_INTERACTIVE_PER_SLIDE:
        _b2b_log(f"A slide has {len(interactive_effects)} click-to-reveal triggers; only the first "
                 f"{B2B_MAX_INTERACTIVE_PER_SLIDE} are kept.")
        interactive_effects = dict(list(interactive_effects.items())[:B2B_MAX_INTERACTIVE_PER_SLIDE])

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


def _com_is_media(shape):
    # msoMedia = 16: embedded video / audio. Their play / pause triggers are not visual
    # build steps; treating them as steps hides the video and adds dead clicks.
    try:
        return shape.Type == 16
    except Exception:
        return False


def _com_effect(eff, xml_effect=None):
    """One PowerPoint COM effect as a neutral effect dict (None when it must be skipped)."""
    if _com_is_media(eff.Shape):
        return None
    trig_type = eff.Timing.TriggerType
    trig = 'click' if trig_type == 1 else ('after' if trig_type == 3 else 'with')
    try:
        delay = max(0, int(round(float(eff.Timing.TriggerDelayTime) * 1000)))
    except Exception:
        delay = 0
    try:
        dur = max(0, int(round(float(eff.Timing.Duration) * 1000)))
    except Exception:
        dur = 500
    try:
        is_exit = bool(eff.Exit)
    except Exception:
        is_exit = False
    kind = 'exit' if is_exit else 'entr'
    path = None
    if xml_effect is not None:
        # Entrance / exit come from COM; motion, emphasis and other kinds from the XML.
        if xml_effect['kind'] in ('path', 'emph', 'other'):
            kind = xml_effect['kind']
        path = xml_effect.get('path')
    return {'sid': int(eff.Shape.Id), 'trig': trig, 'delay': delay, 'dur': dur,
            'kind': kind, 'path': path, 'media': False}


def _aligned_xml_effects(com_seq, xml_effects):
    """The XML effects when they line up one-to-one with a COM sequence, else None."""
    try:
        if xml_effects is None or len(xml_effects) != com_seq.Count:
            return None
        for j in range(1, com_seq.Count + 1):
            if int(com_seq(j).Shape.Id) != int(xml_effects[j - 1]['sid']):
                return None
        return xml_effects
    except Exception:
        return None


def analyze_b2b_timeline_com(pptx_file_path, xml_flows=None, xml_info=None):
    """
    Direct PowerPoint COM animation timeline inspector. Reads each slide's real effect
    triggers, delays and durations (and its interactive click-to-reveal sequences) and
    builds the step flow. A slide that cannot be analysed falls back to the flow parsed
    from the XML instead of failing the whole conversion.
    """
    xml_flows = xml_flows or {}
    xml_info = xml_info or {}
    cleanup_orphan_powerpoint()
    abs_path = os.path.abspath(pptx_file_path)
    ppt = win32com.client.Dispatch("PowerPoint.Application")
    try:
        ppt.Visible = True
    except Exception:
        pass

    pres = ppt.Presentations.Open(abs_path, True, False, False)
    anim_info = {}
    try:
        slide_w_pts = float(pres.PageSetup.SlideWidth)
        slide_h_pts = float(pres.PageSetup.SlideHeight)
        for i in range(1, pres.Slides.Count + 1):
            s_idx = i - 1
            flow = xml_flows.get(s_idx) or {}
            try:
                slide = pres.Slides(i)
                seq = slide.TimeLine.MainSequence
                aligned = _aligned_xml_effects(seq, flow.get('main'))
                if aligned is None and seq.Count and flow.get('main') is not None:
                    _b2b_log(f"Slide {i}: PowerPoint and XML effect lists differ; "
                             f"motion paths / emphasis on this slide are treated as plain steps.")
                main_effects = []
                for j in range(1, seq.Count + 1):
                    eff = _com_effect(seq(j), aligned[j - 1] if aligned else None)
                    if eff is not None:
                        main_effects.append(eff)

                interactive = []
                xml_inter = flow.get('interactive') or []
                for k in range(1, slide.TimeLine.InteractiveSequences.Count + 1):
                    iseq = slide.TimeLine.InteractiveSequences(k)
                    if iseq.Count <= 0 or not iseq(1).Timing.TriggerShape:
                        continue
                    trig_id = str(iseq(1).Timing.TriggerShape.Id)
                    xml_effs = None
                    if k - 1 < len(xml_inter) and str(xml_inter[k - 1].get('trigger')) == trig_id \
                            and len(xml_inter[k - 1]['effects']) == iseq.Count:
                        xml_effs = xml_inter[k - 1]['effects']
                    effects = []
                    for m in range(1, iseq.Count + 1):
                        eff = _com_effect(iseq(m), xml_effs[m - 1] if xml_effs else None)
                        if eff is not None:
                            effects.append(eff)
                    interactive.append({'trigger': trig_id, 'effects': effects})

                anim_info[s_idx] = _assemble_anim_info(
                    main_effects, interactive, extras=flow,
                    text_link_bounds=_collect_text_link_bounds_com(slide, slide_w_pts, slide_h_pts))
            except Exception as e:
                _b2b_log(f"Slide {i}: PowerPoint timeline analysis failed ({e}); "
                         f"using the flow read from the file instead.")
                anim_info[s_idx] = xml_info.get(s_idx) or _assemble_anim_info([], [], extras=flow)
    finally:
        try:
            pres.Close()
            ppt.Quit()
        except Exception:
            pass
        cleanup_orphan_powerpoint()

    return anim_info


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


def _collect_text_link_bounds_com(slide, slide_w, slide_h):
    """
    Measures (via PowerPoint COM) the exact on-slide box of every hyperlinked word
    run, including text inside groups and table cells. Values are % of slide size.
    """
    found = []

    def scan_text(text_range, owner_id):
        try:
            run_count = text_range.Runs().Count
        except Exception:
            return
        for r in range(1, run_count + 1):
            try:
                run = text_range.Runs(r)
                addr = sub = ''
                try:
                    link = run.ActionSettings.Item(1).Hyperlink
                    addr = link.Address or ''
                    sub = link.SubAddress or ''
                except Exception:
                    pass
                if not addr and not sub:
                    continue
                bw, bh = float(run.BoundWidth), float(run.BoundHeight)
                if bw <= 0 or bh <= 0:
                    continue
                found.append({
                    'shapeId': owner_id,
                    'address': addr,
                    'subAddress': sub,
                    'left': float(run.BoundLeft) / slide_w * 100,
                    'top': float(run.BoundTop) / slide_h * 100,
                    'width': bw / slide_w * 100,
                    'height': bh / slide_h * 100,
                })
            except Exception:
                continue

    def walk(shape):
        try:
            sid = shape.Id
        except Exception:
            return
        try:
            if shape.Type == 6:  # msoGroup
                items = shape.GroupItems
                for k in range(1, items.Count + 1):
                    walk(items.Item(k))
                return
        except Exception:
            pass
        try:
            if shape.HasTable:
                tbl = shape.Table
                for rr in range(1, tbl.Rows.Count + 1):
                    for cc in range(1, tbl.Columns.Count + 1):
                        try:
                            scan_text(tbl.Cell(rr, cc).Shape.TextFrame.TextRange, sid)
                        except Exception:
                            pass
                return
        except Exception:
            pass
        try:
            if shape.HasTextFrame and shape.TextFrame.HasText:
                scan_text(shape.TextFrame.TextRange, sid)
        except Exception:
            pass

    try:
        for j in range(1, slide.Shapes.Count + 1):
            walk(slide.Shapes(j))
    except Exception:
        pass
    return found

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

def _make_reveal_overlay_png(base_png_path, target_png_path):
    """
    Base64 PNG holding only the pixels where `target` differs from `base` (everything
    else transparent). A click-to-reveal can then be laid over the finished slide, and
    several reveals stack instead of replacing each other. None when it cannot be built.
    """
    try:
        from PIL import Image, ImageChops, ImageFilter
        with Image.open(base_png_path) as b_img, Image.open(target_png_path) as t_img:
            base = b_img.convert('RGB')
            target = t_img.convert('RGB')
            if base.size != target.size:
                return None
            diff = ImageChops.difference(base, target).convert('L')
            mask = diff.point(lambda v: 255 if v > 3 else 0).filter(ImageFilter.MaxFilter(5))
            overlay = target.convert('RGBA')
            overlay.putalpha(mask)
            buf = io.BytesIO()
            overlay.save(buf, 'PNG', optimize=True)
            return base64.b64encode(buf.getvalue()).decode('utf-8')
    except Exception as e:
        print(f"[B2B-EXPORTER] Reveal overlay could not be built ({e}); using full images.", flush=True)
        return None


def export_slides_powerpoint_native(pptx_file_path, anim_info, output_slides_dir, status_callback=None):
    """
    Direct PowerPoint COM exporter for B2B presentations:
    Leverages native pywin32 COM automation on Windows to iterate over every slide and
    export a pixel-perfect 1920x1080 Full HD PNG for every build step. Shape visibility
    follows each shape's own entrance / exit effects, motion paths are applied at their
    end position, and every click-to-reveal trigger is exported as a transparent
    overlay of just what it reveals (so reveals accumulate like in PowerPoint).
    """
    def log(msg):
        if status_callback:
            status_callback(msg)
        print(f"[B2B-EXPORTER] {msg}", flush=True)

    os.makedirs(output_slides_dir, exist_ok=True)
    cleanup_orphan_powerpoint()

    total_steps_all = sum(anim_info[s_idx]['total_steps'] for s_idx in range(len(anim_info)))
    log(f"Exporting {total_steps_all} progressive animation steps at 1080p Full HD via PowerPoint COM...")

    abs_pptx = os.path.abspath(pptx_file_path)
    step_images_by_slide = {}

    def read_b64(path):
        with open(path, "rb") as img_f:
            return base64.b64encode(img_f.read()).decode("utf-8")

    co_initialized = False
    try:
        import pythoncom
        import win32com.client
        pythoncom.CoInitialize()
        co_initialized = True
        ppt = win32com.client.Dispatch("PowerPoint.Application")
        try:
            ppt.Visible = True
        except Exception:
            pass
        pres = ppt.Presentations.Open(abs_pptx, True, False, False)

        try:
            slide_w_pts = float(pres.PageSetup.SlideWidth)
            slide_h_pts = float(pres.PageSetup.SlideHeight)

            for i in range(1, pres.Slides.Count + 1):
                s_idx = i - 1
                slide = pres.Slides(i)
                s_info = anim_info[s_idx]
                steps = s_info.get('waves', [])
                n_steps = len(steps)
                inter_effects = s_info.get('interactive_effects') or {}
                trigger_map = s_info.get('trigger_map') or {}

                timeline = _visibility_timeline(steps)

                moved = set()          # shapes that have a motion path
                inter_hidden = set()   # entrance targets of click-to-reveal: hidden until revealed
                for effs in list(steps) + list(inter_effects.values()):
                    for entry in effs:
                        sid, _ex, kind, path = _eff_fields(entry)
                        if kind == 'path' and path:
                            moved.add(sid)
                for effs in inter_effects.values():
                    for entry in effs:
                        sid, _ex, kind, _p = _eff_fields(entry)
                        if kind == 'entr':
                            inter_hidden.add(sid)

                shape_dict = {}
                orig_vis = {}
                orig_pos = {}
                for j in range(1, slide.Shapes.Count + 1):
                    sh = slide.Shapes(j)
                    try:
                        sid = sh.Id
                        shape_dict[sid] = sh
                        orig_vis[sid] = sh.Visible
                        if sid in moved:
                            orig_pos[sid] = (sh.Left, sh.Top)
                    except Exception:
                        pass

                def apply_state(vis, offsets):
                    for sid, visible in vis.items():
                        sh = shape_dict.get(sid)
                        # a shape the author hid in the selection pane is never shown by an effect
                        if sh is None or orig_vis.get(sid) == 0:
                            continue
                        try:
                            sh.Visible = -1 if visible else 0
                        except Exception:
                            pass
                    for sid, (left, top) in orig_pos.items():
                        sh = shape_dict.get(sid)
                        if sh is None:
                            continue
                        ox, oy = offsets.get(sid, (0.0, 0.0))
                        try:
                            sh.Left = left + ox * slide_w_pts
                            sh.Top = top + oy * slide_h_pts
                        except Exception:
                            pass

                slide_imgs = []
                last_linear_path = None

                # Linear build steps: k = 0 (base state), 1..n (one per step of the flow)
                for k in range(n_steps + 1):
                    vis = {sid: seq[k] for sid, seq in timeline.items()}
                    for sid in inter_hidden:
                        vis[sid] = False
                    apply_state(vis, _path_offsets_at(steps, k))

                    out_path = os.path.abspath(os.path.join(output_slides_dir, f"slide_{i}_step_{k}.png"))
                    slide.Export(out_path, "PNG", 1920, 1080)
                    slide_imgs.append(read_b64(out_path))
                    last_linear_path = out_path

                # Click-to-reveal triggers: finished slide + only that trigger's effects
                inter_full = []
                inter_overlay = []
                final_vis = {sid: seq[n_steps] for sid, seq in timeline.items()}
                final_offsets = _path_offsets_at(steps, n_steps)
                for trig_id, inter_step_idx in sorted(trigger_map.items(), key=lambda kv: kv[1]):
                    vis = dict(final_vis)
                    for sid in inter_hidden:
                        vis[sid] = False
                    offsets = dict(final_offsets)
                    for entry in inter_effects.get(trig_id, []):
                        sid, _ex, kind, path = _eff_fields(entry)
                        if kind == 'entr':
                            vis[sid] = True
                        elif kind == 'exit':
                            vis[sid] = False
                        elif kind == 'path' and path:
                            ox, oy = offsets.get(sid, (0.0, 0.0))
                            offsets[sid] = (ox + path[0], oy + path[1])
                    apply_state(vis, offsets)

                    out_path = os.path.abspath(os.path.join(output_slides_dir, f"slide_{i}_step_{inter_step_idx}.png"))
                    slide.Export(out_path, "PNG", 1920, 1080)
                    inter_full.append(read_b64(out_path))
                    inter_overlay.append(_make_reveal_overlay_png(last_linear_path, out_path))

                if inter_full:
                    if all(o is not None for o in inter_overlay):
                        slide_imgs.extend(inter_overlay)
                        s_info['interactive_overlay'] = True
                    else:
                        slide_imgs.extend(inter_full)
                        s_info['interactive_overlay'] = False

                # Restore the slide exactly as it was
                for sid, vis in orig_vis.items():
                    sh = shape_dict.get(sid)
                    if sh is not None:
                        try:
                            sh.Visible = vis
                        except Exception:
                            pass
                for sid, (left, top) in orig_pos.items():
                    sh = shape_dict.get(sid)
                    if sh is not None:
                        try:
                            sh.Left = left
                            sh.Top = top
                        except Exception:
                            pass

                step_images_by_slide[s_idx] = slide_imgs

        finally:
            try:
                pres.Close()
                ppt.Quit()
            except Exception:
                pass
            cleanup_orphan_powerpoint()

    except Exception as e:
        log(f"PowerPoint COM export error: {e}")
        # Fallback placeholder if COM unavailable
        for s_idx in range(len(anim_info)):
            if s_idx not in step_images_by_slide:
                tot_steps = anim_info[s_idx]['total_steps']
                step_images_by_slide[s_idx] = [""] * tot_steps
    finally:
        if co_initialized:
            try:
                import pythoncom
                pythoncom.CoUninitialize()
            except Exception:
                pass

    return step_images_by_slide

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

def generate_b2b_html(pptx_name, slide_meta_list, video_data_obj=None, audio_data_obj=None, image_data_obj=None):
    """
    Generates the standalone interactive HTML deck with native HTML/CSS/SVG DOM slides
    and CSS/JS progressive animations (zero slide PNG snapshots).
    """
    if video_data_obj is None:
        video_data_obj = {}
    if audio_data_obj is None:
        audio_data_obj = {}
    if image_data_obj is None:
        image_data_obj = video_data_obj.get("__images__", {}) if isinstance(video_data_obj, dict) else {}
    clean_videos = {k: v for k, v in video_data_obj.items() if k != "__images__"}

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
      width: 100%;
      height: auto;
      max-width: 100%;
      max-height: 100%;
      aspect-ratio: 16 / 9;
      position: relative;
      overflow: hidden;
      background-color: #ffffff;
      box-shadow: 0 4px 14px rgba(0, 0, 0, 0.08);
      border-radius: 4px;
    }

    #interactive-slide-bg {
      width: 100%;
      height: 100%;
      position: relative;
      cursor: pointer;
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
    .ppt-shape.no-anim {
      transition: none !important;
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
      background: rgba(15, 23, 42, 0.92);
      color: #f8fafc;
      z-index: 9999;
      flex-direction: column;
      align-items: center;
      justify-content: center;
      text-align: center;
      padding: 24px;
      gap: 12px;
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
      height: 52px;
      background-color: #e2e8f0;
      border-top: 1px solid #cbd5e1;
      display: flex;
      align-items: center;
      justify-content: space-between;
      padding: 0 16px;
      z-index: 90;
      user-select: none;
      flex-shrink: 0;
    }

    .nav-pill {
      display: flex;
      align-items: center;
      gap: 4px;
      background-color: #cbd5e1;
      padding: 3px 8px;
      border-radius: 20px;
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
    .nav-btn svg { width: 18px; height: 18px; fill: currentColor; }

    .control-right { display: flex; align-items: center; gap: 12px; }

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
  </style>
</head>
<body>

  <div id="rotate-prompt">
    <svg width="44" height="44" viewBox="0 0 24 24" fill="none" stroke="#60a5fa" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round">
      <rect x="6" y="2" width="12" height="20" rx="2" ry="2"></rect>
      <path d="M12 18h.01"></path>
    </svg>
    <div style="font-size:1.05rem;font-weight:700;">Rotate to Landscape</div>
    <div style="font-size:0.85rem;color:#cbd5e1;max-width:280px;">This presentation is designed in widescreen. Rotate your phone sideways for the best view.</div>
    <button onclick="document.getElementById('rotate-prompt').classList.add('dismissed')" style="margin-top:8px;padding:8px 16px;border-radius:8px;border:1px solid #475569;background:#1e293b;color:#f8fafc;font-weight:600;cursor:pointer;">Continue in Portrait</button>
  </div>

  <div id="player-wrapper">

    <!-- Middle row: slide viewport -->
    <div class="content-row">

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

    <!-- Bottom control bar -->
    <div class="control-bar">
      <div class="nav-pill">
        <button class="nav-btn" onclick="manualPrev()" title="Previous Step / Slide">
          <svg viewBox="0 0 24 24"><path d="M6 6h2v12H6zm3.5 6l8.5 6V6z"/></svg>
        </button>
        <button class="nav-btn" id="play-pause-btn" onclick="togglePlayPause()" title="Play / Pause">
          <svg id="play-icon" viewBox="0 0 24 24"><path d="M8 5v14l11-7z"/></svg>
          <svg id="pause-icon" viewBox="0 0 24 24" style="display:none;"><path d="M6 19h4V5H6v14zm8-14v14h4V5h-4z"/></svg>
        </button>
        <button class="nav-btn" onclick="manualNext()" title="Next Step / Slide">
          <svg viewBox="0 0 24 24"><path d="M6 18l8.5-6L6 6v12zM16 6v12h2V6h-2z"/></svg>
        </button>
        <button class="nav-btn" id="replay-btn" onclick="replayCurrentStep()" title="Replay Current Animation">
          <svg viewBox="0 0 24 24"><path d="M12 5V1L7 6l5 5V7c3.31 0 6 2.69 6 6s-2.69 6-6 6-6-2.69-6-6H4c0 4.42 3.58 8 8 8s8-3.58 8-8-3.58-8-8-8z"/></svg>
        </button>
      </div>

      <div class="control-right">
        <span class="slide-indicator" id="slide-indicator">01 / 01</span>
        <button class="fullscreen-btn" onclick="toggleFullscreen()" title="Toggle Fullscreen">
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
    const audioData = __AUDIO_DATA_JSON__;
    const activeAudioPlayers = [];
    const activeAudioTimers = [];

    function stopAllAudio(targetSlideIdx = null) {
      while (activeAudioTimers.length) {
        clearTimeout(activeAudioTimers.pop());
      }
      for (let i = activeAudioPlayers.length - 1; i >= 0; i--) {
        const entry = activeAudioPlayers[i];
        const keep = (
          targetSlideIdx !== null &&
          entry.acrossSlides &&
          targetSlideIdx >= entry.startSlide &&
          (entry.endSlide === null || targetSlideIdx <= entry.endSlide) &&
          !entry.audio.ended
        );
        if (!keep) {
          try { entry.audio.pause(); entry.audio.currentTime = 0; } catch (e) {}
          activeAudioPlayers.splice(i, 1);
        }
      }
    }

    function playStepAudio(slideIdx, stepIdx) {
      while (activeAudioTimers.length) {
        clearTimeout(activeAudioTimers.pop());
      }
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
            a.loop = !!cue.loop;
            a.volume = Math.min(1, Math.max(0, cue.volume !== undefined ? Number(cue.volume) : 1));
            const cropSec = Number(cue.durationSec);
            const trimIn = Math.max(0, Number(cue.trimStartSec) || 0);
            if (trimIn > 0) a.addEventListener('loadedmetadata', () => { try { a.currentTime = trimIn; } catch (_) {} }, { once: true });
            const entry = {
              audio: a,
              audioKey: cue.audioKey,
              acrossSlides: !!cue.acrossSlides,
              startSlide: slideIdx,
              endSlide: (cue.endSlide !== undefined && cue.endSlide !== null) ? Number(cue.endSlide) : null,
              stopTimer: null,
            };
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
        a.loop = !!cue.loop;
        a.volume = Math.min(1, Math.max(0, cue.volume !== undefined ? Number(cue.volume) : 1));
        const cropSec = Number(cue.durationSec);
        const trimIn = Math.max(0, Number(cue.trimStartSec) || 0);
        if (trimIn > 0) a.addEventListener('loadedmetadata', () => { try { a.currentTime = trimIn; } catch (_) {} }, { once: true });
        const entry = { audio: a, audioKey: cue.audioKey, acrossSlides: false, startSlide: slideIdx, endSlide: slideIdx, stopTimer: null };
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
      const delay = (intervals[nextStepIdx] && intervals[nextStepIdx] > 0) ? intervals[nextStepIdx] : 250;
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

    function scheduleSlideAdvance() {
      cancelSlideAdvance();
      if (!HONOR_SLIDE_AUTO_ADVANCE) return;
      const meta = slideMeta[currentSlide];
      if (!meta || !(meta.advanceAfterMs > 0)) return;
      const slideAtSchedule = currentSlide;
      slideAdvanceTimer = setTimeout(() => {
        slideAdvanceTimer = null;
        if (currentSlide !== slideAtSchedule || isAutoPlaying) return;
        if (currentSlide + 1 < totalSlides) goToSlide(currentSlide + 1, false);
      }, Math.max(meta.advanceAfterMs, 500));
    }

    /* Stop continuous autoplay and reset play/pause button to ▶ */
    function stopAutoPlay() {
      if (!isAutoPlaying) return;
      isAutoPlaying = false;
      const playIcon  = document.getElementById('play-icon');
      const pauseIcon = document.getElementById('pause-icon');
      if (playIcon)  playIcon.style.display  = 'block';
      if (pauseIcon) pauseIcon.style.display = 'none';
      if (playInterval) { clearTimeout(playInterval); playInterval = null; }
      scheduleNextAutoStep();
    }

    function togglePlayPause() {
      const meta = slideMeta[currentSlide];
      if (meta && meta.hasVideo) {
        const v = document.getElementById('slide-interactive-video');
        if (v) { if (v.paused) v.play(); else v.pause(); }
        return;
      }

      if (isAutoPlaying) {
        stopAutoPlay();
      } else {
        startContinuousAutoplay();
      }
    }

    function startContinuousAutoplay() {
      clearAutoStepTimer();
      isAutoPlaying = true;
      const playIcon  = document.getElementById('play-icon');
      const pauseIcon = document.getElementById('pause-icon');
      if (playIcon)  playIcon.style.display  = 'none';
      if (pauseIcon) pauseIcon.style.display = 'block';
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
        const interval = stTimes
          ? Math.max(100, Math.round((Number(stTimes[nextStepIdx]) - Number(stTimes[currentStep])) * 1000))
          : ((meta.studioDurationSec && meta.studioDurationSec > 0) ? Math.max(400, Math.round(slideTotalMs / stepsCount)) : defaultStepMs);
        playInterval = setTimeout(() => {
          if (!isAutoPlaying) return;
          currentStep = nextStepIdx;
          renderCurrentStep();
          playNextContinuousStep();
        }, interval);
      } else {
        const endWaitMs = stTimes
          ? Math.max(200, Math.round(slideTotalMs - Number(stTimes[stepsCount - 1]) * 1000))
          : ((meta.studioDurationSec && meta.studioDurationSec > 0) ? Math.max(500, Math.round(slideTotalMs / stepsCount)) : 3000);
        playInterval = setTimeout(() => {
          if (!isAutoPlaying) return;
          if (currentSlide + 1 < totalSlides) {
            goToSlide(currentSlide + 1, false);
            playNextContinuousStep();
          } else {
            stopAutoPlay();
          }
        }, endWaitMs);
      }
    }

    function manualNext() { stopAutoPlay(); nextStep(); }
    function manualPrev() { stopAutoPlay(); prevStep(); }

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

    function goToSlide(index, startAtLastStep = false) {
      if (index < 0 || index >= totalSlides) return;
      clearAutoStepTimer();
      stopAllAudio(index);
      
      const activeSlideVideo = document.getElementById('slide-interactive-video');
      if (activeSlideVideo) activeSlideVideo.pause();

      currentSlide = index;
      const meta = slideMeta[currentSlide];
      const linearLimit = meta.linearStepsCount || meta.stepsCount;
      currentStep = startAtLastStep ? (linearLimit - 1) : 0;

      slideIndicator.textContent = `${padNum(currentSlide + 1)} / ${padNum(totalSlides)}`;

      if (typeof reportScormProgress === 'function') {
        reportScormProgress(currentSlide, totalSlides);
      }

      preloadAroundSlide(currentSlide);
      cancelSlideAdvance();
      revealed = [];
      renderOverlays(false);
      renderCurrentStep(false);

      if (!startAtLastStep && !isAutoPlaying) {
        scheduleNextAutoStep();
        scheduleSlideAdvance();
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
      if (!stage || !interBg) return;
      const meta = slideMeta[currentSlide];
      const sw = (meta && meta.slideWidth) ? meta.slideWidth : 1280;
      const sh = (meta && meta.slideHeight) ? meta.slideHeight : 720;
      const scale = Math.min(interBg.clientWidth / sw, interBg.clientHeight / sh);
      stage.style.width = sw + 'px';
      stage.style.height = sh + 'px';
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
            return;
          } else if (flt.startsWith('wheel(') || flt.startsWith('wedge')) {
            const spMatch = flt.match(/wheel\\((\\d+)\\)/);
            const spokes = spMatch ? Math.max(1, Math.min(8, Number(spMatch[1]))) : 1;
            const step = (100 / spokes).toFixed(3);
            el.style.webkitMaskImage = el.style.maskImage = `repeating-conic-gradient(#000 0% var(--ppt-p), transparent var(--ppt-p) ${step}%)`;
            const anim = el.animate([{ '--ppt-p': isOut ? `${step}%` : '0%' }, { '--ppt-p': isOut ? '0%' : `${step}%` }], { ...timing, easing: 'linear' });
            anim.finished.then(() => { el.style.webkitMaskImage = el.style.maskImage = ''; }, () => {});
            ran = true;
            return;
          } else if (flt.startsWith('strips(')) {
            const ang = flt.includes('upleft') ? '315deg' : flt.includes('upright') ? '45deg' : flt.includes('downright') ? '135deg' : '225deg';
            el.style.webkitMaskImage = el.style.maskImage = `linear-gradient(${ang}, #000 var(--ppt-p), transparent calc(var(--ppt-p) + 4%))`;
            const anim = el.animate([{ '--ppt-p': isOut ? '100%' : '-4%' }, { '--ppt-p': isOut ? '-4%' : '100%' }], timing);
            anim.finished.then(() => { el.style.webkitMaskImage = el.style.maskImage = ''; }, () => {});
            ran = true;
            return;
          } else if (flt.startsWith('checkerboard(')) {
            el.style.webkitMaskImage = el.style.maskImage = 'linear-gradient(90deg, #000 var(--ppt-p), transparent var(--ppt-p))';
            el.style.webkitMaskSize = el.style.maskSize = '48px 48px';
            const anim = el.animate([{ '--ppt-p': isOut ? '100%' : '0%' }, { '--ppt-p': isOut ? '0%' : '100%' }], timing);
            anim.finished.then(() => { el.style.webkitMaskImage = el.style.maskImage = ''; el.style.webkitMaskSize = el.style.maskSize = ''; }, () => {});
            ran = true;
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
      revealed.forEach(stepIdx => {
        const tid = revLookup[stepIdx];
        (interEffects[tid] || []).forEach(e => applyEff(e, true));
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
          scaleDomStage();
          applyNativeDomAnimations(meta, false);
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

    function revealTrigger(stepIdx) {
      const meta = slideMeta[currentSlide];
      if (!meta) return false;
      if (!(stepIdx >= linearLimitOf(meta) && stepIdx < meta.stepsCount)) return false;
      clearAutoStepTimer();
      cancelSlideAdvance();
      if (revealed.indexOf(stepIdx) === -1) revealed.push(stepIdx);
      applyNativeDomAnimations(meta, true);
      buildHotspots();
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
      } else {
        manualNext();
      }
    }

    window.onload = function() {
      initVideoBlobUrls();
      const startSlide = (typeof getScormBookmarkIndex === 'function') ? getScormBookmarkIndex() : 0;
      goToSlide(startSlide);
      
      interBg.addEventListener('click', (e) => {
        if (e.target.tagName.toLowerCase() === 'video' || e.target.tagName.toLowerCase() === 'button' || e.target.tagName.toLowerCase() === 'a' || e.target.closest('a')) return;
        triggerAdvance();
      });

      document.addEventListener('keydown', (e) => {
        if (e.key === 'ArrowRight' || e.key === ' ' || e.key === 'Enter') {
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
    scorm_videos = {k: v for k, v in video_data_obj.items() if k != "__images__"}
    scorm_images = dict(image_data_obj)
    scorm_audios = dict(audio_data_obj)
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

        # 2c. Extract studio audio into 'media/'
        for a_key, b64_aud in list(scorm_audios.items()):
            if b64_aud:
                rel_a_path = f"media/{a_key}.mp3"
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
            r'const\s+imageData\s*=\s*\{.*?\};\s*const\s+audioData',
            lambda m: f'const imageData = {js_safe_json(scorm_images)};\n    const audioData',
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

    function is2004() {
      return typeof getSCORMVersion === 'function' && getSCORMVersion() === "2004";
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
            try {
              if (is2004()) {
                var cur = doLMSGetValue("cmi.completion_status");
                if (cur !== "completed") {
                  doLMSSetValue("cmi.completion_status", "incomplete");
                } else {
                  scormCompleted = true;
                }
                doLMSSetValue("cmi.exit", "suspend");
              } else {
                doLMSSetValue("cmi.core.lesson_status", "incomplete");
              }
              doLMSCommit();
            } catch(e) {}
          }
        }
      } catch(e) {
        console.warn("[SCORM] init error:", e);
      }
    }

    function reportScormProgress(slideIndex, totalSlides) {
      if (!scormInitialized || scormFinished) return;
      try {
        var pct = Math.min(100, Math.max(0, Math.round(((slideIndex + 1) / totalSlides) * 100)));
        if (is2004()) {
          var scaled = (pct / 100).toFixed(4);
          doLMSSetValue("cmi.location", String(slideIndex + 1));
          doLMSSetValue("cmi.score.raw", pct.toString());
          doLMSSetValue("cmi.score.min", "0");
          doLMSSetValue("cmi.score.max", "100");
          doLMSSetValue("cmi.score.scaled", scaled);
          if (slideIndex + 1 >= totalSlides) {
            scormCompleted = true;
            doLMSSetValue("cmi.completion_status", "completed");
            doLMSSetValue("cmi.success_status", "passed");
            doLMSSetValue("cmi.exit", "normal");
          }
        } else {
          doLMSSetValue("cmi.core.lesson_location", String(slideIndex + 1));
          doLMSSetValue("cmi.core.score.raw", pct.toString());
          doLMSSetValue("cmi.core.score.min", "0");
          doLMSSetValue("cmi.core.score.max", "100");
          if (slideIndex + 1 >= totalSlides) {
            scormCompleted = true;
            doLMSSetValue("cmi.core.lesson_status", "completed");
          }
        }
        doLMSCommit();
      } catch(e) {
        console.warn("[SCORM] progress error:", e);
      }
    }

    function finishScorm() {
      if (!scormInitialized || scormFinished) return;
      scormFinished = true;
      try {
        if (is2004()) {
          if (scormCompleted) {
            doLMSSetValue("cmi.completion_status", "completed");
            doLMSSetValue("cmi.success_status", "passed");
            doLMSSetValue("cmi.exit", "normal");
          } else {
            doLMSSetValue("cmi.exit", "suspend");
          }
        } else {
          doLMSSetValue("cmi.core.lesson_status", "completed");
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
            manifest_xml = f'''<?xml version="1.0" encoding="UTF-8"?>
<manifest identifier="manifest_{safe_id}" version="1.0"
          xmlns="http://www.imsglobal.org/xsd/imscp_v1p1"
          xmlns:adlcp="http://www.adlnet.org/xsd/adlcp_v1p3"
          xmlns:adlseq="http://www.adlnet.org/xsd/adlseq_v1p3"
          xmlns:adlnav="http://www.adlnet.org/xsd/adlnav_v1p3"
          xmlns:imsss="http://www.imsglobal.org/xsd/imsss"
          xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"
          xsi:schemaLocation="http://www.imsglobal.org/xsd/imscp_v1p1 imscp_v1p1.xsd http://www.adlnet.org/xsd/adlcp_v1p3 adlcp_v1p3.xsd http://www.adlnet.org/xsd/adlseq_v1p3 adlseq_v1p3.xsd http://www.adlnet.org/xsd/adlnav_v1p3 adlnav_v1p3.xsd http://www.imsglobal.org/xsd/imsss imsss_v1p0.xsd">
  <metadata>
    <schema>ADL SCORM</schema>
    <schemaversion>2004 4th Edition</schemaversion>
  </metadata>
  <organizations default="org_default">
    <organization identifier="org_default">
      <title>{clean_title}</title>
      <item identifier="item_1" identifierref="res_1">
        <title>{clean_title}</title>
        <imsss:sequencing>
          <imsss:objectives>
            <imsss:primaryObjective objectiveID="PRIMARYOBJ" satisfiedByMeasure="true">
              <imsss:minNormalizedMeasure>0.8</imsss:minNormalizedMeasure>
            </imsss:primaryObjective>
          </imsss:objectives>
        </imsss:sequencing>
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
        <adlcp:masteryscore>80</adlcp:masteryscore>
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

    log("Rendering slides to native HTML/CSS/SVG DOM...")
    from native_renderer import render_pptx_to_native_dom
    from pptx import Presentation as _PptxPres
    slide_w_px, slide_h_px, slides_html_list, image_data_obj = render_pptx_to_native_dom(pptx_file_path)

    # Extract readable labels for interactive click-to-reveal trigger shapes
    _prs_labels = _PptxPres(pptx_file_path)
    _shape_labels_by_slide = []
    for _s in _prs_labels.slides:
        _lbls = {}
        for _sh in _s.shapes:
            try:
                _txt = (_sh.text or "").strip().splitlines()[0][:40] if _sh.has_text_frame and _sh.text.strip() else _sh.name
                _lbls[str(_sh.shape_id)] = _txt or f"Item {_sh.shape_id}"
            except Exception:
                pass
        _shape_labels_by_slide.append(_lbls)

    log("Building slide metadata models...")
    slide_meta_list = []
    for idx in range(len(anim_info)):
        s_anim = anim_info[idx]
        tot_steps = s_anim['total_steps']
        v_info = slide_videos.get(idx, {'hasVideo': False, 'videoKey': '', 'left': 0, 'top': 0, 'width': 100, 'height': 100})

        _trig_map = s_anim.get('trigger_map', {})
        _lbl_src = _shape_labels_by_slide[idx] if idx < len(_shape_labels_by_slide) else {}
        _trig_labels = {tid: _lbl_src.get(str(tid), f"Item {tid}") for tid in _trig_map}

        slide_meta_list.append({
            "index": idx,
            "domHtml": slides_html_list[idx] if idx < len(slides_html_list) else "",
            "slideWidth": slide_w_px,
            "slideHeight": slide_h_px,
            "animWaves": s_anim.get('waves', []),
            "interactiveEffects": s_anim.get('interactive_effects', {}),
            "triggerMap": _trig_map,
            "triggerLabels": _trig_labels,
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

    log("Generating standalone interactive HTML presentation...")
    html_content = generate_b2b_html(pptx_name, slide_meta_list, video_data_obj=media, image_data_obj=image_data_obj)

    output_html_path = os.path.join(output_dir, f"{pptx_name}.html")
    with open(output_html_path, "w", encoding="utf-8") as f:
        f.write(html_content)

    log(f"Conversion complete! Standalone HTML created: {output_html_path}")
    return output_html_path, slide_meta_list, media
