# -*- coding: utf-8 -*-
"""Build the new deck: title slide + lyric slides (Word object with ruby) per song, driven by a template deck."""
import re, os, shutil, zipfile, uuid, tempfile, subprocess, sys
from xml.sax.saxutils import escape
from pptx import Presentation
from PIL import Image, ImageDraw, ImageFont
from fontTools.ttLib import TTCollection, TTFont
from .lib import *

LINE_PT = 36.0            # line pitch of the template's Word object (docGrid 18pt x 2)
CENTER_Y = 0.445          # lyric block centre, as a fraction of slide height (slightly above middle)

NS = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"'
BG = '<p:bg><p:bgPr><a:solidFill><a:srgbClr val="000000"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>'
GRP = '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
FONTS = '<a:latin typeface="ＭＳ Ｐゴシック" panose="020B0600070205080204" pitchFamily="50" charset="-128"/><a:ea typeface="ＭＳ Ｐゴシック" panose="020B0600070205080204" pitchFamily="50" charset="-128"/>'
RPR = u'<w:rPr><w:rFonts w:ascii="MS PGothic" w:eastAsia="MS PGothic" w:hAnsi="MS PGothic"%s/><w:color w:val="FFFFFF" w:themeColor="background1"/><w:sz w:val="%d"/><w:szCs w:val="%d"/></w:rPr>'
DEFAULT_RUBYPR = u'<w:rubyPr><w:rubyAlign w:val="distributeSpace"/><w:hps w:val="20"/><w:hpsRaise w:val="40"/><w:hpsBaseText w:val="40"/><w:lid w:val="ja-JP"/></w:rubyPr>'


class Template:
    """Everything we copy from the template deck."""
    def __init__(self, path, target_w, target_h):
        self.path = path
        prs = Presentation(path)
        tw, th = prs.slide_width, prs.slide_height
        self.sx, self.sy = target_w / float(tw), target_h / float(th)
        slides = list(prs.slides)
        s1 = slides[0]
        self.layout_name = s1.slide_layout.name
        xml1 = s1.part.blob.decode('utf8')
        m = re.search(r'<p:timing>.*?</p:timing>', xml1, re.S)
        self.timing = m.group(0) if m else ''
        self.title_xfrm = None
        for sh in s1.shapes:
            if sh.is_placeholder and sh.left is not None:
                self.title_xfrm = (sh.left, sh.top, sh.width, sh.height); break
        # first slide with a Word object
        self.ole = None
        for s in slides:
            for sh in s.shapes:
                if 'OLE' in str(sh.shape_type):
                    self.ole = (s, sh); break
            if self.ole: break
        if not self.ole: raise SystemExit('The template has no slide with an embedded Word object.')
        s, sh = self.ole
        xml = s.part.blob.decode('utf8')
        m = re.search(r'imgW="(\d+)" imgH="(\d+)"', xml)
        self.scale = (sh.width / float(m.group(1))) * self.sy
        self.docx_blob = sh.ole_format.blob
        self.bracket = self.page = None
        for sp in s.shapes:
            if not sp.has_text_frame: continue
            t = sp.text_frame.text.strip()
            szm = re.search(r'sz="(\d+)"', sp._element.xml if hasattr(sp._element, 'xml') else '')
            geo = (sp.left, sp.top, sp.width, sp.height, int(szm.group(1)) if szm else 2520)
            if re.match(u'^\u300c.*\u300d$', t) and not self.bracket: self.bracket = geo
            elif re.match(r'^\d+\s*/\s*\d+$', t) and not self.page: self.page = geo
        if not (self.bracket and self.page):
            raise SystemExit('The template lyric slide needs a 「song name」 text box and an n/N page-number text box.')
        d = zipfile.ZipFile(__import__('io').BytesIO(self.docx_blob))
        doc = d.read('word/document.xml').decode('utf8')
        self.doc_head = doc[:doc.index('<w:body>')]
        m = re.search(r'<w:rubyPr>.*?</w:rubyPr>', doc, re.S)
        self.rubypr = m.group(0) if m else DEFAULT_RUBYPR
        self.skel = tempfile.mkdtemp(prefix='sanbi_skel_')
        d.extractall(self.skel)


class Fonts:
    def __init__(self, font, ppp, ss):
        path, idx, kind = font['path'], font['index'], font['kind']
        self.kind = kind
        self.PX = ppp * ss; self.OUT = ppp
        big = int(20 * self.PX); small = int(10 * self.PX)
        self.main = ImageFont.truetype(path, big, index=idx); self.ruby = ImageFont.truetype(path, small, index=idx)
        self.cmap = set(TTCollection(path).fonts[idx].getBestCmap().keys()) if path.lower().endswith('.ttc') else set(TTFont(path).getBestCmap().keys())
        self.fb_main = self.fb_ruby = None
        for cand in ['/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc', '/usr/share/fonts/truetype/noto/NotoSansCJK-Regular.ttc']:
            if os.path.isfile(cand):
                self.fb_main = ImageFont.truetype(cand, big, index=0); self.fb_ruby = ImageFont.truetype(cand, small, index=0); break
        self.fallback_chars = set()
    def pick(self, ch, ruby=False):
        if ord(ch) in self.cmap or ch in ' \u3000' or self.fb_main is None:
            return self.ruby if ruby else self.main
        self.fallback_chars.add(ch)
        return self.fb_ruby if ruby else self.fb_main
    def length(self, txt, ruby=False): return sum(self.pick(c, ruby).getlength(c) for c in txt)


def render_preview(F, lines, wpt, hpt, path):
    PX = F.PX
    W, H = int(wpt * PX), int(hpt * PX)
    im = Image.new('L', (W, H), 0); dr = ImageDraw.Draw(im)
    for li, items in enumerate(lines):
        units = []
        for it in items:
            if it[0] == 't':
                for ch in it[1]: units.append((ch, None, F.length(ch)))
            else: units.append((it[1], it[2], max(F.length(it[1]), F.length(it[2], True))))
        tw = sum(u[2] for u in units); x = (W - tw) / 2.0; y0 = li * LINE_PT * PX
        for base, rt, w in units:
            bx = x + (w - F.length(base)) / 2.0
            for c in base:
                dr.text((bx, y0 + 29 * PX), c, font=F.pick(c), fill=255, anchor='ls'); bx += F.length(c)
            if rt:
                rx = x + (w - F.length(rt, True)) / 2.0
                for c in rt:
                    dr.text((rx, y0 + 11 * PX), c, font=F.pick(c, True), fill=255, anchor='ls'); rx += F.length(c, True)
            x += w
    ow, oh = int(round(wpt * F.OUT)), int(round(hpt * F.OUT))
    mask = im.resize((ow, oh), Image.LANCZOS)
    out = Image.new('RGBA', (ow, oh), (255, 255, 255, 0)); out.putalpha(mask)
    out.save(path, optimize=True)


class DocBuilder:
    def __init__(self, tpl): self.tpl = tpl
    def run(self, text, hint=False):
        return u'<w:r>%s<w:t xml:space="preserve">%s</w:t></w:r>' % (RPR % (' w:hint="eastAsia"' if hint else '', 40, 40), escape(text))
    def ruby(self, base, rt):
        return (u'<w:r>' + RPR % ('', 40, 40) + u'<w:ruby>' + self.tpl.rubypr +
                u'<w:rt><w:r><w:rPr><w:rFonts w:ascii="MS PGothic" w:eastAsia="MS PGothic" w:hAnsi="MS PGothic"/><w:color w:val="FFFFFF" w:themeColor="background1"/><w:sz w:val="20"/><w:szCs w:val="40"/></w:rPr><w:t>%s</w:t></w:r></w:rt>'
                u'<w:rubyBase><w:r>%s<w:t>%s</w:t></w:r></w:rubyBase></w:ruby></w:r>') % (escape(rt), RPR % ('', 40, 40), escape(base))
    def para(self, items):
        ppr = u'<w:pPr><w:spacing w:line="240" w:lineRule="auto"/><w:jc w:val="center"/>' + (RPR % ('', 40, 40)) + u'</w:pPr>'
        body = ''
        for it in items:
            body += self.run(it[1], hint=bool(re.search(u'[\u3000-\u9fff]', it[1]))) if it[0] == 't' else self.ruby(it[1], it[2])
        return u'<w:p>' + ppr + body + u'</w:p>'
    def build(self, lines, text_w_twips, path):
        sect = (u'<w:sectPr><w:pgSz w:w="%d" w:h="16838"/><w:pgMar w:top="1985" w:right="1701" w:bottom="1701" w:left="1701" w:header="851" w:footer="992" w:gutter="0"/>'
                u'<w:cols w:space="425"/><w:docGrid w:type="lines" w:linePitch="360"/></w:sectPr>') % (text_w_twips + 3402)
        xml = self.tpl.doc_head + u'<w:body>' + ''.join(self.para(l) for l in lines) + sect + u'</w:body></w:document>'
        with zipfile.ZipFile(path, 'w', zipfile.ZIP_DEFLATED) as zo:
            for root, dirs, files in os.walk(self.tpl.skel):
                for f in files:
                    full = os.path.join(root, f); arc = os.path.relpath(full, self.tpl.skel)
                    if arc == 'word/document.xml': zo.writestr(arc, xml.encode('utf8'))
                    else: zo.write(full, arc)


def auto_max_em(src_path, template_path):
    """longest line (in 20pt character widths) that fits ~92% of the slide width at the template's object scale"""
    prs = Presentation(src_path)
    tpl = Template(template_path, prs.slide_width, prs.slide_height)
    shutil.rmtree(tpl.skel, ignore_errors=True)
    return round(0.92 * prs.slide_width / (20.0 * tpl.scale * 12700), 1)


def derive_bracket(tl):
    t = ' '.join(tl)
    t = re.sub(u'[\uff08(][^\uff09)]*[\uff09)]', '', t)
    return re.sub(u'\\s+', ' ', t).strip()
def norm_cmp(t): return re.sub(u'[\\s\u3000\uff08\uff09()]', '', t)


def _build_deck_steps(src_path, out_path, template_path, songs, repair, kept, font, ppp=12, ss=2, song_notes=None, progress=None):
    yield {'phase': 'prepare'}
    work = tempfile.mkdtemp(prefix='sanbi_build_')
    tpl = None
    try:
        zipfile.ZipFile(src_path).extractall(work)
        prs_in = Presentation(src_path)
        SW, SH = prs_in.slide_width, prs_in.slide_height
        tpl = Template(template_path, SW, SH)
        F = Fonts(font, ppp, ss)
        DB = DocBuilder(tpl)
        # layout in the input deck with the template's layout name
        layout_file = None
        for lay in prs_in.slide_layouts:
            if lay.name == tpl.layout_name: layout_file = os.path.basename(str(lay.part.partname)); break
        if not layout_file: layout_file = os.path.basename(str(prs_in.slide_layouts[0].part.partname))
        LAY = '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/%s"/>' % layout_file

        def title_slide_xml(lines, sz):
            x, y, w, h = tpl.title_xfrm or (int(SW * .0877), int(SH * .436), int(SW * .8246), int(SH * .128))
            x, y, w, h = int(x * tpl.sx), int(y * tpl.sy), int(w * tpl.sx), int(h * tpl.sy)
            runs = ''
            for i, t in enumerate(lines):
                if i: runs += '<a:br><a:rPr lang="ja-JP" altLang="en-US" sz="%d"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill>%s</a:rPr></a:br>' % (sz, FONTS)
                runs += '<a:r><a:rPr lang="ja-JP" altLang="en-US" sz="%d" dirty="0"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill>%s</a:rPr><a:t>%s</a:t></a:r>' % (sz, FONTS, escape(t))
            if len(lines) > 1: y, h = y + h - 2 * h, 2 * h
            return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<p:sld %s><p:cSld>%s<p:spTree>%s<p:sp><p:nvSpPr><p:cNvPr id="2" name="タイトル 1"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="ctrTitle"/></p:nvPr></p:nvSpPr>'
                    '<p:spPr><a:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></a:xfrm></p:spPr><p:txBody><a:bodyPr anchor="b"><a:normAutofit/></a:bodyPr><a:lstStyle/><a:p>%s</a:p></p:txBody></p:sp></p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>%s</p:sld>') % (NS, BG, GRP, x, y, w, h, runs, tpl.timing)

        def textbox(sid, geo, algn, text, sz, x=None, w=None):
            gx, gy, gw, gh, gsz = geo
            gx, gy, gw, gh = int(gx * tpl.sx), int(gy * tpl.sy), int(gw * tpl.sx), int(gh * tpl.sy)
            if w is not None: gx, gw = x, w
            return ('<p:sp><p:nvSpPr><p:cNvPr id="%d" name="タイトル %d"/><p:cNvSpPr txBox="1"><a:spLocks/></p:cNvSpPr><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>'
                    '<p:txBody><a:bodyPr vert="horz" lIns="68580" tIns="34290" rIns="68580" bIns="34290" rtlCol="0" anchor="ctr"><a:normAutofit/></a:bodyPr><a:lstStyle/><a:p><a:pPr algn="%s" defTabSz="685800"/>'
                    '<a:r><a:rPr lang="ja-JP" altLang="en-US" sz="%d" b="1" dirty="0"><a:solidFill><a:prstClr val="white"/></a:solidFill>%s</a:rPr><a:t>%s</a:t></a:r></a:p></p:txBody></p:sp>') % (sid, sid, gx, gy, gw, gh, algn, sz, FONTS, escape(text))

        def lyric_slide_xml(fx, fy, fcx, fcy, imgW, imgH, bracket, bsz, bx, bw, pageno):
            ole = ('<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="7" name="オブジェクト 6"/><p:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr>'
                   '<p:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/presentationml/2006/ole">'
                   '<p:oleObj name="Document" r:id="rId3" imgW="%d" imgH="%d" progId="Word.Document.12"><p:embed/><p:pic><p:nvPicPr><p:cNvPr id="0" name=""/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>'
                   '<p:blipFill><a:blip r:embed="rId4"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr><a:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic></p:oleObj>'
                   '</a:graphicData></a:graphic></p:graphicFrame>') % (fx, fy, fcx, fcy, imgW, imgH, fx, fy, fcx, fcy)
            psz = max(1000, int(tpl.page[4] * tpl.sy))
            return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<p:sld %s><p:cSld>%s<p:spTree>%s%s%s%s</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>') % (
                NS, BG, GRP, ole, textbox(2, tpl.page, 'r', pageno, psz), textbox(5, tpl.bracket, 'ctr', bracket, bsz, x=bx, w=bw))

        pres_path = work + '/ppt/presentation.xml'
        pres = open(pres_path, encoding='utf8').read()
        rels_path = work + '/ppt/_rels/presentation.xml.rels'
        rels = open(rels_path, encoding='utf8').read()
        ct_path = work + '/[Content_Types].xml'
        ct = open(ct_path, encoding='utf8').read()
        old_ids = re.findall(r'<p:sldId id="(\d+)" r:id="(rId\d+)"/>', pres)
        keep_nums = sorted(set(n for _, sl in kept for n in sl))
        keep_ids = [old_ids[n - 1] for n in keep_nums]
        drop_rids = [r for k, (i, r) in enumerate(old_ids) if (k + 1) not in keep_nums]
        for r in drop_rids: rels = re.sub(r'<Relationship Id="%s"[^>]*/>' % r, '', rels)
        rid_n = 5000; sld_id = 1000; slide_no = 100000; emb_no = 1000; img_no = 1000
        new_entries = []; sections = []; checklist = []; ct_over = ''
        global_idx = len(keep_nums)
        sig_index = {}
        song_notes = song_notes or []
        os.makedirs(work + '/ppt/embeddings', exist_ok=True); os.makedirs(work + '/ppt/media', exist_ok=True)
        S = tpl.scale; YC = int(SH * CENTER_Y)

        song_pages = [[(b, chunk) for b in s['blocks'] for chunk in chunk_block(b['lines'])] for s in songs]
        total_out = sum(1 + len(p) for p in song_pages)
        total_weight = sum(0.2 + len(p) * 1.0 for p in song_pages)
        built_slides = 0
        done_weight = 0.0

        for si, s in enumerate(songs):
            if progress: progress(si + 1, len(songs), s['section'])
            tl = s['title_lines']; title_plain = ' '.join(tl)
            sec = {'name': title_plain, 'items': [], 'start': global_idx + 1}
            tflags = []
            if re.search(u'[\uff08(\uff09)]', title_plain): tflags.append(u'Title contains brackets / furigana / English in brackets (%s). Check what the title slide and the footer 「 」 should say.' % title_plain)
            if len(tl) > 1: tflags.append(u'Title was on more than one line (%s); kept as separate lines.' % u' / '.join(tl))
            if re.match(u'^(讃美歌|新聖歌)', title_plain): tflags.append(u'Title has a hymn-book prefix (%s). Decide whether the prefix belongs in the title.' % title_plain)
            if norm_cmp(s['section']) != norm_cmp(title_plain) and not s['title_slide_src']:
                tflags.append(u'Title on the slide (%s) differs from the section name (%s).' % (title_plain, s['section']))
            for k, v in repair.items():
                if k.startswith(s['section']) and str(s['src']) in k and v: tflags.append(v)
            for n in song_notes:
                if n['src'] == s['src']: tflags.append(n['note'])
            bracket_text = s['bracket'] or derive_bracket(tl)
            bracket = u'\u300c' + bracket_text + u'\u300d'
            em = line_w([('t', max(tl, key=lambda x: line_w([('t', x)])))])
            tw_pt = (tpl.title_xfrm[2] * tpl.sx if tpl.title_xfrm else SW * .8246) / 12700.0
            tsz = max(2400, int(min(4500, (tw_pt * 0.95 / max(em, 1)) * 100) // 100 * 100))

            def emit(xml, rels_xml):
                nonlocal slide_no, rid_n, sld_id, ct_over
                fn = 'slide%d.xml' % slide_no
                open(work + '/ppt/slides/' + fn, 'w', encoding='utf8').write(xml)
                open(work + '/ppt/slides/_rels/' + fn + '.rels', 'w', encoding='utf8').write(rels_xml)
                ct_over += '<Override PartName="/ppt/slides/%s" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>' % fn
                rid = 'rId%d' % rid_n; rid_n += 1; sid = sld_id; sld_id += 1
                new_entries.append((sid, rid, fn)); sec['items'].append(sid); slide_no += 1

            pages = song_pages[si]
            N = len(pages); song_flags = []
            yield {
                'phase': 'build',
                'slide_kind': 'title',
                'song_index': si + 1,
                'song_count': len(songs),
                'song_title': title_plain,
                'lyric_index': 0,
                'lyric_count': N,
                'output_slide': built_slides + 1,
                'total_slides': total_out,
                'done_weight': done_weight,
                'total_weight': total_weight,
            }
            relhead = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            emit(title_slide_xml(tl, tsz), relhead + LAY + '</Relationships>')
            global_idx += 1
            built_slides += 1
            done_weight += 0.2

            for pi, (b, chunk) in enumerate(pages):
                yield {
                    'phase': 'build',
                    'slide_kind': 'lyric',
                    'song_index': si + 1,
                    'song_count': len(songs),
                    'song_title': title_plain,
                    'lyric_index': pi + 1,
                    'lyric_count': N,
                    'output_slide': built_slides + 1,
                    'total_slides': total_out,
                    'done_weight': done_weight,
                    'total_weight': total_weight,
                }
                lines = [l['items'] for l in chunk]
                maxw = max(line_w(l) for l in lines)
                wpt = max(maxw * 20 * 1.03 + 6, 100.0); hpt = len(lines) * LINE_PT
                imgW, imgH = int(wpt * 12700), int(hpt * 12700)
                sc = S * (0.86 if len(lines) >= 5 else 1.0)
                fcx, fcy = int(imgW * sc), int(imgH * sc)
                fx = SW // 2 - fcx // 2
                fy = max(int(YC - fcy / 2), int(SH * 0.016))
                if len(lines) >= 5: fy = min(fy, int(SH * 0.836) - fcy)
                e, i_ = emb_no, img_no; emb_no += 1; img_no += 1
                DB.build(lines, int(wpt * 20), work + '/ppt/embeddings/Microsoft_Word_Document%d.docx' % e)
                render_preview(F, lines, wpt, hpt, work + '/ppt/media/sr_image%d.png' % i_)
                bgeo = tpl.bracket
                bw = int(bgeo[2] * tpl.sx); bem = line_w([('t', bracket)]); bsz = max(1000, int(bgeo[4] * tpl.sy))
                need = bem * bsz / 100.0 * 12700 * 1.1 + 200000
                if need > bw:
                    bw = int(min(SW * 0.5, need))
                    if need > SW * 0.5: bsz = max(1400, int(SW * 0.5 / 12700 / 1.1 / bem * 100))
                bx = SW // 2 - bw // 2
                pageno = '%d/%d' % (pi + 1, N)
                xml = lyric_slide_xml(fx, fy, fcx, fcy, imgW, imgH, bracket, bsz, bx, bw, pageno)
                rl = (relhead + LAY + '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/package" Target="../embeddings/Microsoft_Word_Document%d.docx"/>'
                      '<Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/sr_image%d.png"/></Relationships>') % (e, i_)
                emit(xml, rl); global_idx += 1
                built_slides += 1
                done_weight += 1.0
                fl = []
                if any(l['wrapped'] for l in chunk): fl.append(('para', u'Run-on lines were auto-split here - check the line breaks:', [line_text(l['items']) for l in chunk if l['wrapped']]))
                miss = [line_text(l['items']) for l in chunk if l['miss']]
                if miss: fl.append(('furi', u'Kanji without furigana:', miss))
                if pi == 0 or pages[pi - 1][0] is not b:
                    for kind, msg in b['notes']:
                        if kind in ('furi_box', 'align_fail', 'align', 'redundant'): fl.append(('other', msg, []))
                if fl: song_flags.append({'slide': global_idx, 'pos': pageno, 'flags': fl})
                sig_index.setdefault(norm_cmp(''.join(line_text(l['items']) for l in chunk)), []).append((title_plain, global_idx))
            sec['end'] = global_idx; sections.append(sec)
            checklist.append({'song': title_plain, 'first': sec['start'], 'last': sec['end'], 'title_flags': tflags, 'slides': song_flags, 'n': N, 'src': s['src']})

        dups = {}
        for sig, lst in sig_index.items():
            songs_in = sorted(set(t for t, g in lst))
            if len(songs_in) > 1 and len(sig) > 12:
                for t, g in lst: dups.setdefault(t, set()).update(x for x in songs_in if x != t)
        for c in checklist:
            if c['song'] in dups: c['title_flags'].append(u"Some lyric slides are identical to slides in another section with a similar name. Check for duplicates.")

        for sid, rid, fn in new_entries:
            rels = rels.replace('</Relationships>', '<Relationship Id="%s" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/%s"/></Relationships>' % (rid, fn))
        lst = ''.join('<p:sldId id="%s" r:id="%s"/>' % x for x in keep_ids) + ''.join('<p:sldId id="%d" r:id="%s"/>' % (sid, rid) for sid, rid, fn in new_entries)
        pres = re.sub(r'<p:sldIdLst>.*?</p:sldIdLst>', '<p:sldIdLst>' + lst + '</p:sldIdLst>', pres, flags=re.S)
        m = re.search(r'<p14:sectionLst[^>]*>.*?</p14:sectionLst>', pres, re.S)
        if m:
            secxml = m.group(0)
            head = re.match(r'<p14:sectionLst[^>]*>', secxml).group(0)
            old_secs = re.findall(r'<p14:section .*?</p14:section>', secxml, re.S)
            newsec = head + ''.join(old_secs[:len(kept)])
            for sec in sections:
                newsec += '<p14:section name="%s" id="{%s}"><p14:sldIdLst>%s</p14:sldIdLst></p14:section>' % (escape(sec['name'], {'"': '&quot;'}), str(uuid.uuid4()).upper(), ''.join('<p14:sldId id="%d"/>' % i for i in sec['items']))
            pres = pres.replace(secxml, newsec + '</p14:sectionLst>')
        open(pres_path, 'w', encoding='utf8').write(pres)
        open(rels_path, 'w', encoding='utf8').write(rels)
        if 'Extension="png"' not in ct: ct = ct.replace('<Default Extension="rels"', '<Default Extension="png" ContentType="image/png"/><Default Extension="rels"')
        if 'Extension="docx"' not in ct: ct = ct.replace('<Default Extension="rels"', '<Default Extension="docx" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document"/><Default Extension="rels"')
        ct = ct.replace('</Types>', ct_over + '</Types>')
        open(ct_path, 'w', encoding='utf8').write(ct)
        yield {
            'phase': 'package',
            'output_slide': total_out,
            'total_slides': total_out,
            'done_weight': total_weight,
            'total_weight': total_weight,
        }
        # drop orphaned old slides/parts, then zip
        _clean_and_zip(work, out_path)
        return {'checklist': checklist, 'total': global_idx, 'fallback_chars': ''.join(sorted(F.fallback_chars)), 'font_kind': F.kind}
    finally:
        shutil.rmtree(work, ignore_errors=True)
        if tpl is not None:
            shutil.rmtree(tpl.skel, ignore_errors=True)


def build_deck(src_path, out_path, template_path, songs, repair, kept, font, ppp=12, ss=2, song_notes=None, progress=None):
    gen = _build_deck_steps(src_path, out_path, template_path, songs, repair, kept, font, ppp, ss, song_notes, progress)
    while True:
        try:
            next(gen)
        except StopIteration as e:
            return e.value


def _clean_and_zip(work, out_path):
    """Remove slides that are no longer in the slide list (and their orphaned rels targets), then zip."""
    pres = open(work + '/ppt/presentation.xml', encoding='utf8').read()
    rels = open(work + '/ppt/_rels/presentation.xml.rels', encoding='utf8').read()
    live = set(re.findall(r'Target="slides/([^"]+)"', rels))
    ct = open(work + '/[Content_Types].xml', encoding='utf8').read()
    for f in os.listdir(work + '/ppt/slides'):
        if f.endswith('.xml') and f not in live:
            os.remove(work + '/ppt/slides/' + f)
            rp = work + '/ppt/slides/_rels/' + f + '.rels'
            if os.path.exists(rp): os.remove(rp)
            ct = ct.replace('<Override PartName="/ppt/slides/%s" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>' % f, '')
    open(work + '/[Content_Types].xml', 'w', encoding='utf8').write(ct)
    # orphan sweep for notes, embeddings, media not referenced by any remaining rels
    referenced = set()
    for root, d, files in os.walk(work):
        for f in files:
            if f.endswith('.rels'):
                base = os.path.dirname(root)
                for t in re.findall(r'Target="([^"]+)"', open(os.path.join(root, f), encoding='utf8').read()):
                    if t.startswith('http'): continue
                    p = os.path.normpath(os.path.join(base, t)) if not t.startswith('/') else os.path.normpath(work + t)
                    referenced.add(p)
    for sub in ('notesSlides', 'embeddings', 'media'):
        dd = os.path.join(work, 'ppt', sub)
        if not os.path.isdir(dd): continue
        for f in os.listdir(dd):
            p = os.path.normpath(os.path.join(dd, f))
            if os.path.isfile(p) and p not in referenced:
                os.remove(p)
                ct = open(work + '/[Content_Types].xml', encoding='utf8').read()
                ct = re.sub(r'<Override PartName="/ppt/%s/%s"[^>]*/>' % (sub, re.escape(f)), '', ct)
                open(work + '/[Content_Types].xml', 'w', encoding='utf8').write(ct)
        rd = os.path.join(dd, '_rels')
        if os.path.isdir(rd):
            for f in os.listdir(rd):
                if not os.path.exists(os.path.join(dd, f[:-5])): os.remove(os.path.join(rd, f))
    if os.path.exists(out_path): os.remove(out_path)
    with zipfile.ZipFile(out_path, 'w', zipfile.ZIP_DEFLATED) as zo:
        zo.write(work + '/[Content_Types].xml', '[Content_Types].xml')
        for root, d, files in os.walk(work):
            for f in files:
                full = os.path.join(root, f); arc = os.path.relpath(full, work)
                if arc != '[Content_Types].xml': zo.write(full, arc)