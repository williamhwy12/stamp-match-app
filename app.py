"""
🔖 智能盖章页匹配 — 网页版
启动: streamlit run app.py
"""

import streamlit as st
import os, sys, re, json, shutil, tempfile, zipfile, io
from pathlib import Path
from difflib import SequenceMatcher
from collections import Counter
from PIL import Image
from docx import Document
from docx.shared import Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from lxml import etree
import fitz  # PyMuPDF
import imagehash

# ===== 页面设置 =====
st.set_page_config(page_title="智能盖章页匹配", page_icon="🔖", layout="wide")
st.title("🔖 智能盖章页匹配")
st.caption("上传盖章页 PDF 和 Word 文档，自动匹配印章并输出")

# ===== OCR 引擎 =====
_SWIFT_SCRIPT = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'ocr_vision.swift')
_OCR_ENGINE = None

def _init_ocr():
    global _OCR_ENGINE
    if _OCR_ENGINE:
        return _OCR_ENGINE
    if sys.platform == 'darwin' and os.path.exists(_SWIFT_SCRIPT):
        _OCR_ENGINE = 'swift'
    else:
        try:
            import pytesseract
            pytesseract.get_tesseract_version()
            _OCR_ENGINE = 'tesseract'
        except Exception:
            st.error("未找到 OCR 引擎！macOS 需要 ocr_vision.swift，Windows/Linux 需要 Tesseract-OCR")
            st.stop()
    return _OCR_ENGINE

def _ocr_image(image_path):
    engine = _init_ocr()
    if engine == 'swift':
        import subprocess
        r = subprocess.run(['swift', _SWIFT_SCRIPT, image_path],
                          capture_output=True, text=True, timeout=30)
        return r.stdout.strip()
    elif engine == 'tesseract':
        import pytesseract
        img = Image.open(image_path)
        return (pytesseract.image_to_string(img, lang='chi_sim+eng') or '').strip()
    return ''

# ===== 标题提取 =====
def extract_title(text):
    if not text:
        return None
    text_clean = text.replace('\n', '').replace(' ', '')
    patterns = [
        r'《(.+?)》', r'《(.+?)[）\)]', r'为《(.+?)(?:》|[）\)])?之',
        r'(关于.{5,80}?(?:确认函|的说明|的情况说明|告知函))',
        r'(关于.{5,100}?(?:说明|函))', r'(廉洁从业.{2,20}?函)',
    ]
    for pat in patterns:
        m = re.search(pat, text_clean, re.DOTALL)
        if m:
            title = m.group(1).strip()
            if len(title) >= 5:
                return title
    return None

# ===== 繁简归一 =====
_SIMP_MAP = {
    '況': '况', '説': '说', '關': '关', '於': '于',
    '時': '时', '動': '动', '務': '务', '業': '业',
    '權': '权', '體': '体', '處': '处', '機': '机',
    '構': '构', '製': '制', '會': '会', '員': '员',
    '總': '总', '則': '则', '際': '际', '後': '后',
}

def _detect_common_prefix(stamp_ocr):
    prefixes = []
    for sinfo in stamp_ocr.values():
        title = sinfo.get('title', '')
        if not title:
            continue
        m = re.search(r'^(.+?)关于', title)
        if m:
            prefixes.append(m.group(1))
    if not prefixes:
        return ''
    prefix_counts = Counter(prefixes)
    most_common, count = prefix_counts.most_common(1)[0]
    return most_common if count >= 3 else ''

def _clean_title(title, common_prefix=''):
    if not title:
        return ""
    t = title
    if common_prefix:
        t = t.replace(common_prefix, '')
    t = t.strip().lstrip('关于').strip()
    for trad, simp in _SIMP_MAP.items():
        t = t.replace(trad, simp)
    return t

# ===== Word 末页文字提取 =====
def _extract_docx_last_page(file_bytes):
    with zipfile.ZipFile(io.BytesIO(file_bytes)) as z:
        xml = z.read('word/document.xml').decode('utf-8', errors='ignore')
    breaks = list(re.finditer(r'<w:br\s[^>]*w:type\s*=\s*"page"[^>]*/?>', xml))
    tail = xml[breaks[-1].start():] if breaks else xml[-len(xml)//3:]
    text = re.sub(r'<[^>]+>', '', tail)
    return re.sub(r'\s+', ' ', text).strip()

# ===== 印章插入 =====
def insert_stamp_to_docx(docx_bytes, stamp_path):
    """在内存中处理 docx，返回 bytes"""
    import tempfile
    with tempfile.NamedTemporaryFile(suffix='.docx', delete=False) as tmp_in:
        tmp_in.write(docx_bytes)
        tmp_in_path = tmp_in.name

    with tempfile.NamedTemporaryFile(suffix='.docx', delete=False) as tmp_out:
        tmp_out_path = tmp_out.name

    try:
        doc = Document(tmp_in_path)
        img = Image.open(stamp_path)
        img_w, img_h = img.size

        page_w_emu = int(210 * 36000)
        page_h_emu = int(297 * 36000)
        ratio = img_w / img_h
        if ratio > (210 / 297):
            pic_h_emu = page_h_emu
            pic_w_emu = int(pic_h_emu * ratio)
        else:
            pic_w_emu = page_w_emu
            pic_h_emu = int(pic_w_emu / ratio)
        offset_x = (page_w_emu - pic_w_emu) // 2
        offset_y = (page_h_emu - pic_h_emu) // 2

        img_para = doc.add_paragraph()
        img_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        img_run = img_para.add_run()
        inline_shape = img_run.add_picture(stamp_path, width=Cm(21), height=Cm(29.7))
        inline = inline_shape._inline

        blip_elem = inline.find('.//{http://schemas.openxmlformats.org/drawingml/2006/main}blip')
        docPr_elem = inline.find('.//{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}docPr')
        if blip_elem is None:
            return docx_bytes

        r_embed = blip_elem.get('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed')
        docPr_id = docPr_elem.get('id') if docPr_elem is not None else '1'

        WP = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing'
        A = 'http://schemas.openxmlformats.org/drawingml/2006/main'
        PIC = 'http://schemas.openxmlformats.org/drawingml/2006/picture'
        R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'

        anchor = etree.SubElement(inline.getparent(), f'{{{WP}}}anchor',
                                  nsmap={'wp': WP, 'a': A, 'pic': PIC, 'r': R})
        for attr, val in [
            ('distT', '0'), ('distB', '0'), ('distL', '0'), ('distR', '0'),
            ('simplePos', '0'), ('relativeHeight', '251658240'),
            ('behindDoc', '0'), ('locked', '0'),
            ('layoutInCell', '1'), ('allowOverlap', '1'),
        ]:
            anchor.set(attr, val)

        sp = etree.SubElement(anchor, f'{{{WP}}}simplePos')
        sp.set('x', '0'); sp.set('y', '0')
        for tag, off in [('positionH', offset_x), ('positionV', offset_y)]:
            p = etree.SubElement(anchor, f'{{{WP}}}{tag}')
            p.set('relativeFrom', 'page')
            etree.SubElement(p, f'{{{WP}}}posOffset').text = str(off)
        ext = etree.SubElement(anchor, f'{{{WP}}}extent')
        ext.set('cx', str(pic_w_emu)); ext.set('cy', str(pic_h_emu))
        eff = etree.SubElement(anchor, f'{{{WP}}}effectExtent')
        for a in ['l', 't', 'r', 'b']:
            eff.set(a, '0')
        etree.SubElement(anchor, f'{{{WP}}}wrapNone')
        dp = etree.SubElement(anchor, f'{{{WP}}}docPr')
        dp.set('id', str(docPr_id)); dp.set('name', 'StampImage')
        cgp = etree.SubElement(anchor, f'{{{WP}}}cNvGraphicFramePr')
        gfl = etree.SubElement(cgp, f'{{{A}}}graphicFrameLocks')
        gfl.set('noChangeAspect', '1')
        g = etree.SubElement(anchor, f'{{{A}}}graphic')
        gd = etree.SubElement(g, f'{{{A}}}graphicData')
        gd.set('uri', 'http://schemas.openxmlformats.org/drawingml/2006/picture')
        pic = etree.SubElement(gd, f'{{{PIC}}}pic')
        nvp = etree.SubElement(pic, f'{{{PIC}}}nvPicPr')
        cnp = etree.SubElement(nvp, f'{{{PIC}}}cNvPr')
        cnp.set('id', '0'); cnp.set('name', 'StampImage')
        etree.SubElement(nvp, f'{{{PIC}}}cNvPicPr')
        bf = etree.SubElement(pic, f'{{{PIC}}}blipFill')
        blip = etree.SubElement(bf, f'{{{A}}}blip')
        blip.set(f'{{{R}}}embed', r_embed)
        stretch = etree.SubElement(bf, f'{{{A}}}stretch')
        etree.SubElement(stretch, f'{{{A}}}fillRect')
        spp = etree.SubElement(pic, f'{{{PIC}}}spPr')
        xfrm = etree.SubElement(spp, f'{{{A}}}xfrm')
        off2 = etree.SubElement(xfrm, f'{{{A}}}off')
        off2.set('x', '0'); off2.set('y', '0')
        ext2 = etree.SubElement(xfrm, f'{{{A}}}ext')
        ext2.set('cx', str(pic_w_emu)); ext2.set('cy', str(pic_h_emu))
        prst = etree.SubElement(spp, f'{{{A}}}prstGeom')
        prst.set('prst', 'rect')
        etree.SubElement(prst, f'{{{A}}}avLst')
        inline.getparent().remove(inline)

        doc.save(tmp_out_path)
        with open(tmp_out_path, 'rb') as f:
            return f.read()
    finally:
        os.unlink(tmp_in_path)
        if os.path.exists(tmp_out_path):
            os.unlink(tmp_out_path)

# ===== 主处理流程 =====
def process(pdf_bytes, word_files):
    """核心处理：pdf_bytes + {filename: bytes} → {filename: docx_bytes} + report"""
    work_dir = tempfile.mkdtemp(prefix='stamp_match_')
    stamps_dir = os.path.join(work_dir, 'stamps')
    os.makedirs(stamps_dir)

    try:
        # ⓪ PDF → 图片
        pdf_path = os.path.join(work_dir, 'input.pdf')
        with open(pdf_path, 'wb') as f:
            f.write(pdf_bytes)
        pdf_doc = fitz.open(pdf_path)
        total = len(pdf_doc)

        progress = st.progress(0, "提取 PDF 页面...")
        jpg_dir = os.path.join(work_dir, 'jpg_all')
        os.makedirs(jpg_dir)
        for i in range(total):
            pix = pdf_doc[i].get_pixmap(dpi=200)
            pix.save(os.path.join(jpg_dir, f'page_{i+1:03d}.jpg'))
            progress.progress((i + 1) / (total + len(word_files) + 2), f"提取 PDF 页面 {i+1}/{total}")
        pdf_doc.close()

        # ① OCR + 去重
        progress.progress(total / (total + len(word_files) + 2), "OCR 识别印章...")
        ocr_results = {}
        for i in range(total):
            fpath = os.path.join(jpg_dir, f'page_{i+1:03d}.jpg')
            ocr_text = _ocr_image(fpath)
            title = extract_title(ocr_text)
            ocr_results[i] = {'ocr': ocr_text, 'title': title}

        # OCR辅助去重
        seen = {}
        kept = []
        for i in range(total):
            fpath = os.path.join(jpg_dir, f'page_{i+1:03d}.jpg')
            img = Image.open(fpath)
            ph = str(imagehash.phash(img))
            if ph in seen:
                prev_idx, prev_title = seen[ph]
                curr_title = ocr_results[i]['title']
                if curr_title and prev_title and curr_title == prev_title:
                    continue
            seen[ph] = (i, ocr_results[i]['title'])
            kept.append(i)

        # 保存图片并建立 OCR 字典
        stamp_ocr = {}
        counter = 1
        common_prefix = _detect_common_prefix({str(k): ocr_results[k] for k in kept})
        for idx in kept:
            title = ocr_results[idx]['title']
            if title:
                clean = title
                if common_prefix:
                    clean = clean.replace(common_prefix, '').strip()
                safe_name = re.sub(r'[\\/:*?"<>|]', '', clean[:60])
                out_name = f'{counter:03d}_{safe_name}.jpg'
            else:
                out_name = f'{counter:03d}_page_{idx+1:03d}.jpg'
            src = os.path.join(jpg_dir, f'page_{idx+1:03d}.jpg')
            dst = os.path.join(stamps_dir, out_name)
            shutil.copy(src, dst)
            stamp_ocr[out_name] = ocr_results[idx]
            counter += 1

        # ② 提取 Word 标题
        word_texts = {}
        for i, (wf_name, wf_bytes) in enumerate(word_files.items()):
            progress.progress((total + i + 1) / (total + len(word_files) + 2), f"处理 Word: {wf_name}")
            if wf_name.endswith('.docx'):
                text = _extract_docx_last_page(wf_bytes)
            else:
                text = ""
            title = extract_title(text) if text else None
            word_texts[wf_name] = {'last_page_text': text, 'title': title}

        # ③ 匹配
        available_stamps = {sf: si for sf, si in stamp_ocr.items() if si['title']}
        results_map = {}

        for wf, winfo in word_texts.items():
            w_short = _clean_title(winfo.get('title', ''), common_prefix)
            if not w_short:
                continue
            for sf, sinfo in available_stamps.items():
                s_short = _clean_title(sinfo['title'], common_prefix)
                if w_short == s_short:
                    results_map[wf] = {'word': wf, 'stamp': sf, 'score': 1.0,
                                       'method': '标题精确匹配', 'status': 'matched'}
                    break

        # OCR纠错 ≥90%
        remaining = {wf: wi for wf, wi in word_texts.items() if wf not in results_map}
        for wf, winfo in remaining.items():
            w_short = _clean_title(winfo.get('title', ''), common_prefix)
            if not w_short:
                continue
            best_sf, best_score = None, 0
            for sf, sinfo in available_stamps.items():
                s_short = _clean_title(sinfo['title'], common_prefix)
                score = SequenceMatcher(None, w_short, s_short).ratio()
                if score > best_score:
                    best_score, best_sf = score, sf
            if best_sf and best_score >= 0.90:
                results_map[wf] = {'word': wf, 'stamp': best_sf, 'score': round(best_score, 3),
                                   'method': f'OCR纠错({best_score:.1%})', 'status': 'matched'}

        # ④ 插入印章
        output = {}
        matched = [r for r in results_map.values() if r['status'] == 'matched']
        for i, r in enumerate(matched):
            progress.progress((total + len(word_files) + i + 1) / (total + len(word_files) + len(matched) + 2),
                            f"插入印章: {r['word'][:30]}")
            wf_bytes = word_files[r['word']]
            stamp_path = os.path.join(stamps_dir, r['stamp'])
            try:
                result_bytes = insert_stamp_to_docx(wf_bytes, stamp_path)
                output[r['word']] = result_bytes
            except Exception:
                output[r['word']] = wf_bytes

        # 未匹配的原样输出
        for wf, wf_bytes in word_files.items():
            if wf not in output:
                output[wf] = wf_bytes

        progress.empty()

        # 报告
        matched_list = list(results_map.values())
        unmatched_list = [{'word': wf} for wf in word_files if wf not in results_map]
        report = {
            'summary': {'total': len(word_files), 'matched': len(matched_list),
                        'unmatched': len(unmatched_list),
                        'stamps_used': len(set(r['stamp'] for r in matched_list))},
            'matched': [{'word': r['word'], 'stamp': r['stamp'],
                        'score': r['score'], 'method': r['method']} for r in matched_list],
            'unmatched': unmatched_list,
        }

        return output, report, stamps_dir

    finally:
        pass  # Keep work_dir for stamp images


# ===== UI =====
col1, col2 = st.columns(2)

with col1:
    st.subheader("📄 盖章页 PDF")
    pdf_file = st.file_uploader("上传盖章页汇总 PDF", type=["pdf"], key="pdf")

with col2:
    st.subheader("📁 Word 文档")
    word_files = st.file_uploader("上传 Word 文档（可多选）", type=["docx", "doc"],
                                  accept_multiple_files=True, key="words")

if pdf_file and word_files:
    word_dict = {f.name: f.read() for f in word_files}

    if st.button("🚀 开始匹配", type="primary", use_container_width=True):
        with st.spinner("处理中..."):
            output, report, stamps_dir = process(pdf_file.read(), word_dict)

        # === 结果展示 ===
        s = report['summary']
        st.success(f"✅ 匹配完成！成功 {s['matched']}/{s['total']}，未匹配 {s['unmatched']}")

        # 匹配结果表格
        if report['matched']:
            st.subheader("📊 匹配结果")
            rows = []
            for r in report['matched']:
                rows.append({
                    "Word 文件": r['word'][:50],
                    "印章": r['stamp'],
                    "方式": r['method'],
                    "分数": f"{r['score']:.0%}" if r['score'] < 1 else "100%"
                })
            st.dataframe(rows, use_container_width=True, hide_index=True)

        if report['unmatched']:
            st.warning(f"⚠️ {len(report['unmatched'])} 个文件未匹配")
            for u in report['unmatched']:
                st.caption(f"  • {u['word']}")

        # === 打包下载 ===
        st.subheader("📥 下载结果")
        zip_buffer = io.BytesIO()
        with zipfile.ZipFile(zip_buffer, 'w', zipfile.ZIP_DEFLATED) as zf:
            for fname, fbytes in output.items():
                zf.writestr(fname, fbytes)
            # 也加入印章图片供参考
            for sf in os.listdir(stamps_dir):
                if sf.endswith('.jpg'):
                    zf.write(os.path.join(stamps_dir, sf), f"印章图片/{sf}")
            # 加入报告
            zf.writestr("匹配报告.json", json.dumps(report, ensure_ascii=False, indent=2))
            md = f"# 匹配报告\n\n- 总计: {s['total']}\n- 成功: {s['matched']}\n- 未匹配: {s['unmatched']}\n"
            zf.writestr("匹配报告.md", md)

        st.download_button(
            label=f"📥 下载全部结果（{len(output)} 个文件）",
            data=zip_buffer.getvalue(),
            file_name="盖章页匹配结果.zip",
            mime="application/zip",
            use_container_width=True,
        )

        # 清理
        shutil.rmtree(os.path.dirname(stamps_dir), ignore_errors=True)
