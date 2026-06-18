#!/usr/bin/env python3
"""
智能盖章页匹配 — 一键完整流水线

用法:
  python3 stamp_match.py --pdf 盖章页汇总.pdf --words 说明性文件/ --output 结果目录/

流程:
  ⓪ PDF→图片   PyMuPDF 直接提取全部页面（不走 pdf-smart-split）
  ① OCR 印章    Swift Vision 识别全部印章文字
  ② OCR 去重    同 pHash + 同标题 → 才去重（不同标题的相似版面保留）
  ③ 提取 Word   解压 docx 读取末页文字，提取标题
  ④ 文本匹配    精确匹配 + OCR纠错≥90%（去公共前缀 + 繁简归一）
  ⑤ 插入印章    浮于文字上方、充满整个页面（wp:anchor）
  ⑥ 转 PDF      优先 LibreOffice headless → Word后台 → docx2pdf降级
  ⑦ 输出报告    JSON + Markdown 匹配报告
"""

import os, sys, re, json, subprocess, shutil, zipfile, argparse, tempfile
from pathlib import Path
from difflib import SequenceMatcher

from PIL import Image
from docx import Document
from docx.shared import Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from lxml import etree

# ===== OCR：macOS 用 Swift Vision，Windows 用 Tesseract =====
_SELF_DIR = os.path.dirname(os.path.abspath(__file__))
_SWIFT_SCRIPT = os.path.join(_SELF_DIR, 'ocr_vision.swift')
if not os.path.exists(_SWIFT_SCRIPT):
    _SWIFT_SCRIPT = os.path.expanduser('~/.claude/skills/pdf-smart-split/scripts/ocr_vision.swift')

_OCR_ENGINE = None


def _init_ocr():
    """检测可用 OCR 引擎"""
    global _OCR_ENGINE
    if _OCR_ENGINE:
        return _OCR_ENGINE
    if sys.platform == 'darwin' and os.path.exists(_SWIFT_SCRIPT):
        _OCR_ENGINE = 'swift'
        return _OCR_ENGINE
    try:
        import pytesseract
        pytesseract.get_tesseract_version()
        _OCR_ENGINE = 'tesseract'
        return _OCR_ENGINE
    except Exception:
        pass
    print("   ❌ 未找到可用 OCR 引擎！")
    print("   macOS: 需要 ocr_vision.swift（已包含在工具包中）")
    print("   Windows: 需安装 Tesseract-OCR: https://github.com/UB-Mannheim/tesseract/wiki")
    print("   安装后运行: pip3 install pytesseract")
    sys.exit(1)


def _ocr_image(image_path):
    """OCR 识别单张图片，返回文字"""
    engine = _init_ocr()
    if engine == 'swift':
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
    """从文本中提取文档标题（V2：支持OCR错误、无书名号格式）"""
    if not text:
        return None
    text_clean = text.replace('\n', '').replace(' ', '')
    patterns = [
        r'《(.+?)》',                                     # 标准书名号
        r'《(.+?)[）\)]',                                 # OCR错误：》→）
        r'为《(.+?)(?:》|[）\)])?之',                      # "为《...》之盖章页"格式
        r'(关于.{5,80}?(?:确认函|的说明|的情况说明|告知函))',  # 无书名号
        r'(关于.{5,100}?(?:说明|函))',                     # 兜底
        r'(廉洁从业.{2,20}?函)',                           # 特殊格式
    ]
    for pat in patterns:
        m = re.search(pat, text_clean, re.DOTALL)
        if m:
            title = m.group(1).strip()
            if len(title) >= 5:
                return title
    return None


# ===== 步骤①: OCR 印章图片 =====
def ocr_stamps(stamp_dir):
    """OCR 识别所有印章图片"""
    print("=" * 60)
    print("① OCR 印章图片")

    stamps = sorted([f for f in os.listdir(stamp_dir)
                     if f.lower().endswith(('.jpg', '.jpeg', '.png'))])

    if not stamps:
        print("   ❌ 未找到印章图片，请先运行 pdf-smart-split --image-only")
        return {}

    stamp_ocr = {}
    for i, sf in enumerate(stamps):
        fpath = os.path.join(stamp_dir, sf)
        text = _ocr_image(fpath)
        title = extract_title(text)
        stamp_ocr[sf] = {'ocr': text, 'title': title}

        if (i + 1) % 10 == 0:
            print(f"   [{i+1}/{len(stamps)}]")

    ocr_path = os.path.join(stamp_dir, 'stamp_ocr.json')
    with open(ocr_path, 'w') as f:
        json.dump(stamp_ocr, f, ensure_ascii=False, indent=2)

    titled = sum(1 for v in stamp_ocr.values() if v['title'])
    print(f"   ✅ OCR完成，{titled}/{len(stamps)} 识别到标题")
    return stamp_ocr


# ===== 步骤②: 提取 Word 末页文字 =====
def extract_word_texts(word_dir):
    """提取所有 Word 文档末页文字"""
    print("\n" + "=" * 60)
    print("② 提取 Word 末页文字")

    words = sorted([f for f in os.listdir(word_dir)
                    if f.lower().endswith(('.docx', '.doc'))
                    and not f.startswith('~$')])

    word_texts = {}
    for i, wf in enumerate(words):
        wpath = os.path.join(word_dir, wf)
        try:
            if wf.endswith('.docx'):
                text = _extract_docx_last_page(wpath)
            else:
                text = _extract_doc_last_page(wpath)
        except Exception as e:
            print(f"   ⚠️ {wf[:50]}... 读取失败: {e}")
            text = ""

        title = extract_title(text) if text else None
        word_texts[wf] = {'last_page_text': text, 'title': title}

        if (i + 1) % 10 == 0:
            print(f"   [{i+1}/{len(words)}]")

    titled = sum(1 for v in word_texts.values() if v['title'])
    print(f"   ✅ 提取完成，{titled}/{len(words)} 识别到标题")
    return word_texts


def _extract_docx_last_page(docx_path):
    """从 docx 提取最后一页文字（基于手动分页符）"""
    with zipfile.ZipFile(docx_path, 'r') as z:
        xml = z.read('word/document.xml').decode('utf-8', errors='ignore')

    breaks = list(re.finditer(r'<w:br\s[^>]*w:type\s*=\s*"page"[^>]*/?>', xml))
    tail = xml[breaks[-1].start():] if breaks else xml[-len(xml)//3:]
    text = re.sub(r'<[^>]+>', '', tail)
    return re.sub(r'\s+', ' ', text).strip()


def _extract_doc_last_page(doc_path):
    """从旧 .doc 提取文字（通过 textutil）"""
    r = subprocess.run(['textutil', '-convert', 'txt', '-stdout', doc_path],
                       capture_output=True, text=True, timeout=30)
    text = (r.stdout.strip() or '')
    return text[-500:] if len(text) > 500 else text


# ===== 步骤③: 匹配（精确 + OCR纠错≥90%）=====

# 常见 OCR 繁简差异归一化
_SIMP_MAP = {
    '況': '况', '説': '说', '關': '关', '於': '于',
    '時': '时', '動': '动', '務': '务', '業': '业',
    '權': '权', '體': '体', '處': '处', '機': '机',
    '構': '构', '製': '制', '會': '会', '員': '员',
    '總': '总', '則': '则', '際': '际', '後': '后',
}


def _detect_common_prefix(stamp_ocr):
    """自动检测印章标题中的公共前缀（公司名），无需硬编码"""
    prefixes = []
    for sinfo in stamp_ocr.values():
        title = sinfo.get('title', '')
        if not title:
            continue
        # 提取「关于」之前的部分作为候选公司名
        m = re.search(r'^(.+?)关于', title)
        if m:
            prefixes.append(m.group(1))
        # 也尝试「之」之前（如"为《...》之盖章页"）
        elif '关于' not in title and len(title) > 5:
            # 无「关于」的标题，取前几个字作为候选
            prefixes.append(title[:min(15, len(title))])

    if not prefixes:
        return ''

    # 找出现次数最多的前缀
    from collections import Counter
    prefix_counts = Counter(prefixes)
    most_common_prefix, count = prefix_counts.most_common(1)[0]

    # 至少出现 3 次才认为是公共前缀
    if count >= 3:
        return most_common_prefix
    return ''


def _clean_title(title, common_prefix=''):
    """清理标题：去公共前缀、去'关于'前缀、去空白、繁简归一"""
    if not title:
        return ""
    t = title
    if common_prefix:
        t = t.replace(common_prefix, '')
    t = t.strip().lstrip('关于').strip()
    for trad, simp in _SIMP_MAP.items():
        t = t.replace(trad, simp)
    return t


def match_stamps(stamp_ocr, word_texts):
    """将 Word 文档与印章图片进行精确标题匹配 + OCR 纠错兜底"""
    print("\n" + "=" * 60)
    print("③ 文本匹配 Word ↔ 印章（精确 + OCR纠错≥90%）")

    # 自动检测公共前缀（公司名），无需硬编码
    common_prefix = _detect_common_prefix(stamp_ocr)
    if common_prefix:
        print(f"   🔍 自动检测公共前缀: 「{common_prefix}」")

    available_stamps = {sf: sinfo for sf, sinfo in stamp_ocr.items() if sinfo['title']}
    word_list = [(wf, winfo) for wf, winfo in word_texts.items()]

    results_map = {}

    # ===== Round 1: 标题精确匹配 =====
    for wf, winfo in word_list:
        w_short = _clean_title(winfo.get('title', ''), common_prefix)
        if not w_short:
            continue
        for sf, sinfo in available_stamps.items():
            s_short = _clean_title(sinfo['title'], common_prefix)
            if w_short == s_short:
                results_map[wf] = {
                    'word': wf, 'stamp': sf, 'score': 1.0,
                    'method': '标题精确匹配', 'status': 'matched',
                    'word_title': winfo.get('title'),
                    'stamp_title': sinfo['title'],
                }
                break

    print(f"   → 精确匹配: {len(results_map)} 个")

    # ===== Round 2: OCR 纠错兜底（≥90%，捕获 OCR 漏字/错字）=====
    OCR_FIX_THRESHOLD = 0.90
    remaining_words = [(wf, winfo) for wf, winfo in word_list if wf not in results_map]
    r2_count = 0
    for wf, winfo in remaining_words:
        w_short = _clean_title(winfo.get('title', ''), common_prefix)
        if not w_short:
            continue
        best_sf, best_score = None, 0
        for sf, sinfo in available_stamps.items():
            s_short = _clean_title(sinfo['title'], common_prefix)
            score = SequenceMatcher(None, w_short, s_short).ratio()
            if score > best_score:
                best_score, best_sf = score, sf
        if best_sf and best_score >= OCR_FIX_THRESHOLD:
            results_map[wf] = {
                'word': wf, 'stamp': best_sf, 'score': round(best_score, 3),
                'method': f'OCR纠错({best_score:.1%})', 'status': 'matched',
                'word_title': winfo.get('title'),
                'stamp_title': available_stamps[best_sf]['title'],
            }
            r2_count += 1

    if r2_count > 0:
        print(f"   → OCR纠错匹配: {r2_count} 个")
    else:
        print(f"   → OCR纠错匹配: 0 个")

    # ===== 构建最终结果 =====
    results = []
    for wf, winfo in word_list:
        if wf in results_map:
            results.append(results_map[wf])
        else:
            results.append({
                'word': wf,
                'stamp': None,
                'score': 0,
                'method': '无匹配',
                'status': 'no_match',
                'word_title': winfo.get('title'),
                'stamp_title': None,
            })

    for r in results:
        emoji = "✅" if r['status'] == 'matched' else "❌"
        stamp_name = r['stamp'] or '—'
        print(f"   {emoji} {r['word'][:55]}... → {stamp_name} ({r['method']})")

    matched_stamps = [r['stamp'] for r in results if r['status'] == 'matched']
    unique_stamps = len(set(matched_stamps))
    reused = len(matched_stamps) - unique_stamps
    print(f"\n   📊 匹配成功: {len(matched_stamps)}/{len(results)}（印章: {unique_stamps} 个，复用 {reused} 次）")
    return results


# ===== 步骤④: 插入印章图片 =====
def insert_stamp_to_docx(docx_path, stamp_path, output_path=None):
    """将印章图片插入 Word 末页（浮于文字上方、充满页面），保存到 output_path"""
    doc = Document(docx_path)

    img = Image.open(stamp_path)
    img_w, img_h = img.size

    # A4 页面 EMU
    page_w_emu = int(210 * 36000)
    page_h_emu = int(297 * 36000)

    # 等比例缩放
    ratio = img_w / img_h
    page_ratio = 210 / 297
    if ratio > page_ratio:
        pic_h_emu = page_h_emu
        pic_w_emu = int(pic_h_emu * ratio)
    else:
        pic_w_emu = page_w_emu
        pic_h_emu = int(pic_w_emu / ratio)

    offset_x = (page_w_emu - pic_w_emu) // 2
    offset_y = (page_h_emu - pic_h_emu) // 2

    # 添加图片段落
    img_para = doc.add_paragraph()
    img_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    img_run = img_para.add_run()

    inline_shape = img_run.add_picture(stamp_path, width=Cm(21), height=Cm(29.7))
    inline = inline_shape._inline

    blip_elem = inline.find('.//{http://schemas.openxmlformats.org/drawingml/2006/main}blip')
    docPr_elem = inline.find('.//{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}docPr')

    if blip_elem is None:
        return False

    r_embed = blip_elem.get('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed')
    docPr_id = docPr_elem.get('id') if docPr_elem is not None else '1'

    # 命名空间
    WP = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing'
    A = 'http://schemas.openxmlformats.org/drawingml/2006/main'
    PIC = 'http://schemas.openxmlformats.org/drawingml/2006/picture'
    R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'

    # 构建浮动 anchor 元素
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

    for tag, offset in [('positionH', offset_x), ('positionV', offset_y)]:
        p = etree.SubElement(anchor, f'{{{WP}}}{tag}')
        p.set('relativeFrom', 'page')
        etree.SubElement(p, f'{{{WP}}}posOffset').text = str(offset)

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

    # graphic → picture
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
    off = etree.SubElement(xfrm, f'{{{A}}}off')
    off.set('x', '0'); off.set('y', '0')
    ext2 = etree.SubElement(xfrm, f'{{{A}}}ext')
    ext2.set('cx', str(pic_w_emu)); ext2.set('cy', str(pic_h_emu))
    prst = etree.SubElement(spp, f'{{{A}}}prstGeom')
    prst.set('prst', 'rect')
    etree.SubElement(prst, f'{{{A}}}avLst')

    # 删除原始 inline
    inline.getparent().remove(inline)

    # 保存到输出路径
    if output_path:
        doc.save(output_path)
    return True


# ===== 步骤⑤: 生成报告 =====
def generate_report(results, output_dir):
    """生成 JSON + Markdown 匹配报告"""
    print("\n" + "=" * 60)
    print("⑤ 生成报告")

    matched = [r for r in results if r['status'] == 'matched']
    unmatched = [r for r in results if r['status'] != 'matched']

    # JSON 报告
    report = {
        'summary': {
            'total_word': len(results),
            'matched': len(matched),
            'unmatched': len(unmatched),
            'stamps_used': len(set(r['stamp'] for r in matched)),
        },
        'matched': [{
            'word': r['word'], 'stamp': r['stamp'],
            'score': r['score'], 'method': r['method'],
        } for r in matched],
        'unmatched': [{
            'word': r['word'], 'reason': f"最佳匹配分数 {r['score']:.2f} 低于阈值",
        } for r in unmatched],
    }

    json_path = os.path.join(output_dir, '匹配报告.json')
    with open(json_path, 'w') as f:
        json.dump(report, f, ensure_ascii=False, indent=2)

    # Markdown 报告
    md = f"""# 盖章页匹配报告

## 📊 概览

| 项目 | 数量 |
|------|------|
| Word 文档总数 | {len(results)} |
| ✅ 匹配成功 | {len(matched)} |
| ❌ 匹配失败 | {len(unmatched)} |
| 使用的印章数 | {report['summary']['stamps_used']} |

## ✅ 匹配成功 ({len(matched)} 个)

| # | Word 文件 | 印章 | 匹配方式 | 分数 |
|---|----------|------|----------|------|
"""
    for i, r in enumerate(matched, 1):
        md += f"| {i} | {r['word'][:50]} | {r['stamp']} | {r['method']} | {r['score']:.0%} |\n"

    if unmatched:
        md += f"\n## ❌ 匹配失败 ({len(unmatched)} 个)\n\n"
        md += "| # | Word 文件 | 最近印章 | 分数 |\n"
        md += "|---|----------|----------|------|\n"
        for i, r in enumerate(unmatched, 1):
            md += f"| {i} | {r['word'][:50]} | {r.get('stamp', '—')} | {r.get('score', 0):.0%} |\n"

    md_path = os.path.join(output_dir, '匹配报告.md')
    with open(md_path, 'w') as f:
        f.write(md)

    print(f"   ✅ JSON报告 → {json_path}")
    print(f"   ✅ MD报告 → {md_path}")
    return report


# ===== 主流程 =====
def _normalize_docx_name(filename):
    """确保文件名以 .docx 结尾（.doc → .docx）"""
    if filename.endswith('.doc') and not filename.endswith('.docx'):
        return filename[:-4] + '.docx'
    return filename


# ===== PDF 转换（无弹窗） =====
def _convert_to_pdf_headless(output_dir, matched):
    """将匹配成功的 docx 转为 PDF，优先使用 LibreOffice（无弹窗），降级用 Word AppleScript"""
    import glob

    # 构建匹配成功的 docx 文件路径列表
    matched_names = set(_normalize_docx_name(r['word']) for r in matched)
    docx_files = []
    for f in sorted(os.listdir(output_dir)):
        if f.endswith('.docx') and f in matched_names:
            docx_files.append(os.path.join(output_dir, f))

    if not docx_files:
        print("   无文件需要转换")
        return 0

    # 策略 A：尝试 LibreOffice headless（完全无弹窗）
    soffice_paths = [
        '/Applications/LibreOffice.app/Contents/MacOS/soffice',
        'soffice',
    ]
    soffice_bin = None
    for sp in soffice_paths:
        if shutil.which(sp) or os.path.exists(sp):
            soffice_bin = sp
            break

    if soffice_bin:
        try:
            print(f"   [LibreOffice headless] 转换 {len(docx_files)} 个文件...")
            result = subprocess.run(
                [soffice_bin, '--headless', '--convert-to', 'pdf',
                 '--outdir', output_dir] + docx_files,
                capture_output=True, text=True, timeout=300
            )
            pdf_count = sum(1 for f in docx_files
                          if os.path.exists(f.replace('.docx', '.pdf')))
            if pdf_count > 0:
                return pdf_count
            else:
                print(f"   ⚠️ LibreOffice 未生成 PDF，降级到 Word")
        except Exception as e:
            print(f"   ⚠️ LibreOffice 失败: {e}，降级到 Word")

    # 策略 B：AppleScript + Word（隐藏窗口）
    try:
        print(f"   [Word 后台模式] 转换 {len(docx_files)} 个文件...")
        return _convert_via_word_applescript(docx_files)
    except Exception as e:
        print(f"   ⚠️ Word AppleScript 失败: {e}")

    # 策略 C：降级到 docx2pdf
    try:
        print(f"   [docx2pdf 降级] 转换 {len(docx_files)} 个文件...")
        import docx2pdf
        tmp_dir = os.path.join(output_dir, '.pdf_tmp')
        os.makedirs(tmp_dir, exist_ok=True)
        docx2pdf.convert(output_dir, tmp_dir, keep_active=False)
        pdf_count = 0
        for f in os.listdir(tmp_dir):
            if f.endswith('.pdf'):
                docx_name = f.replace('.pdf', '.docx')
                if docx_name in matched_names:
                    shutil.move(os.path.join(tmp_dir, f),
                                os.path.join(output_dir, f))
                    pdf_count += 1
        shutil.rmtree(tmp_dir, ignore_errors=True)
        return pdf_count
    except Exception as e:
        print(f"   ❌ 所有 PDF 转换策略均失败: {e}")
        return 0


def _convert_via_word_applescript(docx_files):
    """通过 AppleScript 调用 Word 批量转换 PDF，全程隐藏 Word 窗口"""
    import time

    # 构建 AppleScript - 使用文件路径列表
    # 为避免超长命令行，分批处理（每批 10 个文件）
    BATCH_SIZE = 10
    pdf_count = 0

    for batch_start in range(0, len(docx_files), BATCH_SIZE):
        batch = docx_files[batch_start:batch_start + BATCH_SIZE]

        # 构建文件列表字符串
        file_items = ', '.join(['"' + f.replace('"', '\\"') + '"' for f in batch])

        applescript = '''set docxFiles to {''' + file_items + '''}

tell application "Microsoft Word"
    launch
end tell

delay 1
tell application "System Events"
    set visible of process "Microsoft Word" to false
end tell

tell application "Microsoft Word"
    set visible to false
    repeat with docxPath in docxFiles
        try
            set pdfPath to (text 1 thru -5 of docxPath) & "pdf"
            open docxPath
            set theDoc to active document
            save as theDoc file name pdfPath file format format PDF
            close theDoc saving no
        on error errMsg
            -- skip errors
        end try
    end repeat
    quit
end tell'''

        try:
            subprocess.run(
                ['osascript', '-e', applescript],
                capture_output=True, text=True, timeout=120
            )
        except subprocess.TimeoutExpired:
            print(f"   ⚠️ 批次转换超时，强制退出 Word")
            subprocess.run(['osascript', '-e',
                           'tell application "Microsoft Word" to quit'],
                           capture_output=True, timeout=10)

        # 统计生成的 PDF
        for docx_path in batch:
            pdf_path = docx_path.replace('.docx', '.pdf')
            if os.path.exists(pdf_path):
                pdf_count += 1

    # 如果有失败的文件，尝试逐个补转
    for docx_path in docx_files:
        pdf_path = docx_path.replace('.docx', '.pdf')
        if not os.path.exists(pdf_path):
            try:
                _convert_single_via_word(docx_path, pdf_path)
                pdf_count += 1
            except Exception:
                pass

    return pdf_count


def _convert_single_via_word(docx_path, pdf_path):
    """单个文件 Word 转换（作为补转）"""
    applescript = '''tell application "Microsoft Word"
    launch
end tell

delay 0.5
tell application "System Events"
    set visible of process "Microsoft Word" to false
end tell

tell application "Microsoft Word"
    set visible to false
    open "''' + docx_path.replace('"', '\\"') + '''"
    set theDoc to active document
    save as theDoc file name "''' + pdf_path.replace('"', '\\"') + '''" file format format PDF
    close theDoc saving no
    quit
end tell'''

    subprocess.run(['osascript', '-e', applescript],
                   capture_output=True, text=True, timeout=60)



# ===== 步骤 0: PDF 提取 + OCR 辅助去重 =====
def _extract_stamps_with_ocr_dedup(pdf_path, stamps_dir):
    """直接从 PDF 提取全部页面为 JPEG，然后 OCR 辅助去重"""
    import fitz  # PyMuPDF
    import imagehash
    
    doc = fitz.open(pdf_path)
    total = len(doc)
    print(f"   总页数: {total}")
    
    # 提取全部页面为 JPEG
    jpg_dir = os.path.join(stamps_dir, 'jpg_all')
    os.makedirs(jpg_dir, exist_ok=True)
    
    for i in range(total):
        page = doc[i]
        # 200 DPI 渲染
        pix = page.get_pixmap(dpi=200)
        out_path = os.path.join(jpg_dir, f'page_{i+1:03d}.jpg')
        pix.save(out_path)
        if (i + 1) % 20 == 0:
            print(f"   [{i+1}/{total}] 提取图片")
    doc.close()
    print(f"   [{total}/{total}] 提取完成")
    
    # OCR 全部页面
    print(f"   OCR 识别中...")
    ocr_results = {}
    for i in range(total):
        fpath = os.path.join(jpg_dir, f'page_{i+1:03d}.jpg')
        ocr_text = _ocr_image(fpath)
        title = extract_title(ocr_text)
        ocr_results[i] = {'ocr': ocr_text, 'title': title}
        if (i + 1) % 10 == 0:
            print(f"   [{i+1}/{total}] OCR")
    
    # OCR 辅助去重：同 pHash 且 同标题 → 才去重
    seen = {}  # phash -> (page_idx, title)
    kept = []
    skipped = []
    
    for i in range(total):
        fpath = os.path.join(jpg_dir, f'page_{i+1:03d}.jpg')
        img = Image.open(fpath)
        ph = str(imagehash.phash(img))
        
        if ph in seen:
            prev_idx, prev_title = seen[ph]
            curr_title = ocr_results[i]['title']
            # 关键：同 pHash 且 同标题 → 去重；同 pHash 不同标题 → 保留！
            if curr_title and prev_title and curr_title == prev_title:
                skipped.append((i+1, f'pHash+标题→p{prev_idx+1:03d}'))
                continue
            else:
                # 同 pHash 但不同标题 → 不同的文档，保留！
                kept.append(i)
                seen[ph] = (i, curr_title)
        else:
            seen[ph] = (i, ocr_results[i]['title'])
            kept.append(i)
    
    for pn, reason in skipped:
        print(f"   ⚠️ 跳过 p{pn:03d} ({reason}重复)")
    
    print(f"   {total}页 → {len(kept)}页 (移除{len(skipped)}个真正重复)")
    
    # 智能命名并保存
    print(f"   重命名图片...")
    # 自动检测公共前缀用于文件名清理
    _tmp_ocr = {str(i): ocr_results[i] for i in kept}
    _prefix = _detect_common_prefix(_tmp_ocr)
    counter = 1
    for idx in kept:
        title = ocr_results[idx]['title']
        if title:
            # 去公共前缀 + 限制长度
            clean = title
            if _prefix:
                clean = clean.replace(_prefix, '')
            clean = clean.strip()
            if len(clean) > 60:
                clean = clean[:60]
            safe_name = re.sub(r'[\/:*?"<>|]', '', clean)
            out_name = f'{counter:03d}_{safe_name}.jpg'
        else:
            out_name = f'{counter:03d}_page_{idx+1:03d}.jpg'
        
        src = os.path.join(jpg_dir, f'page_{idx+1:03d}.jpg')
        dst = os.path.join(stamps_dir, out_name)
        shutil.copy(src, dst)
        counter += 1
    
    # 清理临时目录
    shutil.rmtree(jpg_dir, ignore_errors=True)
    print(f"   ✅ {len(kept)}张图片 → {stamps_dir}")


def main():
    parser = argparse.ArgumentParser(description='智能盖章页匹配')
    parser.add_argument('--pdf', required=True, help='盖章页汇总 PDF 路径')
    parser.add_argument('--words', required=True, help='Word 文档文件夹路径')
    parser.add_argument('--output', default=None, help='输出目录（默认: Word文件夹同级的 盖章页匹配结果/）')
    parser.add_argument('--stamps-cache', default=None, help='印章图片缓存目录')
    args = parser.parse_args()

    # 路径规范化
    pdf_path = os.path.abspath(args.pdf)
    words_dir = os.path.abspath(args.words)
    output_dir = args.output or os.path.join(os.path.dirname(words_dir), '盖章页匹配结果')
    stamps_dir = args.stamps_cache or os.path.join(output_dir, '.stamp_cache')

    if not os.path.exists(pdf_path):
        print(f"❌ PDF 不存在: {pdf_path}")
        sys.exit(1)
    if not os.path.isdir(words_dir):
        print(f"❌ Word 目录不存在: {words_dir}")
        sys.exit(1)

    os.makedirs(output_dir, exist_ok=True)
    os.makedirs(stamps_dir, exist_ok=True)

    print("=" * 60)
    print("🔖 智能盖章页匹配")
    print(f"   PDF: {os.path.basename(pdf_path)}")
    print(f"   Word目录: {os.path.basename(words_dir)} ({sum(1 for f in os.listdir(words_dir) if f.endswith(('.docx','.doc')) and not f.startswith('~$'))} 个)")
    print(f"   输出目录: {output_dir}")

    # 步骤 0: 将 PDF 拆分为印章图片（直接 PyMuPDF，OCR 辅助去重）
    existing_stamps = [f for f in os.listdir(stamps_dir)
                       if f.lower().endswith(('.jpg', '.jpeg', '.png'))]
    if not existing_stamps:
        print("\n📦 PDF → 印章图片（直接提取 + OCR辅助去重）")
        _extract_stamps_with_ocr_dedup(pdf_path, stamps_dir)

    # ① OCR
    stamp_ocr_path = os.path.join(stamps_dir, 'stamp_ocr.json')
    if os.path.exists(stamp_ocr_path):
        with open(stamp_ocr_path) as f:
            stamp_ocr = json.load(f)
        print(f"\n📂 加载已有印章OCR: {len(stamp_ocr)} 条")
    else:
        stamp_ocr = ocr_stamps(stamps_dir)

    # ② 提取 Word 文字
    word_texts = extract_word_texts(words_dir)

    # ③ 匹配
    results = match_stamps(stamp_ocr, word_texts)

    # ④ 插入
    print("\n" + "=" * 60)
    print("④ 插入印章图片到 Word")
    matched = [r for r in results if r['status'] == 'matched']
    success, failed = 0, 0

    for i, r in enumerate(matched):
        wpath = os.path.join(words_dir, r['word'])
        stamp_path = os.path.join(stamps_dir, r['stamp'])

        try:
            # 对于 .doc 文件，先转为 docx
            if r['word'].endswith('.doc') and not r['word'].endswith('.docx'):
                tmp_docx = os.path.join(stamps_dir, f"_conv_{i}.docx")
                subprocess.run(['textutil', '-convert', 'docx', wpath,
                               '-output', tmp_docx], capture_output=True, timeout=30)
                wpath = tmp_docx
                out_name = r['word'].replace('.doc', '.docx')
            else:
                out_name = r['word']

            out_path = os.path.join(output_dir, out_name)
            insert_stamp_to_docx(wpath, stamp_path, output_path=out_path)
            success += 1
        except Exception as e:
            failed += 1
            print(f"   ❌ {r['word'][:50]}... {e}")

        if (i + 1) % 10 == 0:
            print(f"   [{i+1}/{len(matched)}]")

    print(f"   ✅ 插入完成: {success}/{len(matched)}")

    # 对于未匹配的文件，直接复制（不转PDF）
    unmatched = [r for r in results if r['status'] != 'matched']
    for r in unmatched:
        wpath = os.path.join(words_dir, r['word'])
        if os.path.exists(wpath):
            out_name = r['word']
            if r['word'].endswith('.doc') and not r['word'].endswith('.docx'):
                # .doc 也转为 .docx 保持统一
                subprocess.run(['textutil', '-convert', 'docx', wpath,
                               '-output', os.path.join(output_dir, out_name + 'x')],
                              capture_output=True, timeout=30)
            else:
                shutil.copy(wpath, os.path.join(output_dir, out_name))
            print(f"   ⚠️ 未匹配复制（无PDF）: {out_name}")

    # ⑤ 报告
    report = generate_report(results, output_dir)

    # ⑥ 批量转 PDF（仅匹配成功的文件）
    print("\n" + "=" * 60)
    print("⑥ 批量 Word → PDF（仅匹配成功的文件）")
    pdf_count = _convert_to_pdf_headless(output_dir, matched)
    print(f"   ✅ PDF 转换: {pdf_count} 个")

    s = report['summary']
    print(f"\n{'='*60}")
    print(f"✅ 全部完成!")
    print(f"   匹配成功: {s['matched']}/{s['total_word']} (docx + pdf)")
    print(f"   未匹配: {s['unmatched']} (仅 docx，无 pdf)")
    print(f"   输出目录: {output_dir}")
    if s['unmatched'] > 0:
        print(f"   ⚠️ {s['unmatched']} 个文件未能匹配，详见报告")


if __name__ == '__main__':
    main()
