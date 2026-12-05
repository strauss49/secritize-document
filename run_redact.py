# SPDX-License-Identifier: AGPL-3.0-only

from __future__ import annotations

import argparse
import io
import os
import re
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path
from collections import Counter

# All matching is local. Output names intentionally do not contain input names.
LABELS = [
    ('account_holder', r'account\s*holder(?:\s*(?:name|姓名|名称))?|beneficiary\s*name|账户持有人(?:姓名|名称)?|帐户持有人(?:姓名|名称)?|账户持有者(?:姓名|名称)?|账号持有人(?:姓名|名称)?|帳戶持有人(?:姓名|名稱)?|持有人(?:姓名|名称)?|开户人(?:姓名|名称)?|開戶人(?:姓名|名稱)?|户主(?:姓名|名称)?|戶主(?:姓名|名稱)?'),
    ('account_number', r'(?:bank\s*)?(?:account|acct)[\s.\-]*(?:number|no\.?|#)|账户号码|账户号|帐户号码|帐户号|銀行賬戶號碼|銀行帳戶號碼|银行账号|銀行帳號|银行账户|銀行賬戶|账户编号|账号|帳號|賬號|帐号|卡号|卡號'),
    ('account_name', r'(?:bank\s*)?(?:account|acct)[\s.\-]*name|账户名称|账户名|帐户名称|帐户名|帳戶名稱|賬戶名稱|开户名称|开户名|開戶名稱|開戶名|户名|戶名'),
]
LABEL_RE = re.compile('|'.join('(?P<%s>%s)' % item for item in LABELS), re.I)
SEPARATOR = re.compile(r'^[\s:：=＝\-–—#＃]*$')
ACCOUNT_DIGITS = re.compile(r'\d')

class Review(Exception):
    pass

def label_matches(s):
    return list(LABEL_RE.finditer(s))

def mask_value(value, kind):
    s = str(value)
    if kind != 'account_number':
        return 'xxx'
    digits = [c for c in s if c.isdecimal()]
    if not digits or any(c.isalpha() for c in s) or len(digits) <= 6:
        return 'xxx'
    return ''.join(digits[:3]) + 'xxx' + ''.join(digits[-3:])

def effective_value(cell):
    value = cell.value
    if value is None:
        return None
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        fmt = cell.number_format or ''
        if isinstance(value, int) or (isinstance(value, float) and value.is_integer()):
            integer = str(int(value))
            # Common fixed width Excel display format; retain its leading zeroes.
            if re.fullmatch(r'[0 /\-]+', fmt) and fmt.count('0') >= len(integer) and not integer.startswith('-'):
                digits = iter(integer.zfill(fmt.count('0')))
                return ''.join(next(digits) if ch == '0' else ch for ch in fmt)
    return value

def inspect_xlsx(path):
    import zipfile
    import xml.etree.ElementTree as ET
    try:
        with zipfile.ZipFile(path) as z:
            names = z.namelist()
            if any(re.match(r'xl/(?:drawings|charts|embeddings|externalLinks|comments|threadedComments|pivotTables|slicers)/', n, re.I) for n in names):
                raise Review('工作簿含图片、图表、批注、外部链接或其他不支持的对象')
            for n in names:
                if re.fullmatch(r'xl/worksheets/sheet\d+\.xml', n):
                    # Stream XML inspection to prevent false positives in shared text.
                    with z.open(n) as f:
                        for event, el in ET.iterparse(f, events=('start', 'end')):
                            if event == 'start':
                                tag = el.tag.rsplit('}', 1)[-1]
                                if tag in {'f', 'mergeCell', 'drawing', 'legacyDrawing', 'oleObjects', 'controls', 'tableParts'}:
                                    raise Review('工作簿含公式、合并单元格或其他不支持的布局')
                                if tag in {'row', 'col'} and el.attrib.get('hidden') in {'1', 'true'}:
                                    raise Review('工作簿含隐藏行或列')
                            else:
                                el.clear()
    except (OSError, zipfile.BadZipFile, ET.ParseError):
        raise Review('工作簿损坏或无法读取')

def compile_discoveries(discoveries):
    compiled = []
    seen = set()
    for kind, raw in discoveries:
        raw = str(raw).strip()
        key = (kind, raw.casefold())
        if not raw or key in seen:
            continue
        seen.add(key)
        if kind == 'account_number':
            digits = ''.join(c for c in raw if c.isdecimal())
            if digits and not any(c.isalpha() for c in raw):
                pattern = r'(?<!\d)' + r'[\s\-–—/.,()]*'.join(re.escape(c) for c in digits) + r'(?!\d)'
            else:
                pattern = re.escape(raw)
        else:
            pattern = re.escape(raw)
        compiled.append((kind, re.compile(pattern, re.I)))
    return compiled

def replace_repeats(value, patterns):
    if value is None or value == '':
        return value
    text = str(value)
    matches = []
    for kind, pattern in patterns:
        matches.extend((m.start(), m.end(), kind) for m in pattern.finditer(text))
    spans = []
    for start, end, kind in sorted(matches):
        if spans and start < spans[-1][1]:
            prior = spans[-1]
            spans[-1] = (prior[0], max(prior[1], end), 'full')
        else:
            spans.append((start, end, kind))
    for start, end, kind in reversed(spans):
        text = text[:start] + mask_value(text[start:end], kind) + text[end:]
    return text if matches else value


def redact_xlsx(path, dest, selected):
    import openpyxl
    from openpyxl.cell import WriteOnlyCell
    from openpyxl.styles import Alignment
    from openpyxl.utils import get_column_letter
    import unicodedata
    inspect_xlsx(path)
    source = openpyxl.load_workbook(path, read_only=True, data_only=True, keep_links=False)
    result = openpyxl.Workbook(write_only=True)
    counts = Counter()
    discoveries = []
    sheets = []
    try:
        for sheet in source.worksheets:
            if sheet.sheet_state != 'visible':
                raise Review('工作簿含隐藏工作表')
            rows = []
            risky_numeric = set()
            cell_count = 0
            for r, row in enumerate(sheet.iter_rows()):
                cell_count += len(row)
                if len(row) > 10000 or r >= 1000000 or cell_count > 3000000:
                    raise Review('工作表过大，需要人工处理')
                for c, cell in enumerate(row):
                    value = cell.value
                    if isinstance(value, (int, float)) and not isinstance(value, bool) and abs(value) >= 10**15:
                        risky_numeric.add((r, c))
                rows.append([effective_value(c) for c in row])
            labels, replacements = {}, {}
            row_labels = {}
            for r, row in enumerate(rows):
                for c, value in enumerate(row):
                    if not isinstance(value, str):
                        continue
                    matches = label_matches(value)
                    if not matches:
                        continue
                    if len(matches) != 1:
                        raise Review('单元格内有多个字段标签，需要人工复核')
                    m = matches[0]
                    kind = m.lastgroup
                    tail = value[m.end():]
                    if not SEPARATOR.fullmatch(tail):
                        if kind in selected:
                            prefix = value[:m.end()]
                            sep = re.match(r'^[\s:：=＝\-–—#＃]*', tail).group()
                            raw = tail[len(sep):].strip()
                            if not raw:
                                raise Review('字段缺少可识别的值')
                            discoveries.append((kind, raw))
                            replacements[(r, c)] = prefix + sep + mask_value(raw, kind)
                            counts[kind] += 1
                    elif SEPARATOR.fullmatch(value[:m.start()]):
                        labels[(r, c)] = kind
                        row_labels.setdefault(r, []).append(c)
            for (r, c), kind in labels.items():
                if kind not in selected:
                    continue
                row = rows[r]
                right = row[c + 1] if c + 1 < len(row) else None
                positions = row_labels[r]
                # Adjacent labels are always a table header, including the last one.
                header = len(positions) > 1 and any(b == a + 1 for a, b in zip(positions, positions[1:]))
                if not header and right not in (None, '') and (r, c + 1) not in labels:
                    if label_matches(str(right)):
                        raise Review('字段相邻内容不明确，需要人工复核')
                    if kind == 'account_number' and (r, c + 1) in risky_numeric:
                        raise Review('账号数值超过 Excel 可靠精度，请复核原始数据')
                    discoveries.append((kind, str(right)))
                    replacements[(r, c + 1)] = mask_value(right, kind)
                    counts[kind] += 1
                else:
                    found = False
                    # Scan down the column, including blank gaps; stop at next label.
                    for rr in range(r + 1, len(rows)):
                        value = rows[rr][c] if c < len(rows[rr]) else None
                        if (rr, c) in labels:
                            break
                        if value in (None, ''):
                            continue
                        if kind == 'account_number' and (rr, c) in risky_numeric:
                            raise Review('账号数值超过 Excel 可靠精度，请复核原始数据')
                        discoveries.append((kind, str(value)))
                        replacements[(rr, c)] = mask_value(value, kind)
                        counts[kind] += 1
                        found = True
                    if not found:
                        raise Review('字段缺少可识别的值')
            sheets.append((rows, replacements))
        if selected - counts.keys():
            raise Review('部分所选字段未匹配，未生成文件')
        patterns = compile_discoveries(discoveries)
        if sum(sum(len(row) for row in rows) for rows, _ in sheets) * len(patterns) > 10000000:
            raise Review('重复值检测规模过大，需要人工处理')
        def display_width(value):
            if value is None:
                return 0
            return max((sum(1.5 if ch == '█' else 2 if unicodedata.east_asian_width(ch) in ('W', 'F') else 1 for ch in line)
                        for line in str(value).splitlines()), default=0)

        for si, (rows, replacements) in enumerate(sheets, 1):
            # Size columns from sanitized values, before writing the first row.
            widths = []
            for r, row in enumerate(rows):
                for c, value in enumerate(row):
                    if (r, c) in replacements:
                        value = replacements[(r, c)]
                        value = replace_repeats(value, patterns)
                    elif value not in (None, ''):
                        value = replace_repeats(value, patterns)
                    row[c] = value
                    while len(widths) <= c:
                        widths.append(12)
                    widths[c] = min(70, max(widths[c], display_width(value) + 3))
            out = result.create_sheet('Sheet%d' % si)
            for c, width in enumerate(widths):
                out.column_dimensions[get_column_letter(c + 1)].width = width
            for row in rows:
                safe_row = []
                for value in row:
                    if isinstance(value, str):
                        cell = WriteOnlyCell(out, value=value)
                        cell.data_type = 's'
                        if display_width(value) + 3 > 70:
                            cell.alignment = Alignment(shrink_to_fit=True)
                        safe_row.append(cell)
                    else:
                        safe_row.append(value)
                out.append(safe_row)
        result.save(dest)
        return counts
    finally:
        source.close()

def pdf_lines(page):
    import pymupdf as fitz
    lines = []
    data = page.get_text('rawdict', flags=fitz.TEXTFLAGS_RAWDICT & ~fitz.TEXT_PRESERVE_IMAGES)
    for block in data['blocks']:
        if block.get('type') != 0:
            continue
        for line in block.get('lines', []):
            chars = [ch for span in line.get('spans', []) for ch in span.get('chars', [])]
            if chars:
                lines.append(chars)
    # Join fragments at the same baseline: tables commonly consist of separate blocks.
    lines.sort(key=lambda cs: (round(cs[0]['bbox'][1] / 3), cs[0]['bbox'][0]))
    merged = []
    for cs in lines:
        y = cs[0]['bbox'][1]
        if merged and abs(merged[-1][0]['bbox'][1] - y) < 3:
            merged[-1].extend(cs)
            merged[-1].sort(key=lambda ch: ch['bbox'][0])
        else:
            merged.append(cs)
    return merged

_OCR_ENGINE = None

def ocr_lines(image, scale=3, origin=(0, 0)):
    from pathlib import Path
    import importlib.util
    import numpy as np
    spec = importlib.util.find_spec('rapidocr')
    if spec is None or not spec.origin:
        raise Review('图片或扫描页需要安装离线 OCR 依赖')
    base = Path(spec.origin).parent / 'models'
    det = base / 'PP-OCRv6_det_small.onnx'
    rec = base / 'PP-OCRv6_rec_small.onnx'
    cls = base / 'ch_ppocr_mobile_v2.0_cls_mobile.onnx'
    font = Path(os.environ.get('WINDIR', r'C:\Windows')) / 'Fonts' / 'arial.ttf'
    if not all(p.is_file() for p in (det, rec, cls, font)):
        raise Review('OCR 本地模型或字体缺失')
    global _OCR_ENGINE
    from rapidocr import RapidOCR
    if _OCR_ENGINE is None:
        _OCR_ENGINE = RapidOCR(params={
            'Det.model_path': str(det), 'Cls.model_path': str(cls), 'Rec.model_path': str(rec),
            'Global.font_path': str(font), 'Global.log_level': 'critical',
            'Global.max_side_len': 3000, 'Det.limit_side_len': 1100,
            'EngineConfig.onnxruntime.use_cuda': False,
            'EngineConfig.onnxruntime.intra_op_num_threads': 2,
            'EngineConfig.onnxruntime.inter_op_num_threads': 1,
        })
    result = _OCR_ENGINE(np.array(image), return_word_box=True, return_single_char_box=True)
    if not result.txts:
        return []
    if result.boxes is None or len(result.boxes) != len(result.txts):
        raise Review('OCR 无法可靠定位文字')
    groups = result.word_results
    aligned = groups is not None and len(groups) == len(result.txts)
    lines = []
    for i, text in enumerate(result.txts):
        entries = groups[i] if aligned else None
        good = bool(entries) and ''.join(str(e[0]) for e in entries).replace(' ', '') == text.replace(' ', '')
        good = good and all(len(e[0]) == 1 for e in entries)
        reliable = bool(good and result.scores[i] >= 0.85)
        if not good:
            # Keep recognized characters and their coarse line geometry so a
            # requested match is rejected, rather than silently disappearing.
            box = result.boxes[i]
            x0 = min(float(p[0]) for p in box)
            x1 = max(float(p[0]) for p in box)
            y0 = min(float(p[1]) for p in box)
            y1 = max(float(p[1]) for p in box)
            entries = [(ch, 0.0, [(x0+(x1-x0)*j/max(len(text),1), y0),
                       (x0+(x1-x0)*(j+1)/max(len(text),1), y0),
                       (x0+(x1-x0)*(j+1)/max(len(text),1), y1),
                       (x0+(x1-x0)*j/max(len(text),1), y1)]) for j,ch in enumerate(text)]
        chars = []
        for word, confidence, box in entries:
            xs = [(float(point[0]) + origin[0]) / scale for point in box]
            ys = [(float(point[1]) + origin[1]) / scale for point in box]
            chars.append({'c': word, 'bbox': (min(xs), min(ys), max(xs), max(ys)),
                          'ocr': True, 'confidence': confidence, 'ocr_reliable': reliable})
        if chars:
            lines.append(chars)
    return lines

def hybrid_pdf_lines(page):
    import pymupdf as fitz
    from PIL import Image
    native = pdf_lines(page)
    for chars in native:
        for ch in chars:
            ch['bbox'] = tuple(fitz.Rect(ch['bbox']) * page.rotation_matrix)
    images = page.get_image_info()
    if not images:
        return native, False
    # Image crop coordinates and page rotation interact subtly; fail closed
    # until a rotated image layout can be mapped without ambiguity.
    if page.rotation:
        raise Review('旋转页面中的图片需要人工复核')
    regions = []
    for info in images:
        rect = fitz.Rect(info['bbox']) & page.rect
        if not rect.is_empty and not rect.is_infinite:
            padded = fitz.Rect(rect.x0-12, rect.y0-12, rect.x1+12, rect.y1+12) & page.rect
            regions.append(padded)
    if not regions:
        raise Review('图片区域无法可靠定位')
    if len(regions) >= 8:
        regions = [page.rect]
    else:
        # Merge overlapping padded regions without discarding image content.
        merged = []
        for rect in regions:
            changed = True
            while changed:
                changed = False
                for other in merged[:]:
                    if rect.intersects(other):
                        rect |= other
                        merged.remove(other)
                        changed = True
            merged.append(rect)
        regions = merged
    scanned = []
    for rect in regions:
        scale = 3
        if rect.width * rect.height * scale * scale > 20000000:
            raise Review('图片区域过大，需要人工复核')
        pix = page.get_pixmap(matrix=fitz.Matrix(scale, scale), clip=rect, alpha=False, colorspace=fitz.csRGB, annots=False)
        if pix.width * pix.height > 20000000:
            raise Review('图片区域过大，需要人工复核')
        image = Image.frombytes('RGB', (pix.width, pix.height), pix.samples)
        scanned.extend(ocr_lines(image, scale, (pix.x, pix.y)))
    def bbox(chars):
        return fitz.Rect(min(ch['bbox'][0] for ch in chars), min(ch['bbox'][1] for ch in chars),
                         max(ch['bbox'][2] for ch in chars), max(ch['bbox'][3] for ch in chars))
    def plain(chars):
        return ''.join(ch['c'] for ch in chars if not ch['c'].isspace()).casefold()
    filtered = []
    for line in scanned:
        box = bbox(line)
        duplicate = False
        for other in native + filtered:
            otherbox = bbox(other)
            overlap = (box & otherbox).get_area()
            smaller = min(box.get_area(), otherbox.get_area())
            if smaller and overlap / smaller >= 0.7 and plain(line) == plain(other):
                duplicate = True
                break
        if not duplicate:
            filtered.append(line)
    all_lines = sorted(native + filtered, key=lambda cs: (bbox(cs).y0, bbox(cs).x0))
    merged = []
    for line in all_lines:
        box = bbox(line)
        joined = False
        for prior in reversed(merged):
            prev = bbox(prior)
            if box.y0 - prev.y1 > 5:
                break
            same_height = abs((box.y0+box.y1)-(prev.y0+prev.y1)) <= 7
            disjoint = box.x0 >= prev.x1 - 1 or prev.x0 >= box.x1 - 1
            if same_height and disjoint:
                prior.extend(line)
                prior.sort(key=lambda ch: ch['bbox'][0])
                joined = True
                break
        if not joined:
            merged.append(line)
    return merged, True

def required_pdf_mask(kind, chars):
    text = ''.join(ch['c'] for ch in chars)
    digits = [i for i, c in enumerate(text) if c.isdecimal()]
    if kind == 'account_number' and len(digits) > 6 and not any(c.isalpha() for c in text):
        visible = set(digits[:3] + digits[-3:])
        return {id(ch) for i, ch in enumerate(chars) if ch['c'].isdecimal() and i not in visible}
    return {id(ch) for ch in chars if not ch['c'].isspace()}

def redact_pdf(path, dest, selected):
    import pymupdf as fitz
    from PIL import Image, ImageDraw
    src = fitz.open(path)
    out = fitz.open()
    counts = Counter()
    pages = []
    discoveries = []
    try:
        if src.needs_pass:
            raise Review('PDF 已加密')
        if len(src) == 0:
            raise Review('PDF 没有页面')
        for page in src:
            required = set()
            lines, used_ocr = hybrid_pdf_lines(page)
            if used_ocr:
                counts['_ocr'] += 1
            if not lines:
                raise Review('PDF 页面没有可识别的文字，需要 OCR 和人工复核')
            for li, chars in enumerate(lines):
                text = ''.join(ch['c'] for ch in chars)
                matches = label_matches(text)
                # Multiple labels with no intervening values form a table header.
                # Process every following row in each field's geometric column;
                # treating the final adjacent header as a value would leak rows.
                is_header = len(matches) > 1 and all(
                    SEPARATOR.fullmatch(text[a.end():b.start()])
                    for a, b in zip(matches, matches[1:])
                )
                if is_header:
                    # A value after the final label can resemble an extra table
                    # heading. Only accept known public headings with a clear
                    # physical gap; otherwise do not publish the page.
                    last = matches[-1]
                    tail = chars[last.end():]
                    tail_text = ''.join(ch['c'] for ch in tail).strip()
                    if tail_text:
                        public_header = re.fullmatch(
                            r'(?:amount|currency|balance|date|description|reference|金额|金額|币种|幣別|余额|餘額|日期|备注|備註)',
                            tail_text, re.I)
                        nonspace = [ch for ch in tail if not ch['c'].isspace()]
                        gap = (nonspace[0]['bbox'][0] - chars[last.end()-1]['bbox'][2]) if nonspace else 0
                        if not public_header or gap < 3:
                            raise Review('表格标题与同行值的位置不明确')
                    for mi, m in enumerate(matches):
                        kind = m.lastgroup
                        if kind not in selected:
                            continue
                        left = chars[m.start()]['bbox'][0] - 5
                        if mi + 1 < len(matches):
                            right = chars[matches[mi + 1].start()]['bbox'][0] - 2
                        else:
                            trailing = [ch for ch in chars[m.end():] if not SEPARATOR.fullmatch(ch['c'])]
                            right = trailing[0]['bbox'][0] - 2 if trailing else page.rect.x1 + 1
                        found = False
                        for candidate in lines[li + 1:]:
                            if label_matches(''.join(ch['c'] for ch in candidate)):
                                break
                            column = [ch for ch in candidate if left <= (ch['bbox'][0] + ch['bbox'][2]) / 2 < right]
                            while column and column[0]['c'].isspace():
                                column = column[1:]
                            while column and column[-1]['c'].isspace():
                                column = column[:-1]
                            raw = ''.join(ch['c'] for ch in column).strip()
                            if not raw:
                                continue
                            if any(ch.get('ocr') and (not ch.get('ocr_reliable', False) or (ch['c'].isalnum() and ch.get('confidence', 0) < 0.70)) for ch in column):
                                raise Review('OCR 敏感字段识别置信度不足')
                            required.update(required_pdf_mask(kind, column))
                            discoveries.append((kind, raw))
                            counts[kind] += 1
                            found = True
                        if not found:
                            raise Review('表格字段缺少可识别的值')
                    continue
                for mi, m in enumerate(matches):
                    kind = m.lastgroup
                    if kind not in selected:
                        continue
                    start, end = m.end(), matches[mi + 1].start() if mi + 1 < len(matches) else len(chars)
                    value_chars = chars[start:end]
                    while value_chars and SEPARATOR.fullmatch(value_chars[0]['c']):
                        value_chars = value_chars[1:]
                    while value_chars and value_chars[-1]['c'].isspace():
                        value_chars = value_chars[:-1]
                    if not value_chars and li + 1 < len(lines):
                        candidate = lines[li + 1]
                        if candidate[0]['bbox'][1] - chars[0]['bbox'][3] <= 36:
                            left = chars[m.start()]['bbox'][0] - 5
                            right = chars[matches[mi + 1].start()]['bbox'][0] - 2 if mi + 1 < len(matches) else page.rect.x1 + 1
                            value_chars = [ch for ch in candidate if left <= (ch['bbox'][0] + ch['bbox'][2]) / 2 < right]
                            if label_matches(''.join(ch['c'] for ch in value_chars)):
                                value_chars = []
                    if not value_chars:
                        raise Review('字段缺少可识别的值')
                    raw = ''.join(ch['c'] for ch in value_chars).strip()
                    if any(ch.get('ocr') and (not ch.get('ocr_reliable', False) or (ch['c'].isalnum() and ch.get('confidence', 0) < 0.70)) for ch in value_chars):
                        raise Review('OCR 敏感字段识别置信度不足')
                    if not raw:
                        raise Review('字段缺少可识别的值')
                    required.update(required_pdf_mask(kind, value_chars))
                    discoveries.append((kind, raw))
                    counts[kind] += 1
            pages.append((page.rect.width, page.rect.height, page.number, lines, required))
        if selected - counts.keys():
            raise Review('部分所选字段未匹配，未生成文件')
        for width, height, page_number, lines, required in pages:
            covered = set()
            page = src[page_number]
            pix = page.get_pixmap(matrix=fitz.Matrix(2, 2), alpha=False, colorspace=fitz.csRGB, annots=False)
            image = Image.frombytes('RGB', (pix.width, pix.height), pix.samples)
            draw = ImageDraw.Draw(image)
            for chars in lines:
                text = ''.join(ch['c'] for ch in chars)
                for kind, raw in discoveries:
                    if kind == 'account_number':
                        digits = ''.join(c for c in raw if c.isdecimal())
                        if digits and not any(c.isalpha() for c in raw):
                            normalized = r'[\s\-–—/.,()]*'.join(re.escape(c) for c in digits)
                            # Match the observed direct spelling even if its punctuation
                            # is outside the set used for normalized repeats.
                            pattern = '(?:' + re.escape(raw) + '|' + normalized + ')'
                        else:
                            pattern = re.escape(raw)
                    else:
                        pattern = r'\s*'.join(re.escape(part) for part in re.split(r'\s+', raw))
                    for match in re.finditer(pattern, text, re.I):
                        segment = chars[match.start():match.end()]
                        # This is a repeat of an already verified complete value.
                        # Its geometry and line must be reliable; a single weak
                        # character is acceptable when the whole value matches.
                        if any(ch.get('ocr') and not ch.get('ocr_reliable', False) for ch in segment):
                            raise Review('OCR 敏感字段定位不可靠')
                        if kind == 'account_number':
                            positions = [i for i, c in enumerate(match.group()) if c.isdecimal()]
                            visible = set(positions[:3] + positions[-3:]) if len(positions) > 6 else set()
                            # Non-numeric identifiers are completely obscured.
                            if not positions or any(c.isalpha() for c in match.group()):
                                visible = set()
                                hide = [ch for ch in segment if not ch['c'].isspace()]
                            else:
                                hide = [ch for i, ch in enumerate(segment) if ch['c'].isdecimal() and i not in visible]
                        else:
                            hide = [ch for ch in segment if not ch['c'].isspace()]
                        if any(ch.get('ocr') for ch in segment):
                            # OCR boxes are approximate. Cover the entire recognized value,
                            # then redraw only the six permitted digits on the black region.
                            from PIL import ImageFont
                            x0 = min(ch['bbox'][0] for ch in segment)*2 - 3
                            y0 = min(ch['bbox'][1] for ch in segment)*2 - 3
                            x1 = max(ch['bbox'][2] for ch in segment)*2 + 3
                            y1 = max(ch['bbox'][3] for ch in segment)*2 + 3
                            draw.rectangle((x0, y0, x1, y1), fill='black')
                            covered.update(id(ch) for ch in segment)
                            if kind == 'account_number' and len(positions) > 6 and not any(c.isalpha() for c in match.group()):
                                visible_text = ''.join(match.group()[i] for i in positions[:3]) + '   ' + ''.join(match.group()[i] for i in positions[-3:])
                                font_path = Path(os.environ.get('WINDIR', r'C:\Windows')) / 'Fonts' / 'arial.ttf'
                                font = ImageFont.truetype(str(font_path), max(8, int((y1-y0)*0.65)))
                                draw.text((x0+2, y0), visible_text, fill='white', font=font)
                        else:
                            if kind == 'account_number' and len(positions) <= 6:
                                hide = segment
                            covered.update(id(ch) for ch in hide)
                            for ch in hide:
                                x0, y0, x1, y1 = ch['bbox']
                                draw.rectangle((x0*2-1, y0*2-1, x1*2+1, y1*2+1), fill='black')
            if required - covered:
                raise Review('字段遮盖不完整，未生成文件')
            buf = io.BytesIO()
            image.save(buf, format='PNG')
            p = out.new_page(width=width, height=height)
            p.insert_image(p.rect, stream=buf.getvalue())
        out.set_metadata({})
        out.save(dest, garbage=4, deflate=True)
        return counts
    finally:
        src.close()
        out.close()

def literal_key(text, account=False):
    import unicodedata
    normalized = []
    for ch in text:
        part = unicodedata.normalize('NFKC', ch).casefold()
        for item in part:
            if item.isspace() or (account and item in '-–—/.,()'):
                continue
            normalized.append(item)
    return ''.join(normalized)

def literal_spans(text, literals):
    import unicodedata
    found = []
    for idx, (kind, needle) in enumerate(literals):
        account = kind == 'account_number'
        key = literal_key(needle, account)
        normalized, indices = [], []
        for pos, ch in enumerate(text):
            for item in unicodedata.normalize('NFKC', ch).casefold():
                if item.isspace() or (account and item in '-–—/.,()'):
                    continue
                normalized.append(item)
                indices.append(pos)
        haystack = ''.join(normalized)
        offset = 0
        while True:
            start = haystack.find(key, offset)
            if start < 0:
                break
            end = start + len(key)
            if account:
                first, last = indices[start], indices[end-1]
                # A match inside a longer contiguous digit token is a different
                # identifier, not the requested account. Leave it unchanged.
                if ((first > 0 and text[first-1].isdecimal()) or
                        (last + 1 < len(text) and text[last+1].isdecimal())):
                    offset = start + 1
                    continue
                # A neighboring digit reached only after removing separators may
                # or may not be part of the same account; fail closed.
                if ((start and haystack[start-1].isdecimal()) or
                        (end < len(haystack) and haystack[end].isdecimal())):
                    raise Review('账号值的边界不明确，需要人工复核')
            found.append((indices[start], indices[end-1] + 1, idx, kind))
            offset = start + 1
    return found

def redact_literal_text(value, literals):
    if value is None:
        return value, set()
    text = str(value)
    matches = literal_spans(text, literals)
    if not matches:
        return value, set()
    spans = []
    for start, end, idx, kind in sorted(matches):
        if spans and start < spans[-1][1]:
            prior = spans[-1]
            spans[-1] = (prior[0], max(prior[1], end), 'full')
        else:
            spans.append((start, end, kind))
    for start, end, kind in reversed(spans):
        text = text[:start] + mask_value(text[start:end], kind) + text[end:]
    return text, {m[2] for m in matches}

def redact_literal_xlsx(path, dest, literals):
    import openpyxl
    import unicodedata
    from openpyxl.cell import WriteOnlyCell
    from openpyxl.styles import Alignment
    from openpyxl.utils import get_column_letter
    inspect_xlsx(path)
    source = openpyxl.load_workbook(path, read_only=True, data_only=True, keep_links=False)
    sheets = []
    matched = set()
    count = 0
    try:
        for sheet in source.worksheets:
            if sheet.sheet_state != 'visible':
                raise Review('工作簿含隐藏工作表')
            rows = []
            for ri, row in enumerate(sheet.iter_rows()):
                count += len(row)
                if len(row) > 10000 or ri >= 1000000 or count > 3000000 or count * len(literals) > 10000000:
                    raise Review('工作表过大，需要人工处理')
                outrow = []
                for cell in row:
                    raw = cell.value
                    value = effective_value(cell)
                    value, hits = redact_literal_text(value, literals)
                    if hits and isinstance(raw, (int, float)) and not isinstance(raw, bool) and abs(raw) >= 10**15:
                        raise Review('数值超过 Excel 可靠精度，请复核原始数据')
                    matched.update(hits)
                    outrow.append(value)
                rows.append(outrow)
            sheets.append(rows)
        if not matched:
            raise Review('没有找到所指定的值')
        result = openpyxl.Workbook(write_only=True)
        def width(value):
            if value is None:
                return 0
            return max((sum(1.5 if ch == '█' else 2 if unicodedata.east_asian_width(ch) in ('W','F') else 1 for ch in line) for line in str(value).splitlines()), default=0)
        for si, rows in enumerate(sheets, 1):
            out = result.create_sheet('Sheet%d' % si)
            widths = []
            for row in rows:
                for c, value in enumerate(row):
                    while len(widths) <= c:
                        widths.append(12)
                    widths[c] = min(70, max(widths[c], width(value) + 3))
            for c, size in enumerate(widths):
                out.column_dimensions[get_column_letter(c + 1)].width = size
            for row in rows:
                cells = []
                for value in row:
                    if isinstance(value, str):
                        cell = WriteOnlyCell(out, value=value)
                        cell.data_type = 's'
                        if width(value) + 3 > 70:
                            cell.alignment = Alignment(shrink_to_fit=True)
                        cells.append(cell)
                    else:
                        cells.append(value)
                out.append(cells)
        result.save(dest)
        return Counter({idx: 1 for idx in matched})
    finally:
        source.close()

def redact_literal_pdf(path, dest, literals):
    import pymupdf as fitz
    from PIL import Image, ImageDraw, ImageFont
    src = fitz.open(path)
    out = fitz.open()
    matched = set()
    ocr_used = False
    try:
        if src.needs_pass or len(src) == 0:
            raise Review('PDF 已加密或没有页面')
        for page in src:
            pix = page.get_pixmap(matrix=fitz.Matrix(2, 2), alpha=False, colorspace=fitz.csRGB, annots=False)
            image = Image.frombytes('RGB', (pix.width, pix.height), pix.samples)
            lines, used_ocr = hybrid_pdf_lines(page)
            ocr_used = ocr_used or used_ocr
            if not lines:
                raise Review('PDF 页面没有可识别的文字，需要 OCR 和人工复核')
            draw = ImageDraw.Draw(image)
            for chars in lines:
                text = ''.join(ch['c'] for ch in chars)
                spans = literal_spans(text, literals)
                # Full-black literals are drawn last, even if they overlap an account.
                spans.sort(key=lambda span: span[3] != 'account_number')
                for start, end, idx, kind in spans:
                    segment = chars[start:end]
                    # The complete recognized text matches a user-supplied
                    # value. Preserve the strict line/geometry check, but a weak
                    # individual OCR character does not invalidate that match.
                    if any(ch.get('ocr') and not ch.get('ocr_reliable', False) for ch in segment):
                        raise Review('OCR 敏感值定位不可靠')
                    raw = ''.join(ch['c'] for ch in segment)
                    digits = [i for i, ch in enumerate(raw) if ch.isdecimal()]
                    if kind == 'account_number' and len(digits) > 6:
                        visible = set(digits[:3] + digits[-3:])
                        hidden = [ch for i, ch in enumerate(segment) if ch['c'].isdecimal() and i not in visible]
                    else:
                        hidden = [ch for ch in segment if not ch['c'].isspace()]
                    if not hidden:
                        raise Review('指定值无法安全遮盖')
                    if any(ch.get('ocr') for ch in segment):
                        x0 = min(ch['bbox'][0] for ch in segment)*2 - 3
                        y0 = min(ch['bbox'][1] for ch in segment)*2 - 3
                        x1 = max(ch['bbox'][2] for ch in segment)*2 + 3
                        y1 = max(ch['bbox'][3] for ch in segment)*2 + 3
                        draw.rectangle((x0, y0, x1, y1), fill='black')
                        if kind == 'account_number' and len(digits) > 6:
                            visible_text = ''.join(raw[i] for i in digits[:3]) + '   ' + ''.join(raw[i] for i in digits[-3:])
                            font_path = Path(os.environ.get('WINDIR', r'C:\Windows')) / 'Fonts' / 'arial.ttf'
                            draw.text((x0+2, y0), visible_text, fill='white', font=ImageFont.truetype(str(font_path), max(8, int((y1-y0)*0.65))))
                    else:
                        for ch in hidden:
                            x0, y0, x1, y1 = ch['bbox']
                            draw.rectangle((x0*2-1, y0*2-1, x1*2+1, y1*2+1), fill='black')
                    matched.add(idx)
            buf = io.BytesIO()
            image.save(buf, format='PNG')
            p = out.new_page(width=page.rect.width, height=page.rect.height)
            p.insert_image(p.rect, stream=buf.getvalue())
        if not matched:
            raise Review('没有找到所指定的值')
        out.set_metadata({})
        out.save(dest, garbage=4, deflate=True)
        result = Counter({idx: 1 for idx in matched})
        if ocr_used:
            result['_ocr'] = 1
        return result
    finally:
        src.close()
        out.close()


def _docx_chunks(paragraph, chunks):
    ns = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
    pending = []
    indices = []
    def flush():
        if pending:
            chunks.append((''.join(node.text or '' for node in pending), list(pending)))
            indices.append(len(chunks)-1)
            pending.clear()
    for node in paragraph.iter():
        if node.tag == ns+'t':
            pending.append(node)
        elif node.tag in {ns+'tab', ns+'br', ns+'cr'}:
            flush()
    flush()
    return indices

def _docx_replace_nodes(nodes, original, spans):
    starts = []
    len_original = [len(node.text or '') for node in nodes]
    offset = 0
    for node in nodes:
        starts.append(offset)
        offset += len(node.text or '')
    for start, end, replacement in reversed(spans):
        first = next(i for i, off in enumerate(starts) if off <= start < off + len_original[i])
        last = next(i for i, off in enumerate(starts) if off < end <= off + len_original[i])
        a, b = start-starts[first], end-starts[last]
        if first == last:
            current = nodes[first].text or ''
            nodes[first].text = current[:a] + replacement + current[b:]
        else:
            nodes[first].text = (nodes[first].text or '')[:a] + replacement
            for i in range(first+1, last):
                nodes[i].text = ''
            nodes[last].text = (nodes[last].text or '')[b:]
    for node in nodes:
        node.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')


def redact_editable_docx(path, dest, selected, literals):
    import zipfile
    import posixpath
    import xml.etree.ElementTree as ET
    import io as _io
    w = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
    relns = '{http://schemas.openxmlformats.org/package/2006/relationships}'
    ctns = '{http://schemas.openxmlformats.org/package/2006/content-types}'
    allowed = re.compile(r'^(?:\[Content_Types\]\.xml|_rels/\.rels|word/(?:document\.xml|_rels/(?:document|header\d+|footer\d+)\.xml\.rels|(?:header|footer)\d+\.xml|styles(?:WithEffects)?\.xml|settings\.xml|webSettings\.xml|fontTable\.xml|numbering\.xml|theme/theme\d+\.xml))$', re.I)
    dropped = re.compile(r'^(?:docProps/|customXml/)', re.I)
    forbidden = {w+x for x in ('vanish','webHidden','specVanish','ins','del','delText','moveFrom','moveTo','instrText','fldChar','fldSimple','object','drawing','pict','txbxContent','altChunk','sdt','footnoteReference','endnoteReference','commentRangeStart','commentRangeEnd','commentReference','hyperlink','sym','ruby')}
    math = '{http://schemas.openxmlformats.org/officeDocument/2006/math}'
    forbidden.update({math+'oMath', math+'oMathPara'})
    chunks = []
    sequences = []
    tables = []
    roots = {}
    namespaces = {}
    try:
        z = zipfile.ZipFile(path)
    except (OSError, zipfile.BadZipFile):
        raise Review('Word 文件损坏或无法读取')
    with z:
        names = z.namelist()
        if any(not allowed.fullmatch(n) and not dropped.match(n) and not n.endswith('/') for n in names):
            raise Review('Word 文件含不支持的对象或内容')
        if 'word/document.xml' not in names or '[Content_Types].xml' not in names:
            raise Review('Word 文件损坏或无法读取')
        for name in names:
            if not allowed.fullmatch(name):
                continue
            try:
                data = z.read(name)
                if len(data) > 50000000:
                    raise Review('Word 文件过大，需要人工处理')
                nsmap = []
                for _, pair in ET.iterparse(_io.BytesIO(data), events=('start-ns',)):
                    if pair not in nsmap:
                        nsmap.append(pair)
                namespaces[name] = nsmap
                root = ET.fromstring(data)
            except (ET.ParseError, OSError, KeyError):
                raise Review('Word 文件损坏或无法读取')
            roots[name] = root
            if any(el.tag in forbidden for el in root.iter()):
                raise Review('Word 文件含隐藏内容、修订、批注、字段或图片')
            if name.endswith('.rels'):
                for rel in list(root):
                    if rel.attrib.get('TargetMode', '').lower() == 'external':
                        raise Review('Word 文件含外部链接')
                    target = rel.attrib.get('Target', '')
                    base = '' if name == '_rels/.rels' else name.split('/_rels/')[0]
                    resolved = posixpath.normpath(posixpath.join(base, target.lstrip('/'))) if not target.startswith('/') else target.lstrip('/')
                    if dropped.match(resolved):
                        root.remove(rel)
                    elif resolved not in names:
                        raise Review('Word 文件关系不完整')
            if name == '[Content_Types].xml':
                for child in list(root):
                    if dropped.match(child.attrib.get('PartName','').lstrip('/')):
                        root.remove(child)
        text_parts = [n for n in roots if n == 'word/document.xml' or re.fullmatch(r'word/(?:header|footer)\d+\.xml', n, re.I)]
        for name in text_parts:
            root = roots[name]
            sequence = []
            def walk(element):
                if element.tag == w+'tbl':
                    rows = []
                    for row in element.findall(w+'tr'):
                        cells = []
                        for cell in row.findall(w+'tc'):
                            if any(x.tag in {w+'gridSpan', w+'vMerge', w+'hMerge', w+'tbl'} for x in cell.iter()):
                                raise Review('Word 表格有合并或嵌套单元格')
                            ids = []
                            for para in cell.findall(w+'p'):
                                ids.extend(_docx_chunks(para, chunks))
                            cells.append(ids)
                        rows.append(cells)
                    tables.append(rows)
                    return
                if element.tag == w+'p':
                    sequence.extend(_docx_chunks(element, chunks))
                    return
                for child in element:
                    walk(child)
            walk(root)
            sequences.append(sequence)
        direct = {}
        discoveries = []
        counts = Counter()
        def record(idx, start, end, kind):
            text = chunks[idx][0]
            while start < end and text[start].isspace(): start += 1
            while end > start and text[end-1].isspace(): end -= 1
            if start == end:
                raise Review('Word 字段缺少可识别的值')
            raw = text[start:end]
            direct.setdefault(idx, []).append((start, end, kind))
            usekind = kind
            if kind == 'account_number' and (not any(c.isdecimal() for c in raw) or any(c.isalpha() for c in raw)):
                usekind = 'full'
            discoveries.append((usekind, raw))
            counts[kind] += 1
        if literals is None:
            # Inline labels can occur in body, tables, headers and footers.
            for idx, (text, _) in enumerate(chunks):
                matches = label_matches(text)
                for j, match in enumerate(matches):
                    kind = match.lastgroup
                    if kind not in selected:
                        continue
                    end = matches[j+1].start() if j+1 < len(matches) else len(text)
                    tail = text[match.end():end]
                    sep = re.match(r'^[\s:：=＝\-–—#＃]*', tail).group()
                    if tail[len(sep):].strip():
                        record(idx, match.end()+len(sep), end, kind)
            for seq in sequences:
                for i, idx in enumerate(seq):
                    text = chunks[idx][0]
                    matches = label_matches(text)
                    if len(matches) != 1 or matches[0].lastgroup not in selected:
                        continue
                    m = matches[0]
                    if not SEPARATOR.fullmatch(text[:m.start()]) or not SEPARATOR.fullmatch(text[m.end():]):
                        continue
                    if i+1 >= len(seq) or label_matches(chunks[seq[i+1]][0]):
                        raise Review('Word 字段缺少相邻的值')
                    j = seq[i+1]
                    record(j, 0, len(chunks[j][0]), m.lastgroup)
            for rows in tables:
                for ri, row in enumerate(rows):
                    labels = {}
                    for ci, ids in enumerate(row):
                        if len(ids) != 1:
                            continue
                        text = chunks[ids[0]][0]
                        matches = label_matches(text)
                        if len(matches) == 1 and SEPARATOR.fullmatch(text[:matches[0].start()]) and SEPARATOR.fullmatch(text[matches[0].end():]):
                            labels[ci] = matches[0].lastgroup
                    for ci, kind in labels.items():
                        if kind not in selected:
                            continue
                        if len(labels) > 1:
                            found = False
                            for later in rows[ri+1:]:
                                if ci >= len(later):
                                    continue
                                ids = later[ci]
                                for idx in ids:
                                    text = chunks[idx][0]
                                    if label_matches(text):
                                        raise Review('Word 表格结构不明确')
                                    if text.strip():
                                        record(idx, 0, len(text), kind)
                                        found = True
                            if not found:
                                raise Review('Word 表格字段缺少值')
                        else:
                            if ci+1 >= len(row) or not row[ci+1]:
                                raise Review('Word 表格字段缺少相邻的值')
                            for idx in row[ci+1]:
                                record(idx, 0, len(chunks[idx][0]), kind)
            if selected - counts.keys():
                raise Review('部分所选字段未匹配，未生成文件')
            targets = discoveries
        else:
            targets = literals
        matched = set()
        for idx, (text, nodes) in enumerate(chunks):
            matches = literal_spans(text, targets)
            matched.update(m[2] for m in matches)
            spans = [(a,b,kind) for a,b,_,kind in matches] + direct.get(idx, [])
            spans.sort()
            merged = []
            for start,end,kind in spans:
                if merged and start < merged[-1][1]:
                    prev = merged[-1]
                    # Identical numeric detections must retain account formatting.
                    newkind = kind if prev == (start,end,kind) else 'full'
                    merged[-1] = (prev[0], max(prev[1],end), newkind)
                else:
                    merged.append((start,end,kind))
            _docx_replace_nodes(nodes, text, [(a,b,mask_value(text[a:b],kind)) for a,b,kind in merged])
        if literals is not None and not matched:
            raise Review('没有找到所指定的值')
        # Ensure the actual logical text has no remaining requested value.
        for _, nodes in chunks:
            remaining = ''.join(n.text or '' for n in nodes)
            if literal_spans(remaining, targets):
                raise Review('Word 文件仍包含未处理的敏感值')
        # Generic metadata and cached thumbnails are omitted; check other retained
        # text/attribute values for complete selected values before serialization.
        for name, root in roots.items():
            for el in root.iter():
                vals = list(el.attrib.values())
                if name not in text_parts and el.text:
                    vals.append(el.text)
                if name in text_parts and el.tag != w+'t' and el.text and el.text.strip():
                    vals.append(el.text)
                for val in vals:
                    if len(val) >= 4 and literal_spans(val, targets):
                        raise Review('Word 文件的设置、样式或属性含敏感值')
        with zipfile.ZipFile(dest, 'w', compression=zipfile.ZIP_DEFLATED) as out:
            for name, root in roots.items():
                for prefix, uri in namespaces[name]:
                    try: ET.register_namespace(prefix, uri)
                    except ValueError: pass
                xml = ET.tostring(root, encoding='utf-8', xml_declaration=True)
                # ElementTree omits namespace declarations referenced only in
                # mc:Ignorable values; preserve those prefixes for Word.
                from xml.sax.saxutils import quoteattr
                ignorable = set()
                for el in root.iter():
                    ignorable.update(el.attrib.get('{http://schemas.openxmlformats.org/markup-compatibility/2006}Ignorable', '').split())
                nslookup = dict(namespaces[name])
                root_start = xml.find(b'<', xml.find(b'?>') + 2)
                root_end = xml.find(b'>', root_start)
                head = xml[root_start:root_end]
                extra = b''
                for prefix in sorted(ignorable):
                    if not re.fullmatch(r'[A-Za-z_][\w.\-]*', prefix) or prefix not in nslookup:
                        raise Review('Word 兼容性命名空间不完整')
                    if (b'xmlns:' + prefix.encode() + b'=') not in head:
                        extra += (' xmlns:' + prefix + '=' + quoteattr(nslookup[prefix])).encode('utf-8')
                if extra:
                    xml = xml[:root_end] + extra + xml[root_end:]
                out.writestr(name, xml)
        return Counter({i: 1 for i in matched}) if literals is not None else counts


def parse_args():
    ap = argparse.ArgumentParser(description='本地文档字段脱敏；字段放在 -- 后面')
    ap.add_argument('--input', type=Path, default=Path(__file__).resolve().parent / 'input')
    ap.add_argument('--output', type=Path, default=Path(__file__).resolve().parent / 'output')
    ap.add_argument('--literal', action='store_true', help='将 -- 后面的文本作为要完全遮盖的值')
    ap.add_argument('--account-value', action='append', default=[], help='指定仅保留首尾三位的账号，可重复')
    ap.add_argument('fields', nargs='*', help='name、account name、account holder name、account number')
    args = ap.parse_args()
    aliases = {
        'name': {'account_name', 'account_holder'},
        'account name': {'account_name'},
        'account holder name': {'account_holder'},
        'account holder': {'account_holder'},
        'account number': {'account_number'},
    }
    normalized = [' '.join(field.lower().split()) for field in args.fields]
    literal_mode = args.literal or bool(args.account_value) or bool(normalized and not all(v in aliases for v in normalized))
    args.literals = None
    if literal_mode:
        args.literals = [('full', v) for v in args.fields] + [('account_number', v) for v in args.account_value]
        if not args.literals:
            ap.error('指定值模式至少需要一个待遮盖的值')
        for kind, value in args.literals:
            if not value.strip() or '\n' in value or '\r' in value or not literal_key(value, kind == 'account_number'):
                ap.error('待遮盖的值不能为空或跨行')
            if kind == 'account_number' and any(not c.isdecimal() for c in literal_key(value, True)):
                ap.error('账号值只能包含数字和常见分隔符')
        args.selected = set()
        return args
    args.selected = set()
    if not args.fields:
        args.selected = {'account_name', 'account_holder', 'account_number'}
    for field in args.fields:
        key = ' '.join(field.lower().split())
        if key not in aliases:
            ap.error('未知字段。可用: name, account name, account holder name, account number')
        args.selected.update(aliases[key])
    return args

def main():
    args = parse_args()
    inp = args.input.resolve()
    output = args.output.resolve()
    if inp == output or inp in output.parents or output in inp.parents:
        print('输入和输出目录必须分开，不能互相包含。', file=sys.stderr)
        return 2
    if not inp.is_dir():
        if inp == (Path(__file__).resolve().parent / 'input'):
            inp.mkdir(parents=True, exist_ok=True)
            print('已创建 input 文件夹；请放入待处理文件后重新运行。')
            return 1
        print('输入目录不存在。', file=sys.stderr)
        return 2
    output.mkdir(parents=True, exist_ok=True)
    files = sorted((p for p in inp.iterdir() if p.is_file() and p.suffix.lower() in {'.pdf', '.docx', '.xlsx'}), key=lambda p: p.name.casefold())
    if not files:
        print('输入目录中没有支持的文件。')
        return 1
    failed = False
    for i, path in enumerate(files, 1):
        suffix = path.suffix.lower() if path.suffix.lower() in {'.xlsx', '.docx'} else '.pdf'
        # Exclusive publication: never silently replace a previous output.
        dest = output / ('redacted_%04d%s' % (i, suffix))
        if dest.exists():
            print('文件 %04d: 输出文件已存在，未覆盖。' % i)
            failed = True
            continue
        try:
            with tempfile.TemporaryDirectory(prefix='redact-') as tmp:
                staged = Path(tmp) / ('result' + suffix)
                if suffix == '.xlsx':
                    counts = redact_literal_xlsx(path, staged, args.literals) if args.literals is not None else redact_xlsx(path, staged, args.selected)
                elif suffix == '.docx':
                    counts = redact_editable_docx(path, staged, args.selected, args.literals)
                else:
                    counts = redact_literal_pdf(path, staged, args.literals) if args.literals is not None else redact_pdf(path, staged, args.selected)
                # Only sanitized bytes are staged in the output directory. Windows rename
                # is atomic and does not replace an existing destination.
                with tempfile.NamedTemporaryFile(prefix='.redact-safe-', suffix=suffix, dir=output, delete=False) as f:
                    safe = Path(f.name)
                    with staged.open('rb') as source:
                        shutil.copyfileobj(source, f)
                try:
                    os.rename(safe, dest)
                finally:
                    safe.unlink(missing_ok=True)
            if args.literals is not None:
                missing = len(args.literals) - sum(1 for i in range(len(args.literals)) if i in counts)
                if missing:
                    print('文件 %04d: 已生成；%d 个指定值未匹配，请逐页复核。' % (i, missing))
                elif counts.get('_ocr'):
                    print('文件 %04d: 已生成；含 OCR 页面，请逐页复核。' % i)
                else:
                    print('文件 %04d: 已生成。' % i)
            elif counts.get('_ocr'):
                print('文件 %04d: 已生成；含 OCR 页面，请逐页复核。' % i)
            else:
                print('文件 %04d: 已生成。' % i)
        except Review as exc:
            print('文件 %04d: 需要复核：%s。' % (i, exc))
            failed = True
        except Exception:
            # Never expose file names or document text in diagnostic output.
            print('文件 %04d: 处理失败，需要人工复核。' % i)
            failed = True
    return 1 if failed else 0

if __name__ == '__main__':
    sys.exit(main())
