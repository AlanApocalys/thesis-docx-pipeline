#!/usr/bin/env python3
"""
论文提取工具 - 将 Word 文档解构为 MD + assets + 元数据
支持：图片、表格、公式（OMML + OLE 公式对象）提取，自动题注生成
"""

import os
import re
import csv
import json
import argparse
from datetime import datetime
from pathlib import Path
from typing import Dict, List, Optional, Tuple
from collections import Counter, defaultdict

from docx import Document
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.shared import Pt
from lxml import etree


NS = {
    'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
    'm': 'http://schemas.openxmlformats.org/officeDocument/2006/math',
    'r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
    'o': 'urn:schemas-microsoft-com:office:office',
    'v': 'urn:schemas-microsoft-com:vml',
    'w10': 'urn:schemas-microsoft-com:office:word',
}


def ns_tag(prefix: str, local: str) -> str:
    return f"{{{NS[prefix]}}}{local}"


# ═══════════════════════════════════════════════════════════
# 模块 1: 基础工具
# ═══════════════════════════════════════════════════════════

class Logger:
    """日志记录器"""
    
    def __init__(self, log_file: str):
        self.log_file = log_file
        self.messages: List[str] = []
    
    def log(self, level: str, message: str):
        entry = f"[{level}] {message}"
        self.messages.append(entry)
        print(entry)
    
    def info(self, message: str):
        self.log("INFO", message)
    
    def warning(self, message: str):
        self.log("WARN", message)
    
    def error(self, message: str):
        self.log("ERROR", message)
    
    def save(self):
        with open(self.log_file, 'w', encoding='utf-8') as f:
            f.write("# 提取日志\n\n")
            f.write(f"生成时间：{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n\n")
            f.write("## 日志内容\n\n```text\n")
            f.write('\n'.join(self.messages))
            f.write("\n```\n")


def sanitize_filename(name: str) -> str:
    """清理文件名中的非法字符"""
    # 替换 Windows 非法字符
    for char in ['\\', '/', ':', '*', '?', '"', '<', '>', '|']:
        name = name.replace(char, '_')
    # 替换空格为下划线（可选）
    name = name.replace(' ', '-')
    # 限制长度
    if len(name) > 100:
        name = name[:100]
    return name


def ensure_dirs(output_dir: str) -> Dict[str, str]:
    """创建输出目录结构"""
    dirs = {
        'root': output_dir,
        'assets': os.path.join(output_dir, 'assets'),
        'figures': os.path.join(output_dir, 'assets', 'figures'),
        'tables': os.path.join(output_dir, 'assets', 'tables'),
        'equations': os.path.join(output_dir, 'assets', 'equations'),
    }
    for d in dirs.values():
        os.makedirs(d, exist_ok=True)
    return dirs


# ═══════════════════════════════════════════════════════════
# 模块 2: 结构识别
# ═══════════════════════════════════════════════════════════

class StructureAnalyzer:
    """文档结构分析器"""
    
    def __init__(self, doc: Document, logger: Logger):
        self.doc = doc
        self.logger = logger
        self.paragraphs = list(doc.paragraphs)
        self.tables = list(doc.tables)
        
        # 分析结果
        self.sections: List[Dict] = []  # 章节信息
        self.section_breaks: List[int] = []  # 分节符位置
        self.style_mapping: Dict[str, str] = {}  # 样式映射
        
    def analyze(self) -> Dict:
        """分析文档结构"""
        self._identify_sections()
        self._find_section_breaks()
        self._collect_styles()
        
        return {
            'sections': self.sections,
            'section_breaks': self.section_breaks,
            'style_mapping': self.style_mapping,
            'total_paragraphs': len(self.paragraphs),
            'total_tables': len(self.tables),
        }
    
    def _identify_sections(self):
        """识别章节边界"""
        chapter_num = 0
        
        for i, para in enumerate(self.paragraphs):
            style = para.style.name if para.style else ''
            text = para.text.strip()
            
            # 识别 Heading 1 作为章标题
            if style == 'Heading 1' and text:
                # 检查是否是特殊标题（摘要、致谢等）
                if self._is_special_heading(text):
                    continue
                
                chapter_num += 1
                self.sections.append({
                    'chapter': chapter_num,
                    'title': self._clean_title(text),
                    'start_para': i,
                    'end_para': i,  # 后续会更新
                    'figures': [],
                    'tables': [],
                    'equations': [],
                })
                self.logger.info(f"识别到第{chapter_num}章：{text} (段落 {i})")
        
        # 更新每章的结束位置
        for j, sec in enumerate(self.sections):
            if j < len(self.sections) - 1:
                sec['end_para'] = self.sections[j + 1]['start_para'] - 1
            else:
                sec['end_para'] = len(self.paragraphs) - 1
    
    def _is_special_heading(self, text: str) -> bool:
        """判断是否是特殊标题（不计入章节）"""
        special = {'摘要', 'abstract', '目录', 'contents', '主要符号表', 
                   '参考文献', '致谢', '致  谢', '附录', '攻读'}
        text_lower = text.lower()
        for s in special:
            if s in text_lower:
                return True
        return False
    
    def _clean_title(self, text: str) -> str:
        """清理标题中的编号前缀"""
        # 去除"第 X 章"
        text = re.sub(r'^第\s*[\d 一二三四五六七八九十百千]+\s*章\s*', '', text)
        # 去除"X.X.X"编号
        text = re.sub(r'^\d+(\.\d+)*\s*', '', text)
        return text.strip()
    
    def _find_section_breaks(self):
        """查找分节符位置"""
        # 通过段落样式变化推测分节符
        # 注意：docx 库不直接支持分节符检测，这里通过 Heading 1 位置近似
        for sec in self.sections:
            self.section_breaks.append(sec['start_para'])
    
    def _collect_styles(self):
        """收集文档中使用的样式"""
        styles = Counter(p.style.name if p.style else '无样式' for p in self.paragraphs)
        self.style_mapping = {name: self._describe_style(name) for name, _ in styles.most_common()}
    
    def _describe_style(self, style_name: str) -> str:
        """描述样式的用途"""
        mapping = {
            'Heading 1': '一级标题（章）',
            'Heading 2': '二级标题（节）',
            'Heading 3': '三级标题（小节）',
            'Normal': '正文段落',
            'Caption': '题注',
        }
        return mapping.get(style_name, '自定义样式')
    
    def get_chapter_for_para(self, para_index: int) -> Optional[int]:
        """获取段落所属的章节号"""
        for sec in self.sections:
            if sec['start_para'] <= para_index <= sec['end_para']:
                return sec['chapter']
        return None


# ═══════════════════════════════════════════════════════════
# 模块 3: 图片提取
# ═══════════════════════════════════════════════════════════

class FigureExtractor:
    """图片提取器 - 完全忽略原文档题注，全部重新生成"""
    
    def __init__(self, doc: Document, dirs: Dict[str, str], logger: Logger):
        self.doc = doc
        self.dirs = dirs
        self.logger = logger
        self.figures: List[Dict] = []  # 提取的图片信息
        self.figure_count: Dict[int, int] = {}  # 每章的图片计数
        
    def extract_all(self, structure: StructureAnalyzer) -> List[Dict]:
        """提取所有图片，完全忽略原文档题注"""
        for para_idx, para in enumerate(structure.paragraphs):
            chapter = structure.get_chapter_for_para(para_idx)
            if chapter is None:
                continue
            
            if self._has_image(para):
                next_num = self._get_figure_num(chapter)
                image_files = self._extract_images_from_para(para, chapter, next_num)

                for local_num, img_file in image_files:
                    caption = f'图{chapter}-{local_num}'
                    self.figures.append({
                        'id': caption,
                        'para': para_idx,
                        'chapter': chapter,
                        'file': img_file,
                        'caption': caption,  # 使用生成的题注
                        'original_caption': None,  # 原文档题注被忽略
                    })
                    self.logger.info(f"提取图片：{img_file} -> {caption}")
                    self.figure_count[chapter] = local_num + 1
        
        return self.figures
    
    def _has_image(self, para) -> bool:
        """判断段落是否包含图片"""
        for run in para.runs:
            for drawing in run._r.findall('.//' + qn('w:drawing')):
                return True
            for pict in run._r.findall('.//' + qn('w:pict')):
                return True
            for obj in run._r.findall('.//' + ns_tag('w', 'object')):
                if self._extract_visio_object_item(para, obj) is not None:
                    return True
        return False
    
    def _extract_images_from_para(self, para, chapter: int, fig_num: int) -> List[Tuple[int, str]]:
        """从段落中提取图片并保存"""
        image_files = []
        
        for run in para.runs:
            # 查找 blip 元素（图片引用）
            for blip in run._r.findall('.//' + qn('a:blip')):
                embed_id = blip.get(qn('r:embed'))
                if embed_id:
                    try:
                        # 从文档部分获取图片
                        part = run.part.related_parts.get(embed_id)
                        if part and hasattr(part, 'image'):
                            # 生成简短文件名（只使用编号）
                            filename = f'图{chapter}-{fig_num}.png'
                            filepath = os.path.join(self.dirs['figures'], filename)
                            
                            # 保存图片
                            with open(filepath, 'wb') as f:
                                f.write(part.image.blob)
                            
                            image_files.append((fig_num, f'assets/figures/{filename}'))
                            fig_num += 1
                    except Exception as e:
                        self.logger.warning(f"图片提取失败：{e}")

            for obj in run._r.findall('.//' + ns_tag('w', 'object')):
                item = self._extract_visio_object_item(para, obj)
                if item is None:
                    continue
                try:
                    meta_rel_path = self._save_visio_figure_object(item, chapter, fig_num, para)
                    image_files.append((fig_num, meta_rel_path))
                    fig_num += 1
                except Exception as e:
                    self.logger.warning(f"Visio 对象提取失败：{e}")
        
        return image_files

    def _is_visio_prog_id(self, prog_id: str) -> bool:
        return (prog_id or '').strip().lower() == 'visio.drawing.15'

    def _extract_visio_object_item(self, para, object_element) -> Optional[Dict]:
        run_element = object_element.getparent()
        ole_object = object_element.find('.//' + ns_tag('o', 'OLEObject'))
        if ole_object is None:
            return None
        prog_id = ole_object.get('ProgID') or ''
        if not self._is_visio_prog_id(prog_id):
            return None

        object_rid = ole_object.get(ns_tag('r', 'id'))
        preview = object_element.find('.//' + ns_tag('v', 'imagedata'))
        preview_rid = preview.get(ns_tag('r', 'id')) if preview is not None else None

        object_part = para.part.related_parts.get(object_rid) if object_rid else None
        preview_part = para.part.related_parts.get(preview_rid) if preview_rid else None
        if object_part is None:
            self.logger.warning(f"跳过无法解析的 Visio 对象：ProgID={prog_id}，缺少 OLE 部件")
            return None

        return {
            'kind': 'visio_object',
            'prog_id': prog_id,
            'xml': etree.tostring(object_element, encoding='unicode', pretty_print=True),
            'run_xml': etree.tostring(run_element, encoding='unicode', pretty_print=True) if run_element is not None else None,
            'object_rel_id': object_rid,
            'preview_rel_id': preview_rid,
            'object_blob': object_part.blob,
            'object_name': Path(str(object_part.partname)).name,
            'object_content_type': getattr(object_part, 'content_type', 'application/vnd.openxmlformats-officedocument.oleObject'),
            'preview_blob': preview_part.blob if preview_part is not None else None,
            'preview_name': Path(str(preview_part.partname)).name if preview_part is not None else None,
            'preview_content_type': getattr(preview_part, 'content_type', None) if preview_part is not None else None,
        }

    def _save_visio_figure_object(self, item: Dict, chapter: int, fig_num: int, para) -> str:
        stem = f'图{chapter}-{fig_num}'
        object_ext = Path(item['object_name']).suffix or '.bin'
        object_name = sanitize_filename(f"{stem}{object_ext}")
        object_rel_path = os.path.join('assets', 'figures', object_name)
        object_path = os.path.join(self.dirs['figures'], object_name)
        with open(object_path, 'wb') as f:
            f.write(item['object_blob'])

        preview_rel_path = None
        if item.get('preview_blob') is not None and item.get('preview_name'):
            preview_ext = Path(item['preview_name']).suffix or '.emf'
            preview_name = sanitize_filename(f"{stem}_preview{preview_ext}")
            preview_rel_path = os.path.join('assets', 'figures', preview_name)
            preview_path = os.path.join(self.dirs['figures'], preview_name)
            with open(preview_path, 'wb') as f:
                f.write(item['preview_blob'])

        meta_name = sanitize_filename(f"{stem}.object.json")
        meta_rel_path = os.path.join('assets', 'figures', meta_name)
        meta_path = os.path.join(self.dirs['figures'], meta_name)
        meta = {
            'kind': 'figure_object',
            'prog_id': item['prog_id'],
            'xml': item['xml'],
            'run_xml': item.get('run_xml'),
            'object_rel_id': item['object_rel_id'],
            'preview_rel_id': item['preview_rel_id'],
            'object_file': object_rel_path,
            'object_content_type': item['object_content_type'],
            'preview_file': preview_rel_path,
            'preview_content_type': item.get('preview_content_type'),
        }
        with open(meta_path, 'w', encoding='utf-8') as f:
            json.dump(meta, f, ensure_ascii=False, indent=2)
        return meta_rel_path
    
    def _get_figure_num(self, chapter: int) -> int:
        """获取章节内图片序号"""
        return self.figure_count.get(chapter, 1)


# ═══════════════════════════════════════════════════════════
# 模块 4: 表格提取
# ═══════════════════════════════════════════════════════════

class TableExtractor:
    """表格提取器 - 完全忽略原文档题注，全部重新生成"""
    
    def __init__(self, doc: Document, dirs: Dict[str, str], logger: Logger):
        self.doc = doc
        self.dirs = dirs
        self.logger = logger
        self.tables: List[Dict] = []
        self.table_count: Dict[int, int] = {}
        
    def extract_all(self, structure: StructureAnalyzer) -> List[Dict]:
        """提取所有表格，完全忽略原文档题注"""
        # 遍历文档中的所有表格
        for tbl_idx, table in enumerate(self.doc.tables):
            # 找到表格在段落中的位置（近似）
            para_idx = self._find_table_position(structure, tbl_idx)
            chapter = structure.get_chapter_for_para(para_idx)
            
            # 如果找不到章节，默认为第 1 章
            if chapter is None:
                chapter = 1
            
            # 生成新题注（完全忽略原文档）
            tbl_num = self._get_table_num(chapter)
            caption = f'表{chapter}-{tbl_num}'
            
            # 提取表格为 CSV
            csv_file = self._extract_table_to_csv(table, chapter, tbl_num)
            
            self.tables.append({
                'id': caption,
                'para': para_idx,
                'chapter': chapter,
                'file': csv_file,
                'caption': caption,
                'original_caption': None,  # 原文档题注被忽略
                'original_index': tbl_idx,
            })
            self.logger.info(f"提取表格：{csv_file} -> {caption}")
            self.table_count[chapter] = tbl_num + 1
        
        return self.tables
    
    def _find_table_position(self, structure: StructureAnalyzer, tbl_idx: int) -> int:
        """找到表格对应的段落位置 - 基于 XML 元素顺序"""
        table = self.doc.tables[tbl_idx]
        tbl_element = table._element
        
        # 获取表格在 XML 中的位置
        # 遍历 body 中的所有子元素，找到表格的位置
        body = self.doc.element.body
        elements = list(body)
        
        tbl_pos = -1
        for i, elem in enumerate(elements):
            if elem.tag.endswith('tbl'):
                if tbl_element == elem:
                    tbl_pos = i
                    break
        
        # 找到表格前面的段落
        for i in range(tbl_pos - 1, -1, -1):
            elem = elements[i]
            if elem.tag.endswith('p'):
                # 找到段落，返回其在 paragraphs 中的索引
                for para_idx, para in enumerate(structure.paragraphs):
                    if para._p == elem:
                        return para_idx
        
        # 如果找不到，返回 0
        return 0
    
    def _extract_table_to_csv(self, table, chapter: int, tbl_num: int) -> str:
        """将表格提取为 CSV 文件"""
        filename = f'表{chapter}-{tbl_num}.csv'
        filepath = os.path.join(self.dirs['tables'], filename)
        
        # 提取表格数据
        data = []
        for row in table.rows:
            row_data = []
            for cell in row.cells:
                cell_text = cell.text.replace('\n', ' ').replace('\r', '')
                row_data.append(cell_text)
            data.append(row_data)
        
        # 写入 CSV
        with open(filepath, 'w', encoding='utf-8-sig', newline='') as f:
            writer = csv.writer(f)
            writer.writerows(data)
        
        return f'assets/tables/{filename}'
    
    def _get_table_num(self, chapter: int) -> int:
        """获取章节内表格序号"""
        return self.table_count.get(chapter, 1)


# ═══════════════════════════════════════════════════════════
# 模块 5: 公式提取
# ═══════════════════════════════════════════════════════════

class EquationExtractor:
    """公式提取器（OMML + OLE 公式对象）- 提取独立公式和行内公式"""
    
    def __init__(self, doc: Document, dirs: Dict[str, str], logger: Logger):
        self.doc = doc
        self.dirs = dirs
        self.logger = logger
        self.equations: List[Dict] = []  # 独立公式
        self.inline_equations: List[Dict] = []  # 行内公式
        self.equation_count: Dict[int, int] = {}  # 每章独立公式计数
        self.inline_eq_count: int = 0  # 行内公式全局计数
        self.inline_object_count: int = 0  # 行内对象公式全局计数
        
    def extract_all(self, structure: StructureAnalyzer) -> Tuple[List[Dict], List[Dict]]:
        """提取所有公式（独立公式 + 行内公式）"""
        for para_idx, para in enumerate(structure.paragraphs):
            chapter = structure.get_chapter_for_para(para_idx)
            if chapter is None:
                chapter = 1

            equation_items = self._collect_equation_items_in_para(para)

            if not equation_items:
                continue

            is_independent = self._is_equation_para(para, structure)

            for item in equation_items:
                if item['kind'] == 'omml':
                    eq_xml = item['xml']
                    if is_independent:
                        eq_num = self._get_equation_num(chapter)
                        caption = f'公式{chapter}-{eq_num}'

                        filename = f'公式{chapter}-{eq_num}.xml'
                        filepath = os.path.join(self.dirs['equations'], filename)

                        with open(filepath, 'w', encoding='utf-8') as f:
                            f.write(eq_xml)

                        self.equations.append({
                            'id': caption,
                            'para': para_idx,
                            'chapter': chapter,
                            'file': f'assets/equations/{filename}',
                            'caption': caption,
                            'type': 'independent',
                            'format': 'omml',
                            'order': item['order'],
                        })
                        self.logger.info(f"提取独立公式：{filename} -> {caption}")
                        self.equation_count[chapter] = eq_num + 1
                    else:
                        self.inline_eq_count += 1
                        caption = f'行内公式{self.inline_eq_count}'

                        filename = f'行内公式{self.inline_eq_count}.xml'
                        filepath = os.path.join(self.dirs['equations'], filename)

                        with open(filepath, 'w', encoding='utf-8') as f:
                            f.write(eq_xml)

                        self.inline_equations.append({
                            'id': caption,
                            'para': para_idx,
                            'chapter': chapter,
                            'file': f'assets/equations/{filename}',
                            'caption': caption,
                            'type': 'inline',
                            'format': 'omml',
                            'order': item['order'],
                        })
                        self.logger.info(f"提取行内公式：{filename} -> {caption}")
                    continue

                if item['kind'] != 'object':
                    continue

                meta_file = self._save_equation_object(item, chapter, para_idx, is_independent)
                if is_independent:
                    eq_num = self._get_equation_num(chapter)
                    caption = f'公式{chapter}-{eq_num}'

                    self.equations.append({
                        'id': caption,
                        'para': para_idx,
                        'chapter': chapter,
                        'file': meta_file,
                        'caption': caption,
                        'type': 'independent_object',
                        'format': 'ole',
                        'prog_id': item['prog_id'],
                        'order': item['order'],
                    })
                    self.logger.info(f"提取独立对象公式：{os.path.basename(meta_file)} -> {caption}")
                    self.equation_count[chapter] = eq_num + 1
                else:
                    self.inline_object_count += 1
                    caption = f'行内对象公式{self.inline_object_count}'
                    self.inline_equations.append({
                        'id': caption,
                        'para': para_idx,
                        'chapter': chapter,
                        'file': meta_file,
                        'caption': caption,
                        'type': 'inline_object',
                        'format': 'ole',
                        'prog_id': item['prog_id'],
                        'order': item['order'],
                    })
                    self.logger.info(f"提取行内对象公式：{os.path.basename(meta_file)} -> {caption}")
        
        return self.equations, self.inline_equations
    
    def _is_equation_para(self, para, structure) -> bool:
        """判断段落是否是独立公式段落"""
        text = para.text.strip()

        style = para.style.name if para.style else ''
        eq_count = len(self._collect_equation_items_in_para(para))

        if style == 'Caption':
            return True

        if eq_count == 0:
            return False

        if eq_count > 1:
            return False

        plain_math = self._extract_plain_math_text(para)
        stripped_text = self._normalize_text(text)

        # 纯公式段仍然优先视为独立公式，但过于简单的符号应保留为行内公式。
        if not self._paragraph_has_non_equation_text(para):
            if self._looks_like_inline_symbol(plain_math):
                return False
            return True

        if len(stripped_text) >= 40:
            return False

        # “其中/例如/可表示为”等引导性语句中的公式通常应当保留为行内公式。
        if re.search(r'(其中|例如|如|设|记|令|可表示为|定义为|记为)', stripped_text):
            return False

        return False

    def _normalize_text(self, text: str) -> str:
        text = text.replace('\u200b', '').replace('\ufeff', '')
        return re.sub(r'\s+', ' ', text).strip()

    def _paragraph_has_non_equation_text(self, para) -> bool:
        """判断段落中是否存在明确的非公式正文文本"""
        meaningful_tags = {'oMath', 'oMathPara', 'r', 'proofErr'}
        for child in para._p:
            tag = child.tag.split('}')[-1] if '}' in child.tag else child.tag
            if tag == 'pPr':
                continue
            if tag not in meaningful_tags:
                return True
            if tag == 'r':
                text = ''.join(t.text or '' for t in child.findall('.//' + qn('w:t')))
                if self._normalize_text(text):
                    return True
        return False

    def _extract_plain_math_text(self, para) -> str:
        """提取段落内公式的大致可读文本，用于粗分类"""
        tokens: List[str] = []
        for node in para._p.findall('.//' + qn('m:t')):
            if node.text:
                tokens.append(node.text)
        return ''.join(tokens).strip()

    def _looks_like_inline_symbol(self, math_text: str) -> bool:
        """过于简单的变量/符号不应当被抽成独立公式"""
        normalized = re.sub(r'\s+', '', math_text)
        if not normalized:
            return False
        if len(normalized) <= 3:
            return True
        if len(normalized) <= 6 and not re.search(r'[=<>+\-*/∑∫≈≤≥]', normalized):
            return True
        return False
    
    def _collect_equation_items_in_para(self, para) -> List[Dict]:
        """按段落内出现顺序收集公式项（OMML + OLE 对象）"""
        items: List[Dict] = []
        order = 0

        for child in para._p:
            tag = child.tag.split('}')[-1] if '}' in child.tag else child.tag
            if tag == 'oMath':
                items.append({
                    'kind': 'omml',
                    'xml': self._element_to_xml(child),
                    'order': order,
                })
                order += 1
                continue
            if tag == 'oMathPara':
                for o_math in child.findall('.//' + qn('m:oMath')):
                    items.append({
                        'kind': 'omml',
                        'xml': self._element_to_xml(o_math),
                        'order': order,
                    })
                    order += 1
                continue
            if tag != 'r':
                continue
            for run_child in child:
                run_tag = run_child.tag.split('}')[-1] if '}' in run_child.tag else run_child.tag
                if run_tag != 'object':
                    continue
                obj_item = self._extract_object_item(para, run_child)
                if obj_item is None:
                    continue
                obj_item['order'] = order
                items.append(obj_item)
                order += 1

        return items

    def _is_equation_prog_id(self, prog_id: str) -> bool:
        prog = (prog_id or '').lower()
        keywords = ['axmath', 'mathtype', 'equation', 'eqneditor', 'mathml']
        return any(key in prog for key in keywords)

    def _extract_object_item(self, para, object_element) -> Optional[Dict]:
        run_element = object_element.getparent()
        ole_object = object_element.find('.//' + ns_tag('o', 'OLEObject'))
        if ole_object is None:
            return None

        prog_id = ole_object.get('ProgID') or ''
        if not self._is_equation_prog_id(prog_id):
            return None

        object_rid = ole_object.get(ns_tag('r', 'id'))
        preview = object_element.find('.//' + ns_tag('v', 'imagedata'))
        preview_rid = preview.get(ns_tag('r', 'id')) if preview is not None else None

        object_part = para.part.related_parts.get(object_rid) if object_rid else None
        preview_part = para.part.related_parts.get(preview_rid) if preview_rid else None

        if object_part is None:
            self.logger.warning(f"跳过无法解析的对象公式：ProgID={prog_id}，缺少 OLE 部件")
            return None

        return {
            'kind': 'object',
            'prog_id': prog_id,
            'xml': self._element_to_xml(object_element),
            'run_xml': etree.tostring(run_element, encoding='unicode', pretty_print=True) if run_element is not None else None,
            'object_rel_id': object_rid,
            'preview_rel_id': preview_rid,
            'object_blob': object_part.blob,
            'object_name': Path(str(object_part.partname)).name,
            'object_content_type': getattr(object_part, 'content_type', 'application/vnd.openxmlformats-officedocument.oleObject'),
            'preview_blob': preview_part.blob if preview_part is not None else None,
            'preview_name': Path(str(preview_part.partname)).name if preview_part is not None else None,
            'preview_content_type': getattr(preview_part, 'content_type', None) if preview_part is not None else None,
        }

    def _save_equation_object(self, item: Dict, chapter: int, para_idx: int, is_independent: bool) -> str:
        if is_independent:
            index = self._get_equation_num(chapter)
            stem = f'公式{chapter}-{index}'
        else:
            index = self.inline_object_count + 1
            stem = f'行内对象公式{index}'

        object_ext = Path(item['object_name']).suffix or '.bin'
        object_name = sanitize_filename(f"{stem}{object_ext}")
        object_rel_path = os.path.join('assets', 'equations', object_name)
        object_path = os.path.join(self.dirs['equations'], object_name)
        with open(object_path, 'wb') as f:
            f.write(item['object_blob'])

        preview_rel_path = None
        if item.get('preview_blob') is not None and item.get('preview_name'):
            preview_ext = Path(item['preview_name']).suffix or '.png'
            preview_name = sanitize_filename(f"{stem}_preview{preview_ext}")
            preview_rel_path = os.path.join('assets', 'equations', preview_name)
            preview_path = os.path.join(self.dirs['equations'], preview_name)
            with open(preview_path, 'wb') as f:
                f.write(item['preview_blob'])

        meta_name = sanitize_filename(f"{stem}.object.json")
        meta_rel_path = os.path.join('assets', 'equations', meta_name)
        meta_path = os.path.join(self.dirs['equations'], meta_name)
        meta = {
            'kind': 'equation_object',
            'chapter': chapter,
            'para': para_idx,
            'prog_id': item['prog_id'],
            'xml': item['xml'],
            'run_xml': item.get('run_xml'),
            'object_rel_id': item['object_rel_id'],
            'preview_rel_id': item['preview_rel_id'],
            'object_file': object_rel_path,
            'object_content_type': item['object_content_type'],
            'preview_file': preview_rel_path,
            'preview_content_type': item.get('preview_content_type'),
        }
        with open(meta_path, 'w', encoding='utf-8') as f:
            json.dump(meta, f, ensure_ascii=False, indent=2)
        return meta_rel_path
    
    def _element_to_xml(self, element) -> str:
        """将 XML 元素转换为字符串"""
        from lxml import etree
        
        # 使用 lxml 将元素转换为 XML 字符串
        xml_str = etree.tostring(element, encoding='unicode', pretty_print=True)
        
        # 确保命名空间声明存在
        if 'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"' not in xml_str:
            # 在根元素中添加命名空间
            xml_str = xml_str.replace('<m:oMath', 
                '<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"', 1)
        
        return xml_str
    
    def _get_equation_num(self, chapter: int) -> int:
        """获取章节内公式序号"""
        return self.equation_count.get(chapter, 1)


# ═══════════════════════════════════════════════════════════
# 模块 6: Markdown 生成
# ═══════════════════════════════════════════════════════════

class MarkdownGenerator:
    """Markdown 文档生成器 - 带标题编号统一与多级小标题识别"""

    def __init__(self, structure: StructureAnalyzer, dirs: Dict[str, str], logger: Logger):
        self.structure = structure
        self.dirs = dirs
        self.logger = logger
        self.paragraphs = structure.paragraphs
        self.toc_content: List[str] = []

    def _extract_toc(self):
        """提取目录内容"""
        in_toc = False
        self.toc_content = []
        
        for para in self.paragraphs:
            text = para.text.strip()
            
            if text == '目  录' or text == '目录':
                in_toc = True
                continue
            
            if in_toc and text.startswith('第') and '章' in text:
                break
            
            if in_toc and text:
                self.toc_content.append(text)
    
    def _normalize_title(self, title: str, ch1: int, ch2: int, ch3: int, level: int) -> str:
        """标准化标题编号"""
        # 移除现有编号
        title = re.sub(r'^\d+(\.\d+)*\s*', '', title)
        title = re.sub(r'^第\s*[\d 一二三四五六七八九十百千]+\s*章\s*', '', title)
        title = title.strip()
        
        # 添加统一编号
        if level == 1:
            return f"第{ch1}章  {title}"
        elif level == 2:
            return f"{ch1}.{ch2}  {title}"
        else:  # level == 3
            return f"{ch1}.{ch2}.{ch3}  {title}"
    
    def _clean_text(self, text: str) -> str:
        text = text.replace('\u200b', '').replace('\ufeff', '')
        return re.sub(r'\s+', ' ', text).strip()

    def _is_marker_only(self, text: str) -> bool:
        return bool(re.fullmatch(r'[（(]?\d+[)）]?', text) or re.fullmatch(r'\d+[.、]?', text))

    def _looks_like_body_sentence(self, text: str) -> bool:
        if len(text) > 30:
            return True
        if re.search(r'[，。；！？]', text):
            return True
        if text.endswith(('：', ':')):
            return True
        return False

    def _normalize_inline_heading_text(self, text: str) -> str:
        text = self._clean_text(text)
        text = re.sub(r'^[（(](\d+)[)）]\s*', r'（\1）', text)
        marker_match = re.match(r'^([（(]\d+[)）])\s*(.+)$', text)
        if marker_match:
            marker, rest = marker_match.groups()
            rest = re.sub(r'^\d+\s+', '', rest).strip()
            if rest:
                return f"{marker} {rest}"
            return marker
        text = re.sub(r'^(\d+)[.、]\s*', r'\1. ', text)
        return re.sub(r'^(\d+)\s+([^\d].+)$', r'\2', text).strip()

    def _next_meaningful_text(self, start_idx: int) -> str:
        for idx in range(start_idx + 1, len(self.paragraphs)):
            text = self._clean_text(self.paragraphs[idx].text)
            if text:
                return text
        return ''

    def _split_text_lines(self, text: str) -> List[str]:
        parts = []
        for line in text.splitlines():
            cleaned = self._clean_text(line)
            if cleaned:
                parts.append(cleaned)
        return parts

    def _infer_inline_heading(self, para_idx: int, text: str) -> Optional[Tuple[int, str]]:
        text = self._clean_text(text)
        if not text:
            return None
        if text.startswith('图') or text.startswith('表'):
            return None
        if self._is_marker_only(text):
            return None
        if text.endswith(('：', ':')):
            return None

        numbered_match = re.match(r'^([（(]\d+[)）]|\d+[.、])\s*(.+)$', text)
        if numbered_match:
            body = self._clean_text(numbered_match.group(2))
            if not body or self._looks_like_body_sentence(body):
                return None
            return 5, self._normalize_inline_heading_text(text)

        short_headings = {
            '互斥锁', '读写锁', '条件变量', '信号量', '容器', '迭代器',
            '算法', '输入层', '卷积层', '激活函数', '池化层', '全连接层',
            '输出层', 'Sigmoid 函数', 'ReLU 函数', '最大池化', '平均池化',
            '全局池化', '状态方程', '观测方程', '预测步骤', '更新步骤'
        }
        if text in short_headings:
            return 4, text

        leading_num_match = re.match(r'^(\d+)\s+(.+)$', text)
        if leading_num_match:
            body = self._clean_text(leading_num_match.group(2))
            if body and not self._looks_like_body_sentence(body):
                return 4, body

        next_text = self._next_meaningful_text(para_idx)
        if len(text) <= 14 and not self._looks_like_body_sentence(text) and next_text and len(next_text) > 20:
            return 4, text

        return None

    def generate(self, figures: List[Dict], tables: List[Dict],
                 equations: List[Dict], inline_equations: List[Dict]) -> str:
        """生成 Markdown 文档"""
        self._extract_toc()
        
        # 保存目录内容
        toc_path = os.path.join(self.dirs['root'], 'toc_raw.txt')
        with open(toc_path, 'w', encoding='utf-8') as f:
            f.write('\n'.join(self.toc_content))
        self.logger.info(f"保存原始目录：{toc_path}")
        
        figure_idx = defaultdict(list)
        for fig in figures:
            figure_idx[fig['para']].append(fig)

        table_idx = defaultdict(list)
        for tbl in tables:
            table_idx[tbl['para']].append(tbl)

        equation_idx = defaultdict(list)
        for eq in equations:
            equation_idx[eq['para']].append(eq)
        
        # 行内公式索引（按段落）
        inline_eq_by_para = {}
        for eq in inline_equations:
            para_idx = eq['para']
            if para_idx not in inline_eq_by_para:
                inline_eq_by_para[para_idx] = []
            inline_eq_by_para[para_idx].append(eq)

        lines = []
        lines.append("# 论文内容\n\n")
        lines.append(f"> 提取时间：{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n\n")
        lines.append("---\n\n")

        # 章节计数器
        ch1 = 0
        ch2 = 0
        ch3 = 0
        for para_idx, para in enumerate(self.paragraphs):
            style = para.style.name if para.style else 'Normal'
            text = para.text.strip()

            # 检查是否有资源
            if para_idx in figure_idx:
                for fig in figure_idx[para_idx]:
                    resource_type = 'figure_object' if fig['file'].endswith('.object.json') else 'figure'
                    lines.append(f"<!-- RESOURCE: type={resource_type}, id={fig['id']}, file={fig['file']} -->\n\n")

            if para_idx in table_idx:
                for tbl in table_idx[para_idx]:
                    lines.append(f"<!-- RESOURCE: type=table, id={tbl['id']}, file={tbl['file']} -->\n\n")

            if para_idx in equation_idx:
                for eq in sorted(equation_idx[para_idx], key=lambda item: item.get('order', 0)):
                    resource_type = 'equation_object' if eq.get('format') == 'ole' else 'equation'
                    lines.append(f"<!-- RESOURCE: type={resource_type}, id={eq['id']}, file={eq['file']} -->\n\n")

            # 处理标题
            if style == 'Heading 1' and text:
                ch1 += 1
                ch2 = 0
                ch3 = 0
                title = self._normalize_title(text, ch1, ch2, ch3, 1)
                lines.append(f"# {title}\n\n")

            elif style == 'Heading 2' and text:
                ch2 += 1
                ch3 = 0
                title = self._normalize_title(text, ch1, ch2, ch3, 2)
                lines.append(f"## {title}\n\n")

            elif style == 'Heading 3' and text:
                ch3 += 1
                title = self._normalize_title(text, ch1, ch2, ch3, 3)
                lines.append(f"### {title}\n\n")

            elif style == 'Caption':
                pass  # 跳过题注

            elif text:
                # 检查是否有行内公式
                if para_idx in inline_eq_by_para:
                    # 有行内公式，需要遍历段落 XML 结构，在公式位置插入占位符
                    para_text = self._build_para_with_inline_eq(para, inline_eq_by_para[para_idx])
                    lines.append(f"{para_text}\n\n")
                else:
                    split_lines = self._split_text_lines(para.text)
                    if len(split_lines) >= 2:
                        heading_info = self._infer_inline_heading(para_idx, split_lines[0])
                        if heading_info:
                            level, heading_text = heading_info
                            lines.append(f"{'#' * level} {heading_text}\n\n")
                            for extra_line in split_lines[1:]:
                                lines.append(f"{extra_line}\n\n")
                            continue

                    heading_info = self._infer_inline_heading(para_idx, text)
                    if heading_info:
                        level, heading_text = heading_info
                        lines.append(f"{'#' * level} {heading_text}\n\n")
                    else:
                        lines.append(f"{para.text}\n\n")

        md_content = ''.join(lines)
        md_path = os.path.join(self.dirs['root'], 'thesis_content.md')

        with open(md_path, 'w', encoding='utf-8') as f:
            f.write(md_content)

        self.logger.info(f"生成 Markdown: {md_path}")
        self.logger.info(f"  独立公式：{len(equations)} 个")
        self.logger.info(f"  行内公式：{len(inline_equations)} 个")
        return md_path
    
    def _build_para_with_inline_eq(self, para, inline_eqs: List[Dict]) -> str:
        """构建包含行内公式占位符的段落文本"""
        text_parts = []
        eqs = iter(sorted(inline_eqs, key=lambda item: item.get('order', 0)))
        
        for child in para._p:
            tag = child.tag.split('}')[-1] if '}' in child.tag else child.tag
            
            if tag == 'oMath':
                eq = next(eqs, None)
                if eq is not None:
                    if eq.get('format') == 'ole':
                        text_parts.append(f"<!-- INLINE_EQ_OBJ: {eq['file']} -->")
                    else:
                        text_parts.append(f"<!-- INLINE_EQ: {eq['file']} -->")
                continue
            if tag == 'oMathPara':
                for _ in child.findall('.//' + qn('m:oMath')):
                    eq = next(eqs, None)
                    if eq is None:
                        continue
                    if eq.get('format') == 'ole':
                        text_parts.append(f"<!-- INLINE_EQ_OBJ: {eq['file']} -->")
                    else:
                        text_parts.append(f"<!-- INLINE_EQ: {eq['file']} -->")
                continue
            if tag == 'r':
                for run_child in child:
                    run_tag = run_child.tag.split('}')[-1] if '}' in run_child.tag else run_child.tag
                    if run_tag == 't' and run_child.text:
                        text_parts.append(run_child.text)
                    elif run_tag == 'object':
                        eq = next(eqs, None)
                        if eq is None:
                            continue
                        text_parts.append(f"<!-- INLINE_EQ_OBJ: {eq['file']} -->")
                continue
            elif tag == 'ins' or tag == 'del':
                t = child.find('.//' + qn('w:t'))
                if t is not None and t.text:
                    text_parts.append(t.text)
        
        return ''.join(text_parts)
    
    def _is_special_heading(self, text: str) -> bool:
        """判断是否是特殊标题"""
        special = {'摘要', 'abstract', '目录', 'contents', '主要符号表', 
                   '参考文献', '致谢', '致  谢', '附录', '攻读'}
        text_lower = text.lower()
        for s in special:
            if s in text_lower:
                return True
        return False


# ═══════════════════════════════════════════════════════════
# 模块 8: 元数据生成
# ═══════════════════════════════════════════════════════════

class MetadataGenerator:
    """元数据 JSON 生成器"""
    
    def __init__(self, structure: StructureAnalyzer, dirs: Dict[str, str], 
                 source_file: str, logger: Logger):
        self.structure = structure
        self.dirs = dirs
        self.source_file = source_file
        self.logger = logger
        
    def generate(self, figures: List[Dict], tables: List[Dict],
                 equations: List[Dict], structure_info: Dict,
                 inline_equations: List[Dict] = None) -> str:
        """生成元数据 JSON"""
        if inline_equations is None:
            inline_equations = []
            
        metadata = {
            'meta': {
                'source_file': os.path.basename(self.source_file),
                'extract_date': datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
                'total_paragraphs': structure_info['total_paragraphs'],
                'total_tables': structure_info['total_tables'],
            },
            'sections': structure_info['sections'],
            'section_breaks': structure_info['section_breaks'],
            'style_mapping': structure_info['style_mapping'],
            'resources': {
                'figures': figures,
                'tables': tables,
                'equations': equations,
                'inline_equations': inline_equations,
            },
            'statistics': {
                'total_figures': len(figures),
                'total_tables': len(tables),
                'total_equations': len(equations),
                'total_inline_equations': len(inline_equations),
            }
        }

        json_path = os.path.join(self.dirs['root'], 'thesis_structure.json')

        with open(json_path, 'w', encoding='utf-8') as f:
            json.dump(metadata, f, ensure_ascii=False, indent=2)

        self.logger.info(f"生成元数据：{json_path}")
        return json_path


# ═══════════════════════════════════════════════════════════
# 主程序
# ═══════════════════════════════════════════════════════════

class ThesisExtractor:
    """论文提取器主类"""
    
    def __init__(self, source_file: str, output_dir: str):
        self.source_file = source_file
        self.output_dir = output_dir
        
        # 创建输出目录
        self.dirs = ensure_dirs(output_dir)
        
        # 初始化日志
        self.logger = Logger(os.path.join(output_dir, 'extraction_log.md'))
        
        # 加载文档
        self.logger.info(f"加载文档：{source_file}")
        self.doc = Document(source_file)
        
    def run(self):
        """执行提取流程"""
        self.logger.info("=" * 50)
        self.logger.info("开始论文提取")
        self.logger.info("=" * 50)
        
        # 1. 结构分析
        self.logger.info("步骤 1: 分析文档结构")
        structure = StructureAnalyzer(self.doc, self.logger)
        structure_info = structure.analyze()
        
        # 2. 提取图片（自动生成题注）
        self.logger.info("步骤 2: 提取图片")
        figure_extractor = FigureExtractor(self.doc, self.dirs, self.logger)
        figures = figure_extractor.extract_all(structure)
        
        # 3. 提取表格（自动生成题注）
        self.logger.info("步骤 3: 提取表格")
        table_extractor = TableExtractor(self.doc, self.dirs, self.logger)
        tables = table_extractor.extract_all(structure)
        
        # 4. 提取公式（独立公式 + 行内公式）
        self.logger.info("步骤 4: 提取公式")
        equation_extractor = EquationExtractor(self.doc, self.dirs, self.logger)
        equations, inline_equations = equation_extractor.extract_all(structure)

        # 5. 生成 Markdown（资源已含题注）
        self.logger.info("步骤 5: 生成 Markdown")
        md_generator = MarkdownGenerator(structure, self.dirs, self.logger)
        md_path = md_generator.generate(figures, tables, equations, inline_equations)

        # 6. 生成元数据
        self.logger.info("步骤 6: 生成元数据")
        meta_generator = MetadataGenerator(structure, self.dirs,
                                           self.source_file, self.logger)
        json_path = meta_generator.generate(figures, tables, equations, structure_info, inline_equations)
        
        # 7. 保存日志
        self.logger.info("步骤 7: 保存日志")
        self.logger.save()
        
        # 完成
        self.logger.info("=" * 50)
        self.logger.info("提取完成!")
        self.logger.info(f"输出目录：{self.output_dir}")
        self.logger.info(f"  - Markdown: {md_path}")
        self.logger.info(f"  - 元数据：{json_path}")
        self.logger.info(f"  - 图片：{len(figures)} 个")
        self.logger.info(f"  - 表格：{len(tables)} 个")
        self.logger.info(f"  - 公式：{len(equations)} 个")
        self.logger.info("=" * 50)
        
        return {
            'output_dir': self.output_dir,
            'markdown': md_path,
            'metadata': json_path,
            'figures': len(figures),
            'tables': len(tables),
            'equations': len(equations),
        }


def main():
    """主函数"""
    # 解析命令行参数
    parser = argparse.ArgumentParser(
        description='论文提取工具 - 将 Word 文档解构为 Markdown + assets + 元数据'
    )
    parser.add_argument(
        '--input', '-i',
        required=True,
        help='输入的 Word 文档路径（.docx 文件）'
    )
    parser.add_argument(
        '--output', '-o',
        required=True,
        help='输出目录路径'
    )
    parser.add_argument(
        '--force',
        action='store_true',
        help='若输出目录已存在则覆盖'
    )

    args = parser.parse_args()

    # 验证输入文件
    if not os.path.isfile(args.input):
        print(f"错误：输入文件不存在 - {args.input}")
        return 1

    if os.path.exists(args.output):
        if not args.force:
            print(f"错误：输出目录已存在，请先删除或添加 --force - {args.output}")
            return 1
        import shutil
        shutil.rmtree(args.output)

    # 执行提取
    extractor = ThesisExtractor(args.input, args.output)
    result = extractor.run()

    print("\n" + "=" * 50)
    print("提取完成!")
    print(f"输出目录：{result['output_dir']}")
    print(f"  - Markdown: {result['markdown']}")
    print(f"  - 元数据：{result['metadata']}")
    print(f"  - 图片：{result['figures']} 个")
    print(f"  - 表格：{result['tables']} 个")
    print(f"  - 公式：{result['equations']} 个")
    print("=" * 50)
    
    return 0


if __name__ == '__main__':
    exit(main())
