#!/usr/bin/env python3
"""
商品部货盘数据整理工具 - 智能识别版
自动识别文件格式，无需硬编码供应商名称
"""
import os
import sys
import io
import re
import json
import argparse
import warnings
from abc import ABC, abstractmethod
from pathlib import Path
from typing import Dict, List, Optional, Any, Tuple
from dataclasses import dataclass
from enum import Enum
from datetime import datetime

import pandas as pd
import zipfile
import xml.etree.ElementTree as ET
from openpyxl import Workbook
from openpyxl.drawing.image import Image as ExcelImage
from PIL import Image as PILImage

warnings.filterwarnings('ignore')


class Config:
    """配置管理"""
    
    DEFAULT_SOURCE_DIR = '/Users/zz/Documents/商品部货盘表数据清晰/'
    DEFAULT_OUTPUT_DIR = '/Users/zz/Documents/AI coding/opencode/test/商品部货盘数据整理/'
    
    # 目标输出字段
    OUTPUT_FIELDS = ['供应商名称', '款号', '尺码', '颜色', '成分', '单价', '网盘链接', '来源文件']
    
    def __init__(self, source_dir: str = None, output_dir: str = None):
        self.source_dir = Path(source_dir or self.DEFAULT_SOURCE_DIR)
        self.output_dir = Path(output_dir or self.DEFAULT_OUTPUT_DIR)
    
    def get_output_path(self, prefix: str = '合并结果') -> Path:
        timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
        return self.output_dir / f'{prefix}_{timestamp}.xlsx'


class FileType(Enum):
    """文件类型枚举"""
    XLSX_NORMAL = 'xlsx_normal'      # 普通xlsx
    XLSX_SHARED_STRING = 'xlsx_shared_string'  # 使用共享字符串的xlsx
    XLS = 'xls'                     # 旧版xls
    UNKNOWN = 'unknown'


@dataclass
class FileInfo:
    """文件信息"""
    path: str
    name: str
    file_type: FileType
    sheet_names: List[str]
    has_images: bool
    sample_data: List[Dict]
    
    def to_dict(self) -> Dict:
        return {
            'path': self.path,
            'name': self.name,
            'type': self.file_type.value,
            'sheets': self.sheet_names,
            'has_images': self.has_images,
            'sample': self.sample_data[:3]
        }


class FileAnalyzer:
    """文件分析器 - 自动识别文件格式"""
    
    # 已知字段映射（模糊匹配用）
    FIELD_PATTERNS = {
        '款号': ['款号', '货号', '编号', 'SKU', '商品编号', '货号#'],
        '尺码': ['尺码', '码数', '号型', '码数/号型'],
        '颜色': ['颜色', '色号', '色彩'],
        '成分': ['成分', '面料', '面料成分', '材质', '面料/成分'],
        '单价': ['单价', '价格', '成本', '出厂价', '酷威单价', '成本价'],
        '网盘链接': ['网盘链接', '链接', '宝贝链接'],
        '供应商': ['供应商', '档口', '店铺', '商户']
    }
    
    @classmethod
    def analyze(cls, filepath: str) -> FileInfo:
        """分析文件，返回文件信息"""
        name = os.path.basename(filepath)
        ext = os.path.splitext(filepath)[1].lower()
        
        # 判断文件类型
        if ext == '.xls':
            file_type = FileType.XLS
        else:
            # xlsx需要进一步判断
            try:
                with zipfile.ZipFile(filepath, 'r') as z:
                    has_shared_string = 'xl/sharedStrings.xml' in z.namelist()
                    has_drawings = any('drawing' in f for f in z.namelist())
                    
                if has_shared_string:
                    file_type = FileType.XLSX_SHARED_STRING
                else:
                    file_type = FileType.XLSX_NORMAL
            except:
                file_type = FileType.UNKNOWN
        
        # 获取工作表列表
        sheet_names = cls._get_sheet_names(filepath, file_type)
        
        # 检查是否有图片
        has_images = cls._check_images(filepath, file_type)
        
        # 采样数据
        sample_data = cls._sample_data(filepath, file_type, sheet_names)
        
        return FileInfo(
            path=filepath,
            name=name,
            file_type=file_type,
            sheet_names=sheet_names,
            has_images=has_images,
            sample_data=sample_data
        )
    
    @classmethod
    def _get_sheet_names(cls, filepath: str, file_type: FileType) -> List[str]:
        """获取工作表列表"""
        try:
            if file_type == FileType.XLS:
                xl = pd.ExcelFile(filepath)
                return xl.sheet_names
            else:
                with zipfile.ZipFile(filepath, 'r') as z:
                    wb_xml = z.read('xl/workbook.xml')
                    root = ET.fromstring(wb_xml)
                    sheets = []
                    for sheet in root.findall('.//{http://schemas.openxmlformats.org/spreadsheetml/2006/main}sheet'):
                        sheets.append(sheet.get('name'))
                    return sheets if sheets else ['Sheet1']
        except:
            return ['Sheet1']
    
    @classmethod
    def _check_images(cls, filepath: str, file_type: FileType) -> bool:
        """检查是否有图片"""
        if file_type == FileType.XLS:
            return False
        try:
            with zipfile.ZipFile(filepath, 'r') as z:
                return any('media/' in f for f in z.namelist())
        except:
            return False
    
    @classmethod
    def _sample_data(cls, filepath: str, file_type: FileType, sheet_names: List[str]) -> List[Dict]:
        """采样数据，分析字段"""
        samples = []
        
        for sheet in sheet_names[:2]:  # 只分析前2个Sheet
            try:
                if file_type == FileType.XLS:
                    df = pd.read_excel(filepath, sheet_name=sheet, nrows=10)
                elif file_type == FileType.XLSX_SHARED_STRING:
                    df = cls._read_shared_string_xlsx(filepath, sheet)
                else:
                    df = pd.read_excel(filepath, sheet_name=sheet, nrows=10)
                
                # 分析字段
                fields = {}
                for col in df.columns:
                    col_name = str(col).strip()
                    matched_field = cls._match_field(col_name)
                    if matched_field:
                        fields[col_name] = matched_field
                
                # 采样几行数据
                for idx, row in df.head(5).iterrows():
                    row_data = {'_row_idx': int(idx)}
                    for col in df.columns:
                        val = row[col]
                        if pd.notna(val) and str(val).strip():
                            row_data[str(col)] = str(val).strip()[:50]
                    if any(k not in ['_row_idx'] for k in row_data.keys()):
                        samples.append({
                            'sheet': sheet,
                            'fields': fields,
                            'sample': row_data
                        })
                        break
                        
            except Exception as e:
                continue
        
        return samples
    
    @classmethod
    def _match_field(cls, col_name: str) -> Optional[str]:
        """模糊匹配字段"""
        col_lower = col_name.lower()
        for field, patterns in cls.FIELD_PATTERNS.items():
            for pattern in patterns:
                if pattern.lower() in col_lower:
                    return field
        return None
    
    @classmethod
    def _read_shared_string_xlsx(cls, filepath: str, sheet_name: str) -> pd.DataFrame:
        """读取使用共享字符串的xlsx"""
        with zipfile.ZipFile(filepath, 'r') as z:
            # 读取共享字符串
            shared_strings = []
            try:
                sst_xml = z.read('xl/sharedStrings.xml')
                sst_root = ET.fromstring(sst_xml)
                for si in sst_root.findall('.//{http://schemas.openxmlformats.org/spreadsheetml/2006/main}si'):
                    t = si.find('.//{http://schemas.openxmlformats.org/spreadsheetml/2006/main}t')
                    if t is not None:
                        shared_strings.append(t.text or '')
            except:
                shared_strings = []
            
            # 读取sheet数据
            sheet_xml = z.read(f'xl/worksheets/sheet1.xml')
            root = ET.fromstring(sheet_xml)
            
            # 查找表头
            header_row = None
            for row in root.findall('.//{http://schemas.openxmlformats.org/spreadsheetml/2006/main}row'):
                row_num = int(row.get('r'))
                cells = row.findall('.//{http://schemas.openxmlformats.org/spreadsheetml/2006/main}c')
                
                # 检查是否是表头
                for c in cells:
                    v = c.find('.//{http://schemas.openxmlformats.org/spreadsheetml/2006/main}v')
                    if v is not None and v.text:
                        idx = int(v.text)
                        if idx < len(shared_strings):
                            val = shared_strings[idx]
                            if '款号' in val or '价格' in val:
                                header_row = row_num
                                break
                if header_row:
                    break
            
            if header_row is None:
                header_row = 5  # 默认第5行是表头
            
            # 读取数据
            data = []
            for row in root.findall('.//{http://schemas.openxmlformats.org/spreadsheetml/2006/main}row'):
                row_num = int(row.get('r'))
                if row_num <= header_row:
                    continue
                
                row_data = {}
                for c in row.findall('.//{http://schemas.openxmlformats.org/spreadsheetml/2006/main}c'):
                    cell_ref = c.get('r')
                    col_letter = ''.join([x for x in cell_ref if x.isalpha()])
                    col_idx = cls._col_to_index(col_letter)
                    
                    v = c.find('.//{http://schemas.openxmlformats.org/spreadsheetml/2006/main}v')
                    val = ''
                    if v is not None and v.text:
                        try:
                            idx = int(v.text)
                            if idx < len(shared_strings):
                                val = shared_strings[idx]
                        except:
                            val = v.text
                    
                    row_data[col_idx] = val
                
                if any(v for v in row_data.values()):
                    data.append(row_data)
            
            # 转换为DataFrame
            if data:
                max_col = max(d.keys()) if d else 0
                cols = list(range(max_col + 1))
                df = pd.DataFrame(data, columns=cols)
                df.columns = [f'列{i}' for i in cols]
                return df
            
            return pd.DataFrame()
    
    @staticmethod
    def _col_to_index(col: str) -> int:
        """A=1, B=2, ..."""
        result = 0
        for c in col:
            result = result * 26 + (ord(c) - ord('A') + 1)
        return result


class DataExtractor:
    """数据提取器 - 从文件提取标准格式数据"""
    
    def __init__(self, config: Config):
        self.config = config
    
    def extract(self, file_info: FileInfo) -> List[Dict]:
        """从文件提取数据"""
        if file_info.file_type == FileType.XLS:
            return self._extract_xls(file_info)
        elif file_info.file_type == FileType.XLSX_SHARED_STRING:
            return self._extract_xlsx_shared(file_info)
        else:
            return self._extract_xlsx_normal(file_info)
    
    def _extract_xls(self, file_info: FileInfo) -> List[Dict]:
        """提取xls文件"""
        result = []
        supplier_name = self._guess_supplier_name(file_info.name)

        for sheet in file_info.sheet_names:
            try:
                df = pd.read_excel(file_info.path, sheet_name=sheet, header=None)

                # 检测是否是兰博登格式（多行堆叠）
                if self._is_lanboding_format(df):
                    result.extend(self._extract_lanboding_format(df, file_info.name, supplier_name))
                    continue

                # 检测是否是ET潮动格式
                if self._is_etdong_format(df):
                    result.extend(self._extract_etdong_format(df, file_info.name, supplier_name))
                    continue

                # 普通格式
                field_map = self._detect_field_map(df)
                for _, row in df.iterrows():
                    style_no = self._get_field_value(row, field_map, ['款号', '货号'])
                    if not style_no:
                        continue

                    result.append({
                        '供应商名称': supplier_name,
                        '款号': style_no,
                        '尺码': self._get_field_value(row, field_map, ['尺码', '码数']),
                        '颜色': self._get_field_value(row, field_map, ['颜色']),
                        '成分': self._get_field_value(row, field_map, ['成分', '面料']),
                        '单价': self._get_field_value(row, field_map, ['单价', '价格']),
                        '网盘链接': self._get_field_value(row, field_map, ['网盘链接']),
                        '来源文件': file_info.name
                    })
            except:
                continue
        return result

    def _is_lanboding_format(self, df: pd.DataFrame) -> bool:
        """检测是否是兰博登格式（多行堆叠）"""
        if df.empty:
            return False
        # 检查前几行是否有"货号"、"类目"等字段
        for i in range(min(15, len(df))):
            row_vals = [str(v).strip() if pd.notna(v) else '' for v in df.iloc[i].values]
            if len(row_vals) > 2:
                if row_vals[1] == '货号' or row_vals[1] == '类目':
                    return True
        return False

    def _is_etdong_format(self, df: pd.DataFrame) -> bool:
        """检测是否是ET潮动格式"""
        if df.empty:
            return False
        # 检查是否有"款号"和"品名"列，且有空行分隔
        for i in range(min(10, len(df))):
            row_str = ' '.join([str(v) for v in df.iloc[i].values if pd.notna(v)])
            if '款号' in row_str and '品名' in row_str and '颜色' in row_str and '出厂价' in row_str:
                return True
        return False

    def _extract_lanboding_format(self, df: pd.DataFrame, filename: str, supplier_name: str) -> List[Dict]:
        """提取兰博登格式（多行堆叠）"""
        result = []
        products = {}
        current_code = None

        for i, row in df.iterrows():
            row_values = [str(v).strip() if pd.notna(v) else '' for v in row.values]

            # 确保有足够的列
            if len(row_values) < 3:
                continue

            first_col = row_values[0]
            second_col = row_values[1]
            third_col = row_values[2]

            # 检测是否是货号行（第一列是数字，第二列是"货号"）
            if second_col == '货号' and third_col:
                current_code = third_col
                products[current_code] = {
                    '货号': current_code,
                    '类目': '',
                    '颜色': '',
                    '尺码': '',
                    '价格': '',
                    '成分': '',
                    '链接': '',
                    '备注': ''
                }
            # 检测其他属性行
            elif current_code and current_code in products:
                if second_col == '类目':
                    products[current_code]['类目'] = third_col
                elif second_col == '颜色':
                    products[current_code]['颜色'] = third_col
                elif second_col == '尺码':
                    products[current_code]['尺码'] = third_col
                elif second_col == '价格':
                    products[current_code]['价格'] = third_col
                elif second_col == '成分':
                    products[current_code]['成分'] = third_col
                elif second_col == '链接':
                    products[current_code]['链接'] = third_col
                elif second_col == '备注':
                    products[current_code]['备注'] = third_col

        for code, data in products.items():
            result.append({
                '供应商名称': supplier_name,
                '款号': data['货号'],
                '尺码': data['尺码'],
                '颜色': data['颜色'],
                '成分': data['成分'],
                '单价': data['价格'],
                '网盘链接': data['链接'],
                '来源文件': filename
            })

        return result

    def _extract_etdong_format(self, df: pd.DataFrame, filename: str, supplier_name: str) -> List[Dict]:
        """提取ET潮动格式"""
        result = []
        products = {}
        current_code = None

        for i, row in df.iterrows():
            row_values = [str(v).strip() if pd.notna(v) else '' for v in row.values]

            # 检测是否是主数据行（款号、品名）
            if len(row_values) > 5 and row_values[0] == '款号':
                continue

            if len(row_values) > 0 and row_values[0] and row_values[0] not in ['NaN', '']:
                # 检查是否是款号（不是表头）
                first_val = row_values[0]
                if first_val != '款号' and not first_val.startswith('#'):
                    current_code = first_val
                    products[current_code] = {
                        '款号': current_code,
                        '品名': row_values[1] if len(row_values) > 1 else '',
                        '颜色': row_values[2] if len(row_values) > 2 else '',
                        '尺码': row_values[3] if len(row_values) > 3 else '',
                        '成分': row_values[4] if len(row_values) > 4 else '',
                        '单价': row_values[5] if len(row_values) > 5 else '',
                    }

        for code, data in products.items():
            result.append({
                '供应商名称': supplier_name,
                '款号': data['款号'],
                '尺码': data['尺码'],
                '颜色': data['颜色'],
                '成分': data['成分'],
                '单价': data['单价'],
                '网盘链接': '',
                '来源文件': filename
            })

        return result
    
    def _extract_xlsx_normal(self, file_info: FileInfo) -> List[Dict]:
        """提取普通xlsx文件"""
        return self._extract_xls(file_info)  # pandas可以处理
    
    def _extract_xlsx_shared(self, file_info: FileInfo) -> List[Dict]:
        """提取使用共享字符串的xlsx"""
        result = []
        
        with zipfile.ZipFile(file_info.path, 'r') as z:
            # 读取共享字符串
            shared_strings = []
            try:
                sst_xml = z.read('xl/sharedStrings.xml')
                sst_root = ET.fromstring(sst_xml)
                for si in sst_root.findall('.//{http://schemas.openxmlformats.org/spreadsheetml/2006/main}si'):
                    t = si.find('.//{http://schemas.openxmlformats.org/spreadsheetml/2006/main}t')
                    if t is not None:
                        shared_strings.append(t.text or '')
            except:
                shared_strings = []
            
            # 读取每个sheet
            sheet_files = [f for f in z.namelist() if f.startswith('xl/worksheets/sheet') and f.endswith('.xml')]
            
            for sheet_file in sorted(sheet_files):
                sheet_xml = z.read(sheet_file)
                root = ET.fromstring(sheet_xml)
                
                # 找表头
                header_map = {}
                header_row = None
                
                for row in root.findall('.//{http://schemas.openxmlformats.org/spreadsheetml/2006/main}row'):
                    row_num = int(row.get('r'))
                    cells = row.findall('.//{http://schemas.openxmlformats.org/spreadsheetml/2006/main}c')
                    
                    row_fields = {}
                    for c in cells:
                        v = c.find('.//{http://schemas.openxmlformats.org/spreadsheetml/2006/main}v')
                        if v is not None and v.text:
                            try:
                                idx = int(v.text)
                                if idx < len(shared_strings):
                                    val = shared_strings[idx]
                                    matched = FileAnalyzer._match_field(val)
                                    if matched:
                                        col_letter = c.get('r')[:-len(str(row_num))]
                                        col_idx = FileAnalyzer._col_to_index(col_letter)
                                        row_fields[col_idx] = matched
                            except:
                                continue
                    
                    if len(row_fields) >= 2:
                        header_map = row_fields
                        header_row = row_num
                        break
                
                # 提取数据
                for row in root.findall('.//{http://schemas.openxmlformats.org/spreadsheetml/2006/main}row'):
                    row_num = int(row.get('r'))
                    if row_num <= header_row:
                        continue
                    
                    row_data = {}
                    for c in row.findall('.//{http://schemas.openxmlformats.org/spreadsheetml/2006/main}c'):
                        col_letter = c.get('r')[:-len(str(row_num))]
                        col_idx = FileAnalyzer._col_to_index(col_letter)
                        
                        v = c.find('.//{http://schemas.openxmlformats.org/spreadsheetml/2006/main}v')
                        val = ''
                        if v is not None and v.text:
                            try:
                                idx = int(v.text)
                                if idx < len(shared_strings):
                                    val = shared_strings[idx]
                            except:
                                val = v.text
                        
                        if val:
                            row_data[col_idx] = val
                    
                    # 提取款号
                    style_no = ''
                    for col_idx, field in header_map.items():
                        if field == '款号' and col_idx in row_data:
                            style_no = row_data[col_idx]
                            break
                    
                    if not style_no:
                        continue
                    
                    result.append({
                        '供应商名称': self._guess_supplier_name(file_info.name),
                        '款号': style_no,
                        '尺码': self._extract_field(row_data, header_map, '尺码'),
                        '颜色': self._extract_field(row_data, header_map, '颜色'),
                        '成分': self._extract_field(row_data, header_map, '成分'),
                        '单价': self._extract_field(row_data, header_map, '单价'),
                        '网盘链接': self._extract_field(row_data, header_map, '网盘链接'),
                        '来源文件': f"{file_info.name}[{sheet_file.split('.')[-2].replace('xl/worksheets/', '')}]"
                    })
        
        return result
    
    def _detect_field_map(self, df: pd.DataFrame) -> Dict:
        """检测字段映射"""
        field_map = {}
        for i, col in enumerate(df.columns):
            matched = FileAnalyzer._match_field(str(col))
            if matched:
                field_map[i] = matched
        return field_map
    
    def _get_field_value(self, row, field_map: Dict, candidates: List[str]) -> str:
        """获取字段值"""
        for cand in candidates:
            for idx, field in field_map.items():
                if field == cand:
                    val = row.iloc[idx]
                    if pd.notna(val):
                        return str(val).strip()
        return ''
    
    def _extract_field(self, row_data: Dict, header_map: Dict, field_name: str) -> str:
        """提取字段值"""
        for col_idx, field in header_map.items():
            if field == field_name and col_idx in row_data:
                return row_data[col_idx]
        return ''
    
    def _guess_supplier_name(self, filename: str) -> str:
        """猜测供应商名称"""
        # 去掉扩展名和特殊字符
        name = os.path.splitext(filename)[0]
        name = re.sub(r'[—\-–_]', ' ', name)
        # 取前几个有意义的词
        parts = name.split()
        if parts:
            return parts[0]
        return filename


class ImageExtractor:
    """图片提取器"""
    
    @classmethod
    def extract(cls, filepath: str) -> Dict[int, List[bytes]]:
        """提取图片，返回 {行号: [图片数据]}"""
        images_by_row = {}
        
        try:
            with zipfile.ZipFile(filepath, 'r') as z:
                # 读取embed映射
                embed_map = {}
                try:
                    rels_xml = z.read('xl/drawings/_rels/drawing1.xml.rels')
                    rels_root = ET.fromstring(rels_xml)
                    for rel in rels_root.findall('.//{http://schemas.openxmlformats.org/package/2006/relationships}Relationship'):
                        rid = rel.get('Id')
                        target = rel.get('Target')
                        if target and 'media/' in target:
                            embed_map[rid] = target.replace('../', 'xl/')
                except:
                    pass
                
                # 查找图片
                for anchor in z.namelist():
                    if 'drawing' in anchor and anchor.endswith('.xml'):
                        try:
                            drawing_xml = z.read(anchor)
                            root = ET.fromstring(drawing_xml)
                            
                            ns = {
                                'xdr': 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing',
                                'a': 'http://schemas.openxmlformats.org/drawingml/2006/main'
                            }
                            
                            for elem in root.iter():
                                if 'Anchor' in elem.tag:
                                    from_elem = elem.find('xdr:from', ns)
                                    if from_elem is not None:
                                        row_elem = from_elem.find('xdr:row', ns)
                                        if row_elem is not None and row_elem.text:
                                            row_idx = int(row_elem.text) + 1
                                            
                                            blip = elem.find('.//a:blip', ns)
                                            if blip is not None:
                                                embed = blip.get('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed')
                                                if embed and embed in embed_map:
                                                    try:
                                                        img_data = z.read(embed_map[embed])
                                                        if row_idx not in images_by_row:
                                                            images_by_row[row_idx] = []
                                                        images_by_row[row_idx].append(img_data)
                                                    except:
                                                        pass
                        except:
                            continue
        except:
            pass
        
        return images_by_row


class DataMerger:
    """数据合并器"""
    
    def __init__(self, config: Config):
        self.config = config
        self.data: List[Dict] = []
        self.extractor = DataExtractor(config)
    
    def add_file(self, filepath: str) -> 'DataMerger':
        """添加文件，自动识别格式"""
        print(f"\n处理: {os.path.basename(filepath)}")
        
        # 分析文件
        file_info = FileAnalyzer.analyze(filepath)
        print(f"  类型: {file_info.file_type.value}")
        print(f"  工作表: {file_info.sheet_names}")
        
        # 提取数据
        data = self.extractor.extract(file_info)
        print(f"  提取: {len(data)} 条")
        
        self.data.extend(data)
        return self
    
    def deduplicate(self) -> 'DataMerger':
        """去重"""
        seen = set()
        unique = []
        for item in self.data:
            key = (item.get('供应商名称', ''), item.get('款号', ''))
            if key not in seen:
                seen.add(key)
                unique.append(item)
        self.data = unique
        return self
    
    def save(self, filepath: str = None) -> Path:
        """保存结果"""
        if not self.data:
            print("没有数据")
            return None
        
        path = filepath or self.config.get_output_path()
        
        df = pd.DataFrame(self.data)
        df = df[self.config.OUTPUT_FIELDS]
        
        for col in df.columns:
            df[col] = df[col].astype(str).str.strip().str.replace('nan', '')
        
        df.to_excel(path, index=False)
        return path
    
    def print_stats(self):
        """打印统计"""
        stats = {}
        for item in self.data:
            supplier = item.get('供应商名称', '未知')
            stats[supplier] = stats.get(supplier, 0) + 1
        
        print("\n按供应商统计:")
        for k, v in sorted(stats.items()):
            print(f"  {k}: {v} 条")


def main():
    parser = argparse.ArgumentParser(description='商品部货盘数据整理 - 智能识别版')
    parser.add_argument('-s', '--source', help='源目录')
    parser.add_argument('-o', '--output', help='输出目录')
    args = parser.parse_args()
    
    config = Config(args.source, args.output)
    
    print("=" * 60)
    print("商品部货盘数据整理工具 - 智能识别版")
    print("=" * 60)
    print(f"源目录: {config.source_dir}")
    
    merger = DataMerger(config)
    
    # 扫描目录
    files = [f for f in os.listdir(config.source_dir)
             if f.endswith(('.xlsx', '.xls'))
             and '合并结果' not in f
             and '~$' not in f]
    
    print(f"找到 {len(files)} 个文件\n")
    
    for filename in sorted(files):
        filepath = os.path.join(config.source_dir, filename)
        merger.add_file(filepath)
    
    # 去重并保存
    merger.deduplicate()
    path = merger.save()
    
    merger.print_stats()
    
    print(f"\n输出: {path}")
    print("=" * 60)


if __name__ == '__main__':
    main()
