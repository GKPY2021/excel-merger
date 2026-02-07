#!/usr/bin/env python3
"""
商品部货盘数据整理工具 - 优化版
支持多供应商、多Sheet，自动提取图片嵌入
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
from typing import Dict, List, Optional, Any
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
    
    def __init__(self, source_dir: str = None, output_dir: str = None, 
                 config_file: str = None):
        self.source_dir = Path(source_dir or self.DEFAULT_SOURCE_DIR)
        self.output_dir = Path(output_dir or self.DEFAULT_OUTPUT_DIR)
        self.supplier_map = self._load_supplier_map()
    
    def _load_supplier_map(self) -> Dict[str, Dict]:
        """加载供应商配置"""
        return {
            '兰博登': {
                'patterns': ['兰博登'],
                'handler': 'lanbodian',
                'sheet': '夏季款'
            },
            '她晓女装': {
                'patterns': ['她晓'],
                'handler': 'taxiao',
                'columns': {
                    '款号': '款号',
                    '尺码': '码数/号型',
                    '颜色': '颜色',
                    '成分': '面料成分',
                    '单价': '价格',
                    '网盘链接': '图片网盘链接'
                }
            },
            'ADD': {
                'patterns': ['ADD'],
                'handler': 'simple',
                'header_row': 2,
                'columns': {1: '款号', 2: '尺码', 3: '单价'}
            },
            '迪布狼': {
                'patterns': ['迪布狼'],
                'handler': 'simple',
                'header_row': 0,
                'columns': {1: '款号', 5: '网盘链接'}
            },
            'ET潮动': {
                'patterns': ['ET潮动'],
                'handler': 'etdong',
                'sheet': '衬衫'
            },
            '广州菜菜牛仔': {
                'patterns': ['广州菜菜牛仔'],
                'handler': 'caicai_xlsx'
            },
            '菜菜牛仔': {
                'patterns': ['菜菜牛仔'],
                'handler': 'tengxun',
                'doc_url': 'https://docs.qq.com/sheet/DZkpUUHpTQUpjV3RN'
            }
        }
    
    def find_supplier(self, filename: str) -> Optional[str]:
        """根据文件名匹配供应商"""
        for name, config in self.supplier_map.items():
            for pattern in config['patterns']:
                if pattern in filename:
                    return name
        return None
    
    def get_output_path(self, prefix: str = '合并结果') -> Path:
        """获取输出文件路径"""
        timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
        return self.output_dir / f'{prefix}_{timestamp}.xlsx'
    
    def get_simple_output(self, prefix: str = '合并结果') -> Path:
        """获取简单版输出路径"""
        return self.output_dir / f'{prefix}.xlsx'


class ImageExtractor:
    """图片提取器 - 从xlsx中提取嵌入图片"""
    
    @classmethod
    def extract(cls, filepath: str) -> Dict[int, List[bytes]]:
        """从xlsx提取图片，返回 {行号: [图片数据列表]}"""
        images_by_row = {}
        
        try:
            with zipfile.ZipFile(filepath, 'r') as z:
                # 获取embed映射
                embed_map = cls._get_embed_map(z)
                
                # 查找并提取图片
                images_by_row = cls._extract_from_drawing(z, embed_map)
                
        except Exception as e:
            print(f'    图片提取失败: {e}')
        
        return images_by_row
    
    @classmethod
    def _get_embed_map(cls, z: zipfile.ZipFile) -> Dict[str, str]:
        """获取embed_id到文件路径的映射"""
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
        return embed_map
    
    @classmethod
    def _extract_from_drawing(cls, z: zipfile.ZipFile, embed_map: Dict) -> Dict[int, List[bytes]]:
        """从drawing XML提取图片位置和数据"""
        images_by_row = {}
        
        try:
            drawing_xml = z.read('xl/drawings/drawing1.xml')
            root = ET.fromstring(drawing_xml)
            
            # 注册命名空间
            ns = {
                'xdr': 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing',
                'a': 'http://schemas.openxmlformats.org/drawingml/2006/main'
            }
            
            # 查找oneCellAnchor
            for anchor in root.findall('.//xdr:oneCellAnchor', namespaces=ns):
                from_elem = anchor.find('xdr:from', namespaces=ns)
                if from_elem is None:
                    continue
                
                row_elem = from_elem.find('xdr:row', namespaces=ns)
                if row_elem is None or not row_elem.text:
                    continue
                
                row_idx = int(row_elem.text) + 1  # 0-based转1-based
                
                # 查找blip
                blip = anchor.find('.//a:blip', namespaces=ns)
                if blip is None:
                    continue
                
                embed = blip.get('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed')
                if embed not in embed_map:
                    continue
                
                try:
                    img_data = z.read(embed_map[embed])
                    if row_idx not in images_by_row:
                        images_by_row[row_idx] = []
                    images_by_row[row_idx].append(img_data)
                except:
                    continue
                    
        except FileNotFoundError:
            pass
        
        return images_by_row


class BaseHandler(ABC):
    """处理器基类"""
    
    def __init__(self, config: Config, filepath: str):
        self.config = config
        self.filepath = filepath
        self.filename = os.path.basename(filepath)
        self.data: List[Dict] = []
    
    @abstractmethod
    def process(self) -> List[Dict]:
        """处理文件，返回数据列表"""
        pass
    
    def extract_images(self) -> Dict[int, List[bytes]]:
        """提取图片"""
        if self.filename.endswith('.xlsx'):
            return ImageExtractor.extract(self.filepath)
        return {}
    
    def deduplicate(self) -> List[Dict]:
        """去重"""
        seen = set()
        unique = []
        for item in self.data:
            key = (item.get('供应商名称', ''), item.get('款号', ''))
            if key not in seen:
                seen.add(key)
                unique.append(item)
        return unique


class LanbodianHandler(BaseHandler):
    """兰博登格式处理器 - 每款式占多行"""
    
    def process(self) -> List[Dict]:
        print(f'  兰博登格式...')
        
        df = pd.read_excel(self.filepath, sheet_name='夏季款', header=None)
        result, item = [], {}
        header_found = False
        
        for _, row in df.iterrows():
            c0, c1, c2 = self._get_vals(row, 0, 1, 2)
            
            if not header_found and ('序号' in c0 or '货号' in c1):
                header_found = True
            if not header_found:
                continue
            
            if c0.isdigit() and len(c0) <= 2:
                if item.get('款号'):
                    result.append(item)
                item = {'供应商名称': '兰博登'}
            
            if '货号' in c1:
                item['款号'] = c2
            elif c1 == '颜色':
                item['颜色'] = c2
            elif c1 == '尺码':
                item['尺码'] = c2
            elif c1 == '成分':
                item['成分'] = c2
            elif c1 in ['价格', '单价']:
                item['单价'] = c2
        
        if item.get('款号'):
            result.append(item)
        
        for r in result:
            self.data.append({
                **r,
                '网盘链接': '',
                '图片': None,
                '来源文件': self.filename
            })
        
        return self.data
    
    def _get_vals(self, row, *cols):
        return [str(row[c]).strip() if pd.notna(row[c]) else '' for c in cols]


class SimpleHandler(BaseHandler):
    """简单格式处理器 - 直接提取"""
    
    def __init__(self, config: Config, filepath: str, supplier_name: str,
                 header_row: int = 0, columns: Dict = None):
        super().__init__(config, filepath)
        self.supplier_name = supplier_name
        self.header_row = header_row
        self.columns = columns or {}
    
    def process(self) -> List[Dict]:
        print(f'  {self.supplier_name}格式...')
        
        try:
            df = pd.read_excel(self.filepath, header=self.header_row)
        except Exception as e:
            print(f'    读取失败: {e}')
            print(f'    请尝试用WPS/Excel另存为新文件')
            return []
        
        for _, row in df.iterrows():
            style_no = str(row.iloc[self.columns.get('款号', 1)]).strip() \
                if pd.notna(row.iloc[self.columns.get('款号', 1)]) else ''
            
            if not style_no:
                continue
            
            item = {
                '供应商名称': self.supplier_name,
                '款号': style_no,
                '尺码': '',
                '颜色': '',
                '成分': '',
                '单价': '',
                '网盘链接': '',
                '图片': None,
                '来源文件': self.filename
            }
            
            # 填充可选字段
            if '尺码' in self.columns:
                val = row.iloc[self.columns['尺码']]
                item['尺码'] = str(val).strip() if pd.notna(val) else ''
            
            if '单价' in self.columns:
                val = row.iloc[self.columns['单价']]
                item['单价'] = str(val).strip() if pd.notna(val) else ''
            
            if '网盘链接' in self.columns:
                val = row.iloc[self.columns['网盘链接']]
                item['网盘链接'] = str(val).strip() if pd.notna(val) else ''
            
            self.data.append(item)
        
        print(f'    提取: {len(self.data)} 条')
        return self.data


class TaxiaoHandler(BaseHandler):
    """她晓女装处理器 - 支持图片嵌入"""
    
    def __init__(self, config: Config, filepath: str):
        super().__init__(config, filepath)
        self.header_row = 1
    
    def process(self) -> List[Dict]:
        print(f'  她晓格式...')
        
        # 提取图片
        print('    提取图片中...')
        images_by_row = self.extract_images()
        print(f'    发现 {len(images_by_row)} 行有图片')
        
        # 读取数据
        df = pd.read_excel(self.filepath, header=self.header_row)
        col_map = {
            '款号': '款号',
            '尺码': '码数/号型',
            '颜色': '颜色',
            '成分': '面料成分',
            '单价': '价格',
            '网盘链接': '图片网盘链接'
        }
        
        for idx, (_, row) in enumerate(df.iterrows()):
            style_no = str(row[col_map['款号']]).strip() \
                if pd.notna(row[col_map['款号']]) else ''
            
            if not style_no:
                continue
            
            excel_row = idx + 3  # 数据从第3行开始
            
            item = {
                '供应商名称': '她晓女装',
                '款号': style_no,
                '尺码': str(row[col_map['尺码']]).strip() if pd.notna(row[col_map['尺码']]) else '',
                '颜色': str(row[col_map['颜色']]).strip() if pd.notna(row[col_map['颜色']]) else '',
                '成分': str(row[col_map['成分']]).strip() if pd.notna(row[col_map['成分']]) else '',
                '单价': str(row[col_map['单价']]).strip() if pd.notna(row[col_map['单价']]) else '',
                '网盘链接': str(row[col_map['网盘链接']]).strip() if pd.notna(row[col_map['网盘链接']]) else '',
                '图片': images_by_row.get(excel_row),
                '来源文件': self.filename
            }
            
            if item['图片']:
                print(f'    款号 {style_no}: {len(item["图片"])} 张图片')
            
            self.data.append(item)
        
        return self.data


class ETDongHandler(BaseHandler):
    """ET潮动处理器"""
    
    def process(self) -> List[Dict]:
        print(f'  ET潮动格式...')
        
        df = pd.read_excel(self.filepath, sheet_name='衬衫', header=None)
        
        for _, row in df.iterrows():
            c0 = str(row[0]).strip() if pd.notna(row[0]) else ''
            
            if not c0 or c0 in ['款号', 'nan', '']:
                continue
            if '百度网盘' in c0 or 'http' in c0:
                continue
            
            style_no = re.sub(r'（加棉款号W\d+）', '', c0).strip()
            
            self.data.append({
                '供应商名称': 'ET潮动原品',
                '款号': style_no,
                '尺码': str(row[3]).strip() if pd.notna(row[3]) else '',
                '颜色': str(row[2]).strip() if pd.notna(row[2]) else '',
                '成分': str(row[4]).strip() if pd.notna(row[4]) else '',
                '单价': str(row[5]).strip() if pd.notna(row[5]) else '',
                '网盘链接': '',
                '图片': None,
                '来源文件': self.filename
            })
        
        print(f'  提取: {len(self.data)} 条')
        return self.data


class TengxunHandler(BaseHandler):
    """腾讯文档处理器"""
    
    def process(self) -> List[Dict]:
        print(f'  腾讯文档...')
        
        if not os.path.exists(self.filepath):
            print(f'    文件不存在，请先导出腾讯文档')
            print(f'    链接: {self.config.supplier_map["菜菜牛仔"]["doc_url"]}')
            return []
        
        return SimpleHandler(
            self.config, self.filepath,
            supplier_name='菜菜牛仔',
            header_row=0,
            columns={0: '款号'}
        ).process()


class CaicaiXlsxHandler(BaseHandler):
    """广州菜菜牛仔处理器 - 直接解析xlsx XML结构"""
    
    def process(self) -> List[Dict]:
        print(f'  广州菜菜牛仔格式（多Sheet）...')
        
        if not os.path.exists(self.filepath):
            print(f'    文件不存在')
            return []
        
        try:
            with zipfile.ZipFile(self.filepath, 'r') as z:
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
                    print(f'    无法读取共享字符串')
                    return []
                
                print(f'    共享字符串: {len(shared_strings)}')
                
                # 处理每个Sheet
                sheet_count = 0
                total_items = 0
                
                for i in range(1, 8):
                    sheet_xml = f'xl/worksheets/sheet{i}.xml'
                    try:
                        data = z.read(sheet_xml)
                        root = ET.fromstring(data)
                        
                        # 查找表头行
                        header_row = None
                        for row in root.findall('.//{http://schemas.openxmlformats.org/spreadsheetml/2006/main}row'):
                            row_num = row.get('r')
                            cells = row.findall('.//{http://schemas.openxmlformats.org/spreadsheetml/2006/main}c')
                            
                            # 检查是否为表头
                            cell_vals = []
                            for c in cells:
                                v = c.find('.//{http://schemas.openxmlformats.org/spreadsheetml/2006/main}v')
                                if v is not None and v.text:
                                    idx = int(v.text)
                                    if idx < len(shared_strings):
                                        cell_vals.append(shared_strings[idx])
                            
                            if '款号' in cell_vals or '价格' in cell_vals:
                                header_row = int(row_num)
                                break
                        
                        if header_row is None:
                            continue
                        
                        print(f'    Sheet{i}: 表头行={header_row}')
                        sheet_count += 1
                        
                        # 读取数据行
                        for row in root.findall('.//{http://schemas.openxmlformats.org/spreadsheetml/2006/main}row'):
                            row_num = int(row.get('r'))
                            if row_num <= header_row:
                                continue
                            
                            cells = row.findall('.//{http://schemas.openxmlformats.org/spreadsheetml/2006/main}c')
                            if not cells:
                                continue
                            
                            # 提取单元格值
                            row_vals = {}
                            for c in cells:
                                cell_ref = c.get('r')
                                col_letter = ''.join([c for c in cell_ref if c.isalpha()])
                                col_idx = self._col_to_index(col_letter)
                                
                                v = c.find('.//{http://schemas.openxmlformats.org/spreadsheetml/2006/main}v')
                                val = ''
                                if v is not None and v.text:
                                    try:
                                        idx = int(v.text)
                                        if idx < len(shared_strings):
                                            val = shared_strings[idx]
                                    except:
                                        val = v.text
                                
                                row_vals[col_idx] = val
                            
                            # 提取款号和价格
                            # B=品类, C=版型, D=裤长, E=价格, F=款号, G=面料, I=颜色, K=码数, L=弹力
                            style_no = row_vals.get(6, '')  # F列是款号
                            price = row_vals.get(5, '')  # E列是价格
                            
                            if style_no and style_no not in ['款号', 'nan', '']:
                                self.data.append({
                                    '供应商名称': '广州菜菜牛仔',
                                    '款号': style_no,
                                    '尺码': row_vals.get(11, ''),  # K列是码数
                                    '颜色': row_vals.get(9, ''),  # I列是颜色
                                    '成分': row_vals.get(7, ''),  # G列是面料成分
                                    '单价': price.replace('元', '').strip() if price else '',
                                    '网盘链接': '',
                                    '图片': None,
                                    '来源文件': f'{self.filename}[Sheet{i}]'
                                })
                                total_items += 1
                        
                    except Exception as e:
                        print(f'    Sheet{i}: 错误 {e}')
                
                print(f'    处理了 {sheet_count} 个Sheet，提取 {total_items} 条数据')
                
        except Exception as e:
            print(f'    读取文件错误: {e}')
        
        return self.data
    
    def _col_to_index(self, col: str) -> int:
        """将列字母转换为数字索引"""
        result = 0
        for c in col:
            result = result * 26 + (ord(c) - ord('A') + 1)
        return result


class DataMerger:
    """数据合并器"""
    
    HEADERS = ['供应商名称', '款号', '尺码', '颜色', '成分', '单价', '网盘链接', '来源文件', '图片']
    
    def __init__(self, config: Config):
        self.config = config
        self.data: List[Dict] = []
    
    def add_handler(self, handler: BaseHandler) -> 'DataMerger':
        """添加处理器"""
        self.data.extend(handler.process())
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
    
    def to_dataframe(self) -> pd.DataFrame:
        """转换为DataFrame"""
        df = pd.DataFrame(self.data)
        df = df[self.HEADERS[:-1]]  # 排除图片列
        
        for col in df.columns:
            df[col] = df[col].astype(str).str.strip().str.replace('nan', '')
        
        return df
    
    def save_simple(self, filepath: str = None) -> Path:
        """保存简单版Excel"""
        path = filepath or self.config.get_simple_output()
        df = self.to_dataframe()
        df.to_excel(path, index=False)
        return path
    
    def save_with_images(self, filepath: str = None) -> Path:
        """保存带图片版Excel"""
        path = Path(filepath or self.config.get_output_path('合并结果_图片'))
        
        wb = Workbook()
        ws = wb.active
        ws.title = '数据'
        
        # 写入表头
        headers = self.HEADERS[:-1] + ['图片']
        for col, header in enumerate(headers, 1):
            ws.cell(row=1, column=col, value=header)
        
        # 写入数据并嵌入图片
        for row_idx, item in enumerate(self.data, 2):
            # 写入字段
            for col_idx, header in enumerate(self.HEADERS[:-1], 1):
                ws.cell(row=row_idx, column=col_idx, value=item.get(header, ''))
            
            # 嵌入图片
            images = item.get('图片')
            if images:
                for i, img_data in enumerate(images[:2]):
                    try:
                        pil_img = PILImage.open(io.BytesIO(img_data))
                        pil_img.thumbnail((120, 120))
                        
                        temp_path = f'/tmp/merger_img_{row_idx}_{i}.png'
                        pil_img.save(temp_path, 'PNG')
                        
                        excel_img = ExcelImage(temp_path)
                        excel_img.width = 80
                        excel_img.height = 80
                        
                        ws.add_image(excel_img, f'I{row_idx + i}')
                    except:
                        pass
        
        wb.save(path)
        return path
    
    def print_stats(self):
        """打印统计信息"""
        stats = {}
        for item in self.data:
            supplier = item.get('供应商名称', '未知')
            stats[supplier] = stats.get(supplier, 0) + 1
        
        print('\n按供应商统计:')
        for supplier, count in sorted(stats.items()):
            has_img = sum(1 for i in self.data 
                         if i.get('供应商名称') == supplier and i.get('图片'))
            print(f'  {supplier}: {count} 行 ({has_img} 行有图片)')


def create_handler(config: Config, filepath: str, supplier: str) -> BaseHandler:
    """根据供应商创建对应的处理器"""
    
    handlers = {
        '兰博登': LanbodianHandler,
        '她晓女装': TaxiaoHandler,
        'ADD': lambda c, f: SimpleHandler(c, f, 'ADD', header_row=2, 
                                          columns={1: '款号', 2: '尺码', 3: '单价'}),
        '迪布狼': lambda c, f: SimpleHandler(c, f, '迪布狼', header_row=0,
                                          columns={1: '款号', 5: '网盘链接'}),
        'ET潮动': ETDongHandler,
        '广州菜菜牛仔': CaicaiXlsxHandler,
        '菜菜牛仔': TengxunHandler
    }
    
    handler_class = handlers.get(supplier)
    if handler_class:
        return handler_class(config, filepath)
    
    # 默认简单处理器
    return SimpleHandler(config, filepath, supplier, header_row=0)


def main():
    parser = argparse.ArgumentParser(description='商品部货盘数据整理工具')
    parser.add_argument('-s', '--source', help='源目录路径')
    parser.add_argument('-o', '--output', help='输出目录路径')
    parser.add_argument('--no-images', action='store_true', 
                       help='不嵌入图片')
    parser.add_argument('--stats-only', action='store_true',
                       help='仅显示统计信息')
    args = parser.parse_args()
    
    config = Config(args.source, args.output)
    
    print('=' * 70)
    print('商品部货盘数据整理工具 - 优化版')
    print('=' * 70)
    print(f'源目录: {config.source_dir}')
    print(f'输出目录: {config.output_dir}')
    
    merger = DataMerger(config)
    
    # 扫描文件
    files = [f for f in os.listdir(config.source_dir)
             if f.endswith(('.xlsx', '.xls'))
             and '合并结果' not in f
             and '~$' not in f]
    
    print(f'\n找到 {len(files)} 个文件')
    
    for filename in sorted(files):
        filepath = os.path.join(config.source_dir, filename)
        supplier = config.find_supplier(filename)
        
        if supplier:
            print(f'\n处理: {filename} [{supplier}]')
            handler = create_handler(config, filepath, supplier)
            merger.add_handler(handler)
        else:
            print(f'\n跳过未知格式: {filename}')
    
    # 去重
    merger.deduplicate()
    
    if not args.stats_only:
        # 保存
        if args.no_images:
            path = merger.save_simple()
            print(f'\n已保存(简单版): {path}')
        else:
            path = merger.save_with_images()
            print(f'\n已保存(带图片): {path}')
    
    # 统计
    merger.print_stats()
    
    print('=' * 70)


if __name__ == '__main__':
    main()
