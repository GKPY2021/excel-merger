#!/usr/bin/env python3
"""
商品部货盘数据整理工具 - 支持嵌入图片
"""
import pandas as pd
import os
import zipfile
import xml.etree.ElementTree as ET
import io
import warnings
warnings.filterwarnings('ignore')

SOURCE_DIR = '/Users/zz/Documents/商品部货盘表数据清晰/'
OUTPUT_FILE = '/Users/zz/Documents/AI coding/opencode/test/商品部货盘数据整理/合并结果_图片.xlsx'

def get_images_from_xlsx(filepath):
    """从xlsx提取图片，返回 {行号: [(图片数据, embed_id)]}"""
    images_by_row = {}
    
    try:
        with zipfile.ZipFile(filepath, 'r') as z:
            # 读取drawing XML
            try:
                drawing_xml = z.read('xl/drawings/drawing1.xml')
            except:
                return images_by_row
            
            # 解析XML
            root = ET.fromstring(drawing_xml)
            ns = {'a': 'http://schemas.openxmlformats.org/drawingml/2006/main',
                  'xdr': 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing'}
            
            # 获取embed_id到文件名的映射
            embed_to_file = {}
            try:
                rels_xml = z.read('xl/drawings/_rels/drawing1.xml.rels')
                rels_root = ET.fromstring(rels_xml)
                for rel in rels_root.findall('.//{http://schemas.openxmlformats.org/package/2006/relationships}Relationship'):
                    rid = rel.get('Id')
                    target = rel.get('Target')
                    if target and 'media/' in target:
                        # 处理 ../media/ -> xl/media/
                        file_path = target.replace('../', 'xl/')
                        embed_to_file[rid] = file_path
            except:
                pass
            
            # 查找oneCellAnchor
            for anchor in root.findall('.//xdr:oneCellAnchor', ns):
                from_elem = anchor.find('xdr:from', ns)
                if from_elem is not None:
                    row_elem = from_elem.find('xdr:row', ns)
                    col_elem = from_elem.find('xdr:col', ns)
                    
                    if row_elem is not None and row_elem.text:
                        row_idx = int(row_elem.text) + 1
                        
                        # 查找blip
                        blip = anchor.find('.//a:blip', ns)
                        if blip is not None:
                            embed = blip.get('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed')
                            if embed and embed in embed_to_file:
                                try:
                                    img_data = z.read(embed_to_file[embed])
                                    if row_idx not in images_by_row:
                                        images_by_row[row_idx] = []
                                    images_by_row[row_idx].append(img_data)
                                except:
                                    pass
    except Exception as e:
        print(f'    提取图片错误: {e}')
    
    return images_by_row

def get_val(row, idx):
    try:
        v = row.iloc[idx]
        return '' if pd.isna(v) else str(v).strip()
    except:
        return ''

def get_col_value(row, col_name):
    try:
        if col_name in row.index:
            v = row[col_name]
            return '' if pd.isna(v) else str(v).strip()
        return ''
    except:
        return ''

def process_lanbodian(f):
    print('  兰博登格式...')
    df = pd.read_excel(f, sheet_name='夏季款', header=None)
    result, item = [], {}
    header = False
    for _, row in df.iterrows():
        c0, c1, c2 = get_val(row,0), get_val(row,1), get_val(row,2)
        if not header and ('序号' in c0 or '货号' in c1):
            header = True
        if not header:
            continue
        if c0.isdigit() and len(c0) <= 2:
            if item.get('款号'):
                result.append(item)
            item = {}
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
    
    data = []
    for r in result:
        data.append({
            '供应商名称': '兰博登',
            '款号': r.get('款号', ''),
            '尺码': r.get('尺码', ''),
            '颜色': r.get('颜色', ''),
            '成分': r.get('成分', ''),
            '单价': r.get('单价', ''),
            '网盘链接': '',
            '图片': None,
            '来源文件': os.path.basename(f)
        })
    return data

def process_add(f):
    print('  ADD格式...')
    df = pd.read_excel(f, header=2)
    data = []
    for _, row in df.iterrows():
        val = get_val(row, 1)
        if val:
            data.append({
                '供应商名称': 'ADD',
                '款号': val,
                '尺码': get_val(row, 2),
                '颜色': '',
                '成分': '',
                '单价': get_val(row, 3),
                '网盘链接': '',
                '图片': None,
                '来源文件': os.path.basename(f)
            })
    return data

def process_taxiao(f):
    print('  她晓格式...')
    
    # 提取图片
    print('    提取图片中...')
    images_by_row = get_images_from_xlsx(f)
    print(f'    发现 {len(images_by_row)} 行有图片')
    
    # 读取数据
    df = pd.read_excel(f, header=1)
    data = []
    
    for idx, (_, row) in enumerate(df.iterrows()):
        val = get_col_value(row, '款号')
        if not val:
            continue
        
        data_row = {
            '供应商名称': '她晓女装',
            '款号': val,
            '尺码': get_col_value(row, '码数/号型'),
            '颜色': get_col_value(row, '颜色'),
            '成分': get_col_value(row, '面料成分'),
            '单价': get_col_value(row, '价格'),
            '网盘链接': get_col_value(row, '图片网盘链接'),
            '图片': None,
            '来源文件': os.path.basename(f)
        }
        
        # 数据从第3行开始
        excel_row = idx + 3
        if excel_row in images_by_row:
            data_row['图片'] = images_by_row[excel_row]
            print(f'    款号 {val}: {len(images_by_row[excel_row])} 张图片')
        
        data.append(data_row)
    
    return data

def process_dibulang(f):
    print('  迪布狼格式...')
    df = pd.read_excel(f)
    data = []
    for _, row in df.iterrows():
        val = get_val(row, 1)
        if val:
            data.append({
                '供应商名称': '迪布狼',
                '款号': val,
                '尺码': '',
                '颜色': '',
                '成分': '',
                '单价': '',
                '网盘链接': get_val(row, 5),
                '图片': None,
                '来源文件': os.path.basename(f)
            })
    return data

def process_etdong(f):
    print('  ET潮动格式...')
    df = pd.read_excel(f, sheet_name='衬衫', header=None)
    data = []
    
    for idx in range(len(df)):
        row = df.iloc[idx]
        c0 = get_val(row, 0)
        
        if c0 and c0 not in ['款号', 'nan', ''] and '百度网盘' not in c0 and 'http' not in c0:
            style_no = c0.replace('（加棉款号W965）', '').strip()
            data.append({
                '供应商名称': 'ET潮动原品',
                '款号': style_no,
                '尺码': get_val(row, 3),
                '颜色': get_val(row, 2),
                '成分': get_val(row, 4),
                '单价': get_val(row, 5),
                '网盘链接': '',
                '图片': None,
                '来源文件': os.path.basename(f)
            })
    
    print(f'  提取: {len(data)} 条')
    return data

def save_with_images(data_list, output_file):
    """保存数据并嵌入图片"""
    from openpyxl import Workbook
    from openpyxl.drawing.image import Image
    from PIL import Image as PILImage
    
    wb = Workbook()
    ws = wb.active
    ws.title = '数据'
    
    # 表头
    headers = ['供应商名称', '款号', '尺码', '颜色', '成分', '单价', '网盘链接', '来源文件']
    for col, header in enumerate(headers, 1):
        ws.cell(row=1, column=col, value=header)
    
    # 图片放在I列
    ws.cell(row=1, column=9, value='图片')
    
    # 写入数据
    for row_idx, item in enumerate(data_list, 2):
        for col_idx, header in enumerate(headers, 1):
            ws.cell(row=row_idx, column=col_idx, value=item.get(header, ''))
        
        # 嵌入图片
        images = item.get('图片')
        if images:
            for i, img_data in enumerate(images[:2]):
                try:
                    pil_img = PILImage.open(io.BytesIO(img_data))
                    pil_img.thumbnail((120, 120))
                    
                    temp_path = f'/tmp/temp_img_{row_idx}_{i}.png'
                    pil_img.save(temp_path, 'PNG')
                    
                    excel_img = Image(temp_path)
                    excel_img.width = 80
                    excel_img.height = 80
                    
                    # I列 + 偏移
                    cell_ref = f'I{row_idx + i}'
                    ws.add_image(excel_img, cell_ref)
                except Exception as e:
                    pass
    
    wb.save(output_file)
    print(f'\n已保存: {output_file}')

def main():
    print('=' * 70)
    print('商品部货盘数据整理工具（支持嵌入图片）')
    print('=' * 70)

    all_data = []
    files = [f for f in os.listdir(SOURCE_DIR) 
             if f.endswith(('.xlsx', '.xls')) 
             and '菜菜' not in f.lower() 
             and '合并结果' not in f
             and '~$' not in f]

    for f in sorted(files):
        fp = os.path.join(SOURCE_DIR, f)
        print(f'\n处理: {f}')
        try:
            if '兰博登' in f:
                all_data.extend(process_lanbodian(fp))
            elif 'ADD' in f:
                all_data.extend(process_add(fp))
            elif '她晓' in f:
                all_data.extend(process_taxiao(fp))
            elif '迪布狼' in f:
                all_data.extend(process_dibulang(fp))
            elif 'ET潮动' in f:
                all_data.extend(process_etdong(fp))
            else:
                print('  未知格式，跳过')
        except Exception as e:
            print(f'  错误: {e}')
            import traceback
            traceback.print_exc()

    print(f'\n' + '=' * 70)
    print(f'总数据量: {len(all_data)} 行')

    if all_data:
        # 去重
        seen = set()
        unique_data = []
        for item in all_data:
            key = (item['供应商名称'], item['款号'])
            if key not in seen:
                seen.add(key)
                unique_data.append(item)
        
        print(f'去重后: {len(unique_data)} 行')
        
        # 保存
        print('\n正在保存带图片的Excel...')
        save_with_images(unique_data, OUTPUT_FILE)
        
        print('\n按供应商统计:')
        stats = {}
        for item in unique_data:
            s = item['供应商名称']
            stats[s] = stats.get(s, 0) + 1
        for k, v in sorted(stats.items()):
            has_img = sum(1 for i in unique_data if i['供应商名称'] == k and i.get('图片'))
            print(f'  {k}: {v} 行 ({has_img} 行有图片)')
    else:
        print('未处理任何数据')

    print('=' * 70)

if __name__ == '__main__':
    main()
