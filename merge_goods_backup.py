#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
商品部货盘数据整理工具
- 支持多Sheet处理
- 自动识别格式
- 统一提取字段
"""

import pandas as pd
import os
import re
from rapidfuzz import fuzz
import warnings
warnings.filterwarnings('ignore')

SOURCE_DIR = '/Users/zz/Documents/商品部货盘表数据清晰/'
OUTPUT_DIR = '/Users/zz/Documents/AI coding/opencode/test/商品部货盘数据整理/'
OUTPUT_FILE = os.path.join(OUTPUT_DIR, '合并结果.xlsx')

FIELD_MAPPING = {
    '供应商名称': ['供应商', '档口', '店铺', '商户'],
    '款号': ['款号', '货号', '供应商款号', '供应商开单款号', '商品编号', 'SKU'],
    '尺码': ['尺码', '码数', '码数/号型', '号型'],
    '成分': ['成分', '面料成分', '面料'],
    '单价': ['价格', '单价', '成本价', '酷威单价', '出厂价'],
    '网盘链接': ['网盘链接', '链接', '宝贝链接']
}

THRESHOLD = 80


def match_field_name(header_value):
    if pd.isna(header_value):
        return None
    header = str(header_value).strip()
    for standard_field, aliases in FIELD_MAPPING.items():
        for alias in aliases:
            if fuzz.ratio(header, alias) >= THRESHOLD:
                return standard_field
    return None


def is_simple_format(df):
    if df.empty:
        return False
    cols = [str(c).strip() for c in df.columns]
    matched = sum(1 for col in cols if match_field_name(col))
    return matched >= 2


def is_lanbodian_format(df):
    if df.empty:
        return False
    for idx in range(min(20, len(df))):
        row = df.iloc[idx]
        col0 = str(row[0]).strip() if pd.notna(row[0]) else ''
        col1 = str(row[1]).strip() if pd.notna(row[1]) else ''
        if col0.isdigit() and len(col0) <= 2:
            return True
        if '货号' in col1:
            return True
    return False


def is_etdong_format(df):
    if df.empty:
        return False
    for idx in range(min(30, len(df))):
        row = df.iloc[idx]
        col0 = str(row[0]).strip() if pd.notna(row[0]) else ''
        if col0 and not col0.startswith('nan') and col0 not in ['款号', 'nan']:
            if not col0.isdigit():
                return True
    return False


def get_cell_value(row, col_idx):
    try:
        val = row.iloc[col_idx]
        if pd.isna(val):
            return ''
        return str(val).strip()
    except:
        return ''


def extract_from_simple_format(df, supplier_name, source_file, sheet_name=''):
    if df.empty:
        return []

    cols = [str(c).strip() for c in df.columns]
    field_map = {}
    matched_count = {}

    for i, col in enumerate(cols):
        matched = match_field_name(col)
        if matched:
            if matched not in matched_count:
                matched_count[matched] = 0
            matched_count[matched] += 1
            field_map[i] = (matched, matched_count[matched])

    if not field_map:
        return []

    result = []
    for idx in range(len(df)):
        row = df.iloc[idx]
        style_no = size = component = price = panlink = ''

        for i, (col_idx, (field_name, count)) in field_map.items():
            val = get_cell_value(row, col_idx)
            if not val:
                continue
            if field_name == '款号' and not style_no:
                style_no = val
            elif field_name == '尺码' and not size:
                size = val
            elif field_name == '成分' and not component:
                component = val
            elif field_name == '单价' and not price:
                price = val
            elif field_name == '网盘链接' and not panlink:
                panlink = val

        if style_no:
            suffix = f'[{sheet_name}]' if sheet_name else ''
            result.append({
                '供应商名称': supplier_name,
                '款号': style_no,
                '尺码': size,
                '成分': component,
                '单价': price,
                '网盘链接': panlink,
                '来源文件': f'{source_file}{suffix}'
            })

    return result


def extract_from_lanbodian_format(df, supplier_name, source_file, sheet_name=''):
    if df.empty:
        return []

    result = []
    current_item = {}
    items_buffer = []
    header_found = False
    found_panlink = ''

    for idx in range(len(df)):
        row = df.iloc[idx]
        col0 = str(row[0]).strip() if pd.notna(row[0]) else ''
        col1 = str(row[1]).strip() if pd.notna(row[1]) else ''
        col2 = str(row[2]).strip() if pd.notna(row[2]) else ''

        if '百度网盘' in col0 and not found_panlink:
            pan_match = re.search(r'链接[:：]?\s*(https?://pan\.baidu\.com/s/\S+)', col0)
            code_match = re.search(r'提取码[:：]?\s*([a-zA-Z0-9]+)', col0)
            if pan_match:
                found_panlink = f"{pan_match.group(1)} 提取码:{code_match.group(1) if code_match else ''}"

        if not header_found:
            if '序号' in col0 or '货号' in col1 or '商品属性' in col1:
                header_found = True
            continue

        if col0.isdigit() and len(col0) <= 2 and col0 not in ['序号']:
            if current_item and current_item.get('款号'):
                items_buffer.append(current_item)
            current_item = {'网盘链接': found_panlink}

        if '货号' in col1 and col2:
            current_item['款号'] = col2
        elif col1 == '尺码' and col2:
            current_item['尺码'] = col2
        elif col1 == '成分' and col2:
            current_item['成分'] = col2
        elif col1 in ['价格', '单价'] and col2:
            current_item['单价'] = col2
        elif col1 == '链接' and col2:
            current_item['网盘链接'] = col2

    if current_item and current_item.get('款号'):
        items_buffer.append(current_item)

    suffix = f'[{sheet_name}]' if sheet_name else ''
    for item in items_buffer:
        result.append({
            '供应商名称': supplier_name,
            '款号': item.get('款号', ''),
            '尺码': item.get('尺码', ''),
            '成分': item.get('成分', ''),
            '单价': item.get('单价', ''),
            '网盘链接': item.get('网盘链接', ''),
            '来源文件': f'{source_file}{suffix}'
        })

    return result


def extract_from_etdong_format(df, supplier_name, source_file, sheet_name=''):
    if df.empty:
        return []

    result = []
    current_item = {}
    header_row = -1
    found_panlink = ''

    for idx in range(len(df)):
        row = df.iloc[idx]
        col0 = str(row[0]).strip() if pd.notna(row[0]) else ''
        col1 = str(row[1]).strip() if pd.notna(row[1]) else ''
        col2 = str(row[2]).strip() if pd.notna(row[2]) else ''

        if '百度网盘' in col0 and not found_panlink:
            pan_match = re.search(r'链接[:：]?\s*(https?://pan\.baidu\.com/s/\S+)', col0)
            code_match = re.search(r'提取码[:：]?\s*([a-zA-Z0-9]+)', col0)
            if pan_match:
                found_panlink = f"{pan_match.group(1)} 提取码:{code_match.group(1) if code_match else ''}"

        if header_row == -1 and '款号' in col0:
            header_row = idx
            continue

        if header_row == -1:
            continue

        if col0 and not col0.startswith('nan') and col0 not in ['款号', 'nan', '']:
            if not col0.isdigit():
                if current_item and current_item.get('款号'):
                    result.append(current_item)
                current_item = {
                    '款号': col0,
                    '网盘链接': found_panlink
                }

        if '成分' in col1 and col2 and '成分' not in current_item:
            current_item['成分'] = col2
        elif col1 in ['出厂价', '价格', '单价'] and col2 and '单价' not in current_item:
            current_item['单价'] = col2
        elif col1 == '尺码' and col2 and '尺码' not in current_item:
            current_item['尺码'] = col2

    if current_item and current_item.get('款号'):
        result.append(current_item)

    suffix = f'[{sheet_name}]' if sheet_name else ''
    for item in result:
        result.append({
            '供应商名称': supplier_name,
            '款号': item.get('款号', ''),
            '尺码': item.get('尺码', ''),
            '成分': item.get('成分', ''),
            '单价': item.get('单价', ''),
            '网盘链接': item.get('网盘链接', ''),
            '来源文件': f'{source_file}{suffix}'
        })

    return result


def process_file(filepath, supplier_name=None):
    filename = os.path.basename(filepath)
    print(f'\n处理文件: {filename}')

    try:
        xl = pd.ExcelFile(filepath)
        sheets = xl.sheet_names
        print(f'  工作表: {sheets}')
    except Exception as e:
        print(f'  打开文件错误: {e}')
        return []

    all_data = []

    for sheet_name in sheets:
        try:
            df = pd.read_excel(filepath, sheet_name=sheet_name, header=None)
            print(f'\n  工作表 [{sheet_name}]: {df.shape[0]}行 x {df.shape[1]}列')

            if df.empty:
                print(f'    空表，跳过')
                continue

            if is_simple_format(df):
                print(f'    简单格式...')
                data = extract_from_simple_format(df, supplier_name, filename, sheet_name)
                print(f'    提取: {len(data)} 行')
                all_data.extend(data)

            elif is_lanbodian_format(df):
                print(f'    兰博登格式...')
                data = extract_from_lanbodian_format(df, supplier_name, filename, sheet_name)
                print(f'    提取: {len(data)} 行')
                if data:
                    print(f'    示例: {data[0]}')
                all_data.extend(data)

            elif is_etdong_format(df):
                print(f'    ET潮动格式...')
                data = extract_from_etdong_format(df, supplier_name, filename, sheet_name)
                print(f'    提取: {len(data)} 行')
                if data:
                    print(f'    示例: {data[0]}')
                all_data.extend(data)

            else:
                print(f'    格式未知，尝试简单提取...')
                data = extract_from_simple_format(df, supplier_name, filename, sheet_name)
                print(f'    提取: {len(data)} 行')
                all_data.extend(data)

        except Exception as e:
            print(f'    处理错误: {e}')
            continue

    print(f'\n  文件总计: {len(all_data)} 行')
    return all_data


def process_tengxun_doc(filepath):
    filename = os.path.basename(filepath)
    print(f'\n处理文件: {filename} (腾讯文档)')

    if not os.path.exists(filepath):
        print(f'  ⚠️ 文件不存在')
        print(f'  请手动导出腾讯文档:')
        print(f'  1. 打开 https://docs.qq.com/sheet/DZkpUUHpTQUpjV3RN')
        print(f'  2. 登录后点击「导出」→「导出为Excel」')
        print(f'  3. 保存为「菜菜牛仔.xlsx」到源目录')
        print(f'  4. 重新运行脚本')
        return []

    return process_file(filepath, '菜菜牛仔')


def main():
    print('=' * 70)
    print('商品部货盘数据整理工具')
    print('=' * 70)
    print(f'源目录: {SOURCE_DIR}')
    print(f'输出文件: {OUTPUT_FILE}')
    print('=' * 70)

    all_data = []

    files = [f for f in os.listdir(SOURCE_DIR)
             if f.endswith(('.xlsx', '.xls'))]

    supplier_map = {
        'ADD.xlsx': 'ADD',
        '她晓女装供应链.xlsx': '她晓女装',
        '迪布狼.xlsx': '迪布狼',
        '菜菜牛仔.xlsx': '菜菜牛仔',
    }

    for filename in sorted(files):
        filepath = os.path.join(SOURCE_DIR, filename)

        if filename in supplier_map:
            data = process_file(filepath, supplier_map[filename])
            all_data.extend(data)
        elif '兰博登' in filename:
            data = process_file(filepath, '兰博登')
            all_data.extend(data)
        elif 'ET潮动' in filename:
            data = process_file(filepath, 'ET潮动原品')
            all_data.extend(data)
        elif '菜菜' in filename.lower():
            data = process_tengxun_doc(filepath)
            all_data.extend(data)
        else:
            print(f'\n未知文件: {filename}')
            data = process_file(filepath)
            all_data.extend(data)

    if all_data:
        df_result = pd.DataFrame(all_data)

        for col in df_result.columns:
            df_result[col] = df_result[col].astype(str).str.strip()
            df_result[col] = df_result[col].replace('nan', '')

        df_result = df_result.drop_duplicates()

        df_result.to_excel(OUTPUT_FILE, index=False)

        print('\n' + '=' * 70)
        print('处理完成!')
        print(f'输出文件: {OUTPUT_FILE}')
        print(f'总行数: {len(df_result)}')
        print('\n按供应商统计:')
        print(df_result['供应商名称'].value_counts().to_string())
        print('\n前15行预览:')
        pd.set_option('display.max_columns', None)
        pd.set_option('display.width', 200)
        pd.set_option('display.max_colwidth', 40)
        print(df_result.head(15).to_string())
        print('=' * 70)
    else:
        print('\n未处理任何数据')
        print('\n请确保源目录有Excel文件')


if __name__ == '__main__':
    main()
