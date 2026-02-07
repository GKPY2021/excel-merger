#!/usr/bin/env python3
import pandas as pd
import os
import warnings
warnings.filterwarnings('ignore')

SOURCE_DIR = '/Users/zz/Documents/商品部货盘表数据清晰/'
OUTPUT_FILE = '/Users/zz/Documents/AI coding/opencode/test/商品部货盘数据整理/合并结果.xlsx'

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
                '来源文件': os.path.basename(f)
            })
    return data

def process_taxiao(f):
    print('  她晓格式...')
    df = pd.read_excel(f, header=1)
    data = []
    for _, row in df.iterrows():
        val = get_col_value(row, '款号')
        if val:
            data.append({
                '供应商名称': '她晓女装',
                '款号': val,
                '尺码': get_col_value(row, '码数/号型'),
                '颜色': get_col_value(row, '颜色'),
                '成分': get_col_value(row, '面料成分'),
                '单价': get_col_value(row, '价格'),
                '网盘链接': get_col_value(row, '图片网盘链接'),
                '来源文件': os.path.basename(f)
            })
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
                '来源文件': os.path.basename(f)
            })
    
    print(f'  提取: {len(data)} 条')
    return data

def main():
    print('=' * 60)
    print('商品部货盘数据整理工具')
    print('=' * 60)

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

    print(f'\n' + '=' * 60)
    print(f'总数据量: {len(all_data)} 行')

    if all_data:
        df = pd.DataFrame(all_data)
        cols = ['供应商名称', '款号', '尺码', '颜色', '成分', '单价', '网盘链接', '来源文件']
        df = df[cols]
        for c in df.columns:
            df[c] = df[c].astype(str).str.strip().str.replace('nan', '')
        df = df.drop_duplicates()
        df.to_excel(OUTPUT_FILE, index=False)
        print(f'输出文件: {OUTPUT_FILE}')
        print('\n按供应商统计:')
        print(df['供应商名称'].value_counts().to_string())
        print('\n前10行预览:')
        pd.set_option('display.width', 200)
        pd.set_option('display.max_colwidth', 25)
        print(df.head(10).to_string())
    else:
        print('未处理任何数据')

    print('=' * 60)
    print('\n注意: 菜菜牛仔需要手动处理')
    print('1. 打开 https://docs.qq.com/sheet/DZkpUUHpTQUpjV3RN')
    print('2. 导出为 .xls 格式（不要.xlsx）')
    print('3. 保存为「菜菜牛仔.xls」到源目录')
    print('4. 重新运行脚本')
    print('=' * 60)

if __name__ == '__main__':
    main()
