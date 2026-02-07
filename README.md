# 商品部货盘数据整理工具

![Python 3.8+](https://img.shields.io/badge/python-3.8+-blue.svg)
![License](https://img.shields.io/badge/license-MIT-green.svg)

智能识别并合并多个供应商 Excel 格式的货盘数据，统一输出为标准化格式。

## 功能特性

- **智能格式识别**: 自动识别普通 xlsx、共享字符串 xlsx、旧版 xls 文件
- **多格式支持**:
  - 标准行列格式
  - 兰博登多行堆叠格式
  - ET 潮动表格格式
  - 腾讯文档导出格式 (sharedStrings.xml)
- **图片提取**: 支持从 xlsx 提取嵌入图片
- **字段标准化**: 统一映射为 供应商名称、款号、尺码、颜色、成分、单价、网盘链接、来源文件

## 安装

### 环境要求

- Python 3.8+
- pandas
- openpyxl
- pillow (PIL)

### 安装依赖

```bash
pip install pandas openpyxl pillow
```

## 使用方法

### 1. 准备源文件

将所有供应商 Excel 文件放入源目录，默认为：
```
/Users/zz/Documents/商品部货盘表数据清晰/
```

### 2. 运行工具

```bash
cd /Users/zz/Documents/AI coding/opencode/test/商品部货盘数据整理/
python3 merge_smart.py
```

### 3. 指定目录

```bash
# 指定源目录和输出目录
python3 merge_smart.py -s /path/to/source -o /path/to/output
```

## 输出格式

工具会生成 `合并结果_YYYYMMDD_HHMMSS.xlsx` 文件，包含以下字段：

| 字段 | 说明 | 示例 |
|------|------|------|
| 供应商名称 | 供应商/厂家名称 | 兰博登 |
| 款号 | 商品款号 | 6886 |
| 尺码 | 尺码规格 | M-4XL |
| 颜色 | 颜色信息 | 白色 黑色 |
| 成分 | 面料成分 | 100%聚酯纤维 |
| 单价 | 价格 | 21 |
| 网盘链接 | 百度网盘链接 | https://... |
| 来源文件 | 原始文件名 | 2025年兰博登.xls |

## 支持的文件格式

### 1. 标准 xlsx 格式

每行一条记录，列对应字段：
- 款号、尺码、颜色、成分、价格

### 2. 腾讯文档导出 xlsx

使用 `sharedStrings.xml` 存储文本，需特殊解析：
- 广州菜菜牛仔—产品价格表
- 她晓女装供应链

### 3. 兰博登多行格式

每个商品占多行堆叠：
```
序号  商品属性       值
1     货号          6886
      类目          精品印花圆领T恤
      颜色          白色 黑色
      尺码          M-4XL
      价格          21
      成分          100%聚酯纤维
2     货号          6858
...
```

### 4. ET 潮动表格格式

主数据行 + 尺码详情表：
```
款号      品名        颜色      尺码      成分      出厂价
S-0621   男士长袖衬衫  1#黑色   M.L.XL   100%棉     62
```

### 5. xls 旧版格式

使用 xlrd 引擎读取，支持以上所有格式变体。

## 项目结构

```
商品部货盘数据整理/
├── merge_smart.py      # 主程序 (智能识别版)
├── merge_goods.py      # 原始版本
├── merge_goods_v2.py   # 处理器版本
├── merge_with_images.py # 图片提取版本
├── README.md           # 本文档
└── output/             # 输出目录
    └── 合并结果_*.xlsx
```

## 核心模块

### FileAnalyzer (文件分析器)

自动识别文件类型：
```python
file_info = FileAnalyzer.analyze(filepath)
# 返回: FileInfo(path, name, file_type, sheet_names, has_images, sample_data)
```

### DataExtractor (数据提取器)

根据文件类型自动选择提取策略：
- `_extract_xls()` - 处理旧版 xls
- `_extract_xlsx_normal()` - 普通 xlsx
- `_extract_xlsx_shared()` - 共享字符串 xlsx

### ImageExtractor (图片提取器)

从 xlsx 提取嵌入图片，按行号关联：
```python
images = ImageExtractor.extract(filepath)
# 返回: {行号: [图片数据列表]}
```

### DataMerger (数据合并器)

合并多个文件并去重：
```python
merger = DataMerger(config)
merger.add_file(filepath)
merger.deduplicate()
merger.save()
```

## 扩展开发

### 添加新格式处理器

1. 在 `DataExtractor` 中添加检测方法：

```python
def _is_new_format(self, df: pd.DataFrame) -> bool:
    # 检测逻辑
    return True
```

2. 添加提取方法：

```python
def _extract_new_format(self, df: pd.DataFrame, filename: str, supplier: str) -> List[Dict]:
    # 提取逻辑
    return result
```

3. 在 `extract()` 方法中调用：

```python
if self._is_new_format(df):
    return self._extract_new_format(df, filename, supplier)
```

### 添加新字段映射

在 `FileAnalyzer.FIELD_PATTERNS` 中添加：

```python
FIELD_PATTERNS = {
    '新字段': ['新字段名', '别名1', '别名2'],
    ...
}
```

## 注意事项

1. **文件编码**: 确保 Excel 文件编码正确
2. **临时文件**: 清理 `~$` 开头的临时文件
3. **大文件**: 处理大型 xlsx 时可能需要更多内存
4. **权限**: 确保输出目录有写入权限

## 常见问题

### Q: 提取结果为空？
A: 检查文件格式是否支持，或查看日志中的 "类型: unknown"

### Q: 字段映射不正确？
A: 确认源文件表头包含支持的字段名

### Q: 图片提取失败？
A: xls 格式不支持图片提取，仅 xlsx 支持

## 更新日志

### v2.0 (2024-02-07)
- 新增兰博登多行格式支持
- 新增 ET 潮动表格格式支持
- 优化腾讯文档导出格式解析
- 改进字段检测算法

### v1.0 (2024-02-06)
- 初始版本
- 支持标准 xlsx 和 xls 格式

## 许可证

MIT License

## 作者

zz
