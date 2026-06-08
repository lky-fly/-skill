---
name: "专利包分析工作流"
description: "全自动专利包分析工作流：读取专利清单→自动识别领域→聚类为产品-组件-专利树→生成6页Excel报告。当用户需要专利分析、专利包生成、专利清单处理、专利价值评估输出Excel报告时必须使用此技能。适用于专利清单处理、专利分组、专利包生成、技术模块分析等场景。"
---

# 专利包分析工作流

## 概述

一键自动化工作流：用户将专利清单 Excel/CSV 放入指定文件夹 → 脚本自动识别技术领域 → 将专利聚类为「产品 → 组件 → 专利」三级架构 → 生成包含阅读指南、分析概览、专利包列表、专利清单、覆盖矩阵、产品映射共 6 个 Sheet 的专业 Excel 报告。

核心脚本：`patent_workflow.py`（约 1500 行）
用法：`python patent_workflow.py <专利清单.xlsx>`

---

## 一、架构设计

### 1.1 工作流三阶段

```
阶段1: 数据读取 → 智能识别 Sheet / CSV，自动映射列名，清洗数据
阶段2: 自动分析 → 关键词匹配识别技术领域 → 产品-组件拆解 → 专利聚类 → 重要度评分
阶段3: 报告生成 → 6 页 Excel 报告，富文本格式，统一样式系统
```

### 1.2 6 页报告结构

| 序号 | Sheet 名称 | 用途 |
|------|-----------|------|
| ① | 阅读指南 | 导读+树形图+6步阅读路线+产品概览 |
| ② | 分析概览 | KPI 仪表盘、产品分布、领域信息 |
| ③ | 专利包与技术模块 | 每个专利包一行：创新方向+**解决方案（红字关键词）** |
| ④ | 专利清单与分组 | 逐件专利的归属查询表（10 列） |
| ⑤ | 技术覆盖矩阵 | 模块×专利包交叉矩阵，发现技术空白 |
| ⑥ | 产品-组件-专利映射 | 杯子式三级拆解全景图 |

---

## 二、领域自动识别

### 2.1 领域知识库结构

```python
DOMAIN_KB = {
    "机器人/智能制造": {
        "keywords": ["协作机器人", "AGV", "末端执行器", "路径规划", ...],
        "products": ["工业协作机器人工作站", "AGV物流调度系统", ...],
    },
    # ...共 8 个领域
}
```

### 2.2 产品-组件定义

```python
PRODUCTS = [{
    "product_name": "工业协作机器人工作站",
    "importance": "核心",
    "product_purpose": "面向柔性制造场景，实现...",
    "components": [
        {"name": "感知与交互系统", "desc": "负责环境感知...", "keywords": [...]},
        {"name": "控制与驱动系统", "desc": "负责运动控制...", "keywords": [...]},
        # 3~5 个组件
    ],
}]
```

### 2.3 专利成分匹配算法

- 每件专利按标题+摘要与每个组件的关键词进行加权评分（短词=1分，中词=2分，长词=3分）
- 每个专利归入得分最高的组件
- 包内按得分排序，取前 25%/中 50%/后 25% 分别标注`核心/重要/辅助`

---

## 三、Excel 样式系统（重要）

### 3.1 字体规范

```python
# ── 全局样式常量（经验值，已验证美观）──
FONT_TITLE    = Font(name='微软雅黑', size=18, bold=True, color='1A3A5C')   # 页面大标题
FONT_SECTION  = Font(name='微软雅黑', size=13, bold=True, color='2C5F8A')   # 段落标题
FONT_HEADER   = Font(name='微软雅黑', size=11, bold=True, color='FFFFFF')   # 表头（白字）
FONT_BODY     = Font(name='微软雅黑', size=11, color='2D2D2D')              # 正文
FONT_BOLD     = Font(name='微软雅黑', size=11, bold=True, color='2D2D2D')   # 加粗正文
FONT_SMALL    = Font(name='微软雅黑', size=10, color='777777')              # 注释/小字
FONT_KPI_VALUE= Font(name='Arial', size=26, bold=True, color='1A3A5C')      # KPI 数值
FONT_KPI_LABEL= Font(name='微软雅黑', size=11, color='555555')              # KPI 标签
```

**配色体系**：深蓝 `#1A3A5C` / 中蓝 `#2C5F8A` / 浅蓝底 `#F2F7FB` / KPI 蓝 `#E8F0FE`

**关键原则**：
- 全文统一使用`微软雅黑`（中英文混排最优）
- KPI 数值用 `Arial`（数字更清晰）
- 色系统一深蓝调，不混用多种主题色
- 字号至少 10 以上，正文用 11

### 3.2 填充色规范

```python
FILL_HEADER    = PatternFill('solid', fgColor='1A3A5C')   # 表头深蓝
FILL_ACCENT    = PatternFill('solid', fgColor='2C5F8A')   # 强调中蓝
FILL_LIGHT     = PatternFill('solid', fgColor='F2F7FB')   # 隔行浅蓝
FILL_KPI       = PatternFill('solid', fgColor='E8F0FE')   # KPI 区域
FILL_CORE      = PatternFill('solid', fgColor='DAEEF3')   # 核心专利
FILL_IMPORTANT = PatternFill('solid', fgColor='FDE9D9')   # 重要专利
FILL_AUXILIARY = PatternFill('solid', fgColor='EBF1DE')   # 辅助专利
FILL_YELLOW    = PatternFill('solid', fgColor='FFFACD')   # 警告/未分组
FILL_WHITE     = PatternFill('solid', fgColor='FFFFFF')
```

### 3.3 对齐与边框

```python
ALIGN_CENTER = Alignment(horizontal='center', vertical='center', wrap_text=True)
ALIGN_LEFT   = Alignment(horizontal='left', vertical='center', wrap_text=True)
THIN_BORDER  = Border(
    left=Side('thin', 'C0C0C0'), right=Side('thin', 'C0C0C0'),
    top=Side('thin', 'C0C0C0'), bottom=Side('thin', 'C0C0C0'))
```

**必须使用 `wrap_text=True`**：否则长文本会被截断。

---

## 四、单元格尺寸（经验值）

### 4.1 专利包与技术模块 Sheet

| 列 | 内容 | 推荐宽度 | 说明 |
|----|------|----------|------|
| A | 编号 | 12 | 固定 |
| B | 专利包名称 | 26 | 含产品名+组件名 |
| C | 技术模块 | 22 | |
| D | 专利数 | 8 | 数字 |
| E | 重要度 | 15 | |
| F | 创新方向 | **52** | 含长关键词列表 |
| G | 解决的问题 | **68** | 富文本，需要最宽 |
| H | 说明 | 44 | 长文本 |
| I | 专利号 | 36 | 多专利号逗号分隔 |

**行高**：**85px**（保证富文本和长文本完整显示）

### 4.2 产品-组件-专利映射 Sheet

| 列 | 内容 | 推荐宽度 |
|----|------|----------|
| A | 产品 | 32 |
| B | 组件 | 30 |
| C | 数量 | 14 |
| D | 创新方向 | **66** |
| E | 解决的问题 | **72** |
| F | 代表专利 | 44 |

**行高**：**72px**（富文本需要较高行）

### 4.3 阅读指南 Sheet

| 列宽 | 22（6 列 A-F） |
|------|-----------------|
| 第二步步骤行高 | **90px**（含 4 行描述文字） |
| 产品概览行高 | **30px** |
| 树形图行高 | **24-30px** |

### 4.4 专利清单 Sheet

| 列宽 | 7, 20, 40, 18, 24, 20, 12, 12, 14, **60** |
|------|----------------------------------------------|
| 摘要列 | **60**（保证摘要可读） |
| 行高 | **32px** |

---

## 五、RichText 富文本实现（关键）

### 5.1 正确用法

openpyxl 中混合红加粗+普通字体的**唯一正确方式**：

```python
from openpyxl.cell.rich_text import CellRichText, TextBlock, InlineFont

# 定义两种样式
red_bold = InlineFont(rFont='微软雅黑', sz=11, b=True, color='C00000')
normal   = InlineFont(rFont='微软雅黑', sz=11, color='2D2D2D')

# 构建 TextBlock 列表
blocks = [
    TextBlock(normal, "以"),
    TextBlock(red_bold, "高精度传感器"),
    TextBlock(normal, "为核心技术路径，使"),
    TextBlock(red_bold, "感知系统"),
    TextBlock(normal, "实现精度突破。"),
]

# 赋值
cell.value = CellRichText(*blocks)
```

### 5.2 常见错误

```python
# ❌ 错误：直接传 InlineFont
cell.value = CellRichText(red_bold, "文本", normal, "文本")
# TypeError: Illegal CellRichText element

# ❌ 错误：从 openpyxl.cell.text 导入 InlineFont
from openpyxl.cell.text import InlineFont  # 不行

# ✅ 正确：从 openpyxl.cell.rich_text 导入
from openpyxl.cell.rich_text import CellRichText, TextBlock, InlineFont
```

### 5.3 数据存储格式

由于 RichText 对象不可 JSON 序列化，解决方案文字在中间数据中以 `[(text, is_red_bold), ...]` 格式存储：

```python
# 存储时
"product_purpose_solution": json.dumps([
    ("以", False), ("关键词", True), ("为核心", False), ...
], ensure_ascii=False)

# 读取时
solution_segs = json.loads(solution_raw)
blocks = [TextBlock(red_bold if is_hl else normal, text) for text, is_hl in solution_segs]
```

**注意**：openpyxl 读取 Excel 时 RichText 会被还原为纯文本字符串（格式信息丢失），这是正常行为。

---

## 六、解决方案文字生成规则

### 6.1 文字结构

解决方案采用"红加粗关键词 + 普通叙述文字"交叉编排，分段数为 4-6 段：

**核心组件（core_count ≥ 3）：**
```
以【关键词1】为核心技术路径，融合【关键词2】与【关键词3】形成多维度技术协同，
使【组件名】在【产品名】场景下实现精度提升、可靠性增强，
全面覆盖该组件的核心功能需求与边界场景。
```

**中等组件（core_count ≥ 1）：**
```
以【关键词1】为技术主线，兼顾【关键词2】等辅助方向，
推动【组件名】实现性能突破与功能升级，
有效支撑【产品名】的整体技术竞争力。
```

**辅助组件：**
```
围绕【组件名】展开多元化技术储备，重点方向涵盖【关键词1、关键词2、关键词3】等，
为【产品名】提供扩展性专利布局支撑。
```

### 6.2 关键词提取

从核心专利标题中用正则提取：`r'一种([^，,的]+)'`, `r'基于([^，,的]+)'`, `r'利用([^，,的]+)'`

过滤规则：长度 3-25 字，不含标点，自动去重。

### 6.3 关键词去重

三个关键词必须互不相同，否则会出现"X与X"的难看重复：

```python
k2 = None
for kw in tech_keywords[2:]:
    if kw != k0 and kw != k1:
        k2 = kw; break
```

---

## 七、阅读指南设计原则

### 7.1 三大步骤

| 步骤 | 标题 | 内容 |
|------|------|------|
| 第一步 | 理解专利包 | 产品→组件→专利三级架构 + 保温杯类比图 |
| 第二步 | 阅读路线 | 6 个子步骤，每步配 4 行详细说明 + 📌 重点 |
| 第三步 | 本批数据 | 专利总数、覆盖率、6 产品×5 组件一览 |

### 7.2 树形图实现

用 `_box()` 辅助函数绘制单元格合并的层级图，箭头用 `▼` 字符。

### 7.3 第二步详情模板

每个子步骤必须包含：
1. 页面功能描述（2-3 句）
2. 具体内容要点
3. 📌 重点提示

---

## 八、常见问题与解决方案

### 8.1 PermissionError 文件锁定

**问题**：用户打开 Excel 文件未关闭时，`wb.save()` 报 PermissionError。

**解决**：
```python
# 临时方案：改输出文件名
output_path = Path(input_file).parent / '专利包分析报告_temp.xlsx'
# 完成后再恢复
```

### 8.2 Chinese 引号导致语法错误

```python
# ❌ 错误
text = "代表专利「xxx」等"   # 中文引号在代码中可能出问题

# ✅ 安全做法
text = "代表专利\u300cxxx\u300d等"  # 或直接用单引号替换
```

### 8.3 StyleProxy 赋值错误

```python
# ❌ 错误
c.fill = c.fill if i == 8 else FILL_WHITE  # StyleProxy 不能这样用

# ✅ 正确
if i == 8:
    c.fill = some_fill
else:
    c.fill = FILL_WHITE
```

### 8.4 变量作用域

在函数内定义的 `patent_score_map` 变量需作为参数传递给其他使用它的函数。

### 8.5 缩进问题

使用 SearchReplace 编辑 Python 代码时要特别注意保留正确的缩进层级。

---

## 九、完整文件操作指南

### 9.1 文件读取

```python
# Excel 读取
wb = openpyxl.load_workbook(filepath, data_only=True)
ws = wb.active
# 遍历行获取数据，识别列头

# CSV 读取
with open(filepath, encoding='utf-8-sig') as f:
    reader = csv.DictReader(f)
    data = list(reader)
```

### 9.2 中间数据保存

```python
# 分组方案保存为 JSON（可复用）
json.dump(scheme, open('专利包分组方案.json', 'w'), ensure_ascii=False, indent=2)

# 专利分析数据保存为 JSON
json.dump({'patents': patents, 'total': len(patents)}, open('专利分析数据.json', 'w'), ensure_ascii=False)
```

### 9.3 报告生成入口

```python
def mode_generate(input_file, scheme_file):
    data = json.load(open(scheme_file.replace('分组方案', '分析数据')))
    scheme = json.load(open(scheme_file))
    # ... build report
    wb.save(output_path)
```

---

## 十、总结：核心经验要点

1. **字体**：微软雅黑 11 号正文、18 号标题，Arial 用于数字，统一 `#1A3A5C` 深蓝主题
2. **RichText**：必须用 `TextBlock(InlineFont(...), text)` 构造，不能直接传 InlineFont
3. **尺寸**：解决方案列 ≥68 宽、≥85px 行高，摘要列 ≥60 宽；其他按内容调大
4. **颜色**：背景 `#F2F7FB` 隔行浅蓝、表头 `#1A3A5C` 深蓝、KPI `#E8F0FE`
5. **关键词**：3 个关键词去重、自动提取+过滤、红色加粗穿插展示
6. **对齐**：所有单元格必须 `wrap_text=True`，序号/数量居中，文字左对齐
7. **文件锁**：始终检查文件是否被 Excel 占用，必要时输出到临时文件名
