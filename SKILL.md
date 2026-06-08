---
name: 喵的虎2.0
description: >
  高级文档转 Markdown 工具，专门处理 PPT 指定页码提取、敏感信息脱敏、
  架构图/流程图结构化描述。适用于企业咨询报告、投研材料等需要精细控制
  输出内容和隐私保护的转换场景。触发词：转MD脱敏、PPT转MD指定页码、
  架构图描述、流程图结构化、报告脱敏转换。
version: 1.1.0
created_at: 2026-06-08
entry_point: scripts/wrapper.py
github_url: https://github.com/Ninawang07/markitdown-followed-by-special-requirements-
dependencies:
  - python-pptx
  - pdfplumber
  - markitdown
---

# 喵的虎2.0 — 高级文档转 Markdown

> 喵的虎做"粗活"（纯转换），喵的虎2.0 做"细活"（指定页码 + 脱敏 + 图示描述）。

## 与喵的虎的区别

| 场景 | 喵的虎 | 喵的虎2.0 |
|------|--------|-----------|
| 全文档转MD | ✅ `markitdown 文件` | — |
| 指定页码提取 | ❌ 不支持 | ✅ 支持 |
| 敏感信息脱敏 | ❌ 不支持 | ✅ 三级脱敏 |
| 架构图/流程图描述 | ❌ 纯文字堆砌 | ✅ 结构化描述 |
| 多PPT合并输出 | ❌ 不支持 | ✅ 支持 |
| PPT残留文本清理 | ❌ 不支持 | ✅ 自动清理 |

## 触发条件

以下任一条件满足时，使用喵的虎2.0：

1. 用户要求**脱敏**（"把公司名去掉"、"咨询公司不要出现"、"年份泛化"）
2. 用户要求**指定页码**（"只要P2-P16"、"第17页到第27页"）
3. 用户要求**描述架构图/流程图**（"把图也描述出来"、"让纯文本模型看懂"）
4. 用户要求**多文件合并**（"这两份PPT放同一个MD里"）
5. 输入文件是**咨询报告/投研材料/企业方案**（通常含大量图示和敏感信息）

否则，直接用喵的虎（`markitdown` 命令）即可。

## 标准工作流

### PPT 处理流程

```
Step 1: 用 python-pptx 提取指定页码的文字和表格
    ↓
Step 2: 应用脱敏规则（三级：咨询公司 → 目标公司 → 外部机构 → 年份）
    ↓
Step 3: 清理PPT残留（页码、页眉、孤立标签、图示元素文本）
    ↓
Step 4: 识别架构图/流程图页，插入结构化描述
    ↓
Step 5: 合并输出为单一MD文件
```

### PDF 处理流程

```
Step 1: 用 pdfplumber 提取页面文字、表格和 word 级别位置信息
    ↓
Step 2: 页面分类（封面/目录/章节标题/图示页/内容页）
    ↓
Step 3: 多列文本框按 x 坐标分列提取（见下方"多列文本框处理"）
    ↓
Step 4: 表格优先使用 extract_tables 构建 markdown 表格
    ↓
Step 5: 应用脱敏规则（含文档标题、页眉页脚、封面等元数据）
    ↓
Step 6: 对图示页插入结构化描述占位符
    ↓
Step 7: 合并输出为单一MD文件，检查标题是否脱敏
```

## 脱敏规则模板

### 三级脱敏体系

| 级别 | 对象 | 处理方式 | 示例 |
|------|------|----------|------|
| **L1** | 咨询公司/来源 | 删除或改为"顾问建议" | PwC → 删除；普华永道 → 顾问建议 |
| **L2** | 目标公司及其关联方 | 改为"公司"/"目标公司"/"平台公司" | 中银集团投资有限公司 → 目标公司 |
| **L3** | 外部对标机构 | 改为"某国际PE机构"/"某头部PE机构"/"某国际投行" | 黑石 → 某国际PE机构；鼎晖 → 某头部PE机构 |
| **L4** | 具体年份 | 改为"Y年"/"Y+N年"/"第二年" | 2018 → Y年；2019 → Y+1年 |

### 脱敏顺序

**先长后短**，避免部分匹配：
```python
# 正确：先替换完整公司名，再替换简称
text = text.replace('中银集团投资有限公司', '目标公司')
text = text.replace('中银资本', '公司')
text = text.replace('中银投', '公司')

# 错误：先替换简称会导致完整名被拆散
# text = text.replace('中银投', '公司')  # 中银集团投资有限公司 → 中银集团投资有限公司（无变化，但如果先替换中银投就错了）
```

### 正则规则

```python
import re

# 年份脱敏：先处理具体年份（带"年"），再处理孤立数字（表格中常见）
text = re.sub(r'2014\s*年', 'Y年', text)
text = re.sub(r'2015\s*年', 'Y+1年', text)
text = re.sub(r'2013\s*年', 'Y-1年', text)
text = re.sub(r'20(\d{2})\s*年', r'Y\1年', text)  # 通用兜底

# 处理孤立的年份数字（表格中无"年"字的，如"投成年份 | 2014"）
# 避免替换金额：前后不是数字或逗号
text = re.sub(r'(?<![\d,])\b2014\b(?!\d|[\d,])', 'Y年', text)
text = re.sub(r'(?<![\d,])\b2015\b(?!\d|[\d,])', 'Y+1年', text)
text = re.sub(r'(?<![\d,])\b2016\b(?!\d|[\d,])', 'Y+2年', text)
# ... 根据需要扩展到更多年份

# 日期脱敏（月份 + 年份）
text = re.sub(r'(\d{1,2}\s+)?(一月|二月|...|十二月)(\s+\d{4})?', '', text)

# 清理页码（单独一行的纯数字）
lines = [l for l in text.split('\n') if not re.match(r'^\d+$', l.strip())]
```

## 架构图描述模板

### 格式规范

```markdown
> **【图示结构化描述：XXX架构图】**
>
> 公司下设X个部门，分别为A、B、C、D；
> A部门下设W、T、U等三个岗位，配置Y人；
> B部门下设...；
> ...
>
> 各岗位按XX序列分类：
> - **管理序列**：...（部门主管、副主管等）
> - **专业/行政支持序列**：...
```

### 描述要点

1. **先顶层后下层**：先说公司有几个部门，再说每个部门有什么岗位
2. **人数必标**：架构图通常含编制数，必须保留（如"风险管理及合规部12人"）
3. **序列分类**：如果图中有管理岗/专业岗的区分，要明确写出
4. **特殊标注**：兼岗、空缺、新增等状态要说明

### 示例

```markdown
> **【图示结构化描述：公司后线组织架构图】**
>
> 公司后线共设5个部门，分别为风险管理及合规部（12人）、财会部（15人）、
> 人力资源部（8人）、审计部（5人）、办公室（18人），合计58人。
>
> 各岗位按管理序列和专业序列分类：
> - **管理序列**：各部门均设部门主管岗1人（风险管理及合规部和办公室主管为兼岗）、
>   部门副主管岗1人（审计部副主管岗暂缺）。
> - **专业/行政支持序列**：
>   - 风险管理及合规部：下设风险管理岗6人、法律合规岗5人；
>   - 财会部：下设管理会计岗8人、会计核算岗5人；
>   - 人力资源部：下设人力资源岗5人、行政支持岗1人；
>   - 审计部：下设审计岗4人；
>   - 办公室：下设行政岗2人、文秘岗4人、资讯岗5人、工勤岗5人、部门副主管岗2人。
```

## 流程图描述模板

### 格式规范

```markdown
> **【图示结构化描述：XXX流程图】**
>
> 该流程共有X个角色和Y个环节，按流程环节顺序分别为：
> ① **K环节**，由T角色承担：具体职责描述；
> ② **M环节**，由R角色承担：具体职责描述；
> ...
>
> 职责边界说明：
> - 主责部门：...
> - 辅责部门：...
```

### 描述要点

1. **角色数+环节数先行**：开宗明义"共有X个角色和Y个环节"
2. **编号顺序**：按流程走向编号（①→②→③），不是按页面上的文字顺序
3. **主责/辅责分明**：如果图中有主责部门/辅责部门的区分，要单独列出
4. **决策机构单列**：如果有董事会/管委会/高管等决策角色，放在第一环节

### 示例

```markdown
> **【图示结构化描述：募资核心职能流程图】**
>
> 该流程共有4个角色和4个环节，按流程环节顺序分别为：
> ① **决策环节**，由公司高管和公司管委会承担：公司高管负责投资者高层关系
>    建立及维护；公司管委会负责审批基金设立事宜。
> ② **主责执行环节**，由募资部/募资岗承担：近期负责协助制定基金层面募资策略、
>    资金渠道拓展、潜在投资者关系维护、公开宣传机构品牌；远期负责制定募资策略
>    与方案、资金渠道拓展及募资、日常投资者关系维护、新设基金的申请及后续维护。
> ③ **辅责执行环节（基金侧）**，由基金承担：负责拟投资项目储备及过往历史业绩
>    梳理、共同制定基金投资策略、潜在投资者关系搭建、募资协议商业条款谈判。
> ④ **辅责执行环节（中后台）**，由风险合规部和运营管理部承担：风险合规部负责
>    募资协议商业条款审核与谈判、公司投资平台搭建；运营管理部财务岗负责募资工作
>    的银行账户管理，运营岗负责基金设立相关的SPV设立工作。
```

## PPT 残留清理清单

提取后的文本常含以下残留，必须清理：

| 残留类型 | 示例 | 处理方式 |
|----------|------|----------|
| 页码 | 单独一行的"5"、"17" | 删除 |
| 页眉公司名 | "中银集团投资有限公司" | 脱敏或删除 |
| 页眉日期 | "九月 2018" | 脱敏或删除 |
| 底部导航标签 | "风险合规"、"募资"、"财务"、"运营" | 删除（不在表格上下文内时） |
| 图示元素标签 | "岗位设置"、"部门职责"、"近期"、"远期"、"决策机构"、"执行部门" | 删除（孤立出现时） |
| 岗位人数文本 | "财务岗1"、"运营岗1+1" | 删除（已体现在架构描述中时） |
| 备注模板 | "备注：标红为新增人员，标绿为调任人员" | 删除 |
| 职能说明模板 | "关于公司的部门职能，标绿部分是从公司切分出来的职能..." | 删除 |
| 资料来源 | "资料来源：提供的部门职责及访谈纪要归类整理所得" | 删除 |

## 命令行用法

```bash
# 基础用法：单PPT指定页码
python scripts/wrapper.py \
  -i "report.pptx" \
  --pages "2-16" \
  -o "output.md"

# 高级用法：多PPT合并 + 脱敏 + 图示描述
python scripts/wrapper.py \
  -i "report1.pptx" --pages "2-16" \
  -i "report2.pptx" --pages "17-27" \
  -o "merged.md" \
  --desensitize-config "desensitize.json" \
  --auto-describe

# 参数说明
#   -i, --input          输入PPT文件路径（可多次指定）
#   --pages              页码范围，如 "2-16" 或 "2-16,19,21-23"
#   -o, --output         输出MD文件路径
#   --desensitize-config 脱敏规则JSON文件路径（可选，默认使用内置规则）
#   --auto-describe      自动识别架构图/流程图页并插入结构化描述占位符
```

## Python API

```python
from scripts.wrapper import PPTtoMDConverter

converter = PPTtoMDConverter(
    desensitize_rules={
        '中银集团投资有限公司': '目标公司',
        '中银资本': '公司',
        'PwC': '',
        '普华永道': '顾问建议',
    },
    year_pattern=r'20\d{2}',
    year_replacement='Y年'
)

# 单文件转换
converter.convert(
    input_path='report.pptx',
    pages='2-16',
    output_path='output.md',
    auto_describe=True
)

# 多文件合并
converter.convert_multi(
    inputs=[
        {'path': 'report1.pptx', 'pages': '2-16', 'section': '第一部分'},
        {'path': 'report2.pptx', 'pages': '17-27', 'section': '第二部分'},
    ],
    output_path='merged.md',
    auto_describe=True
)
```

## 自动识别图示页

当 `--auto-describe` 开启时，脚本通过以下启发式规则识别架构图/流程图：

```python
def is_diagram_page(slide):
    """判断当前页是否为架构图或流程图"""
    texts = [s.text.strip() for s in slide.shapes if hasattr(s, 'text') and s.text.strip()]
    
    # 规则1：文字量很少（< 300字符），但形状数量多
    total_text_len = sum(len(t) for t in texts)
    shape_count = len([s for s in slide.shapes if hasattr(s, 'text')])
    if total_text_len < 300 and shape_count > 15:
        return True
    
    # 规则2：包含流程/架构关键词
    keywords = ['岗位设置', '部门职责', '组织架构', '流程', '职责边界',
                '主责部门', '辅责部门', '决策机构', '执行部门',
                '组织模式', '发展模式', '薪酬组成', '方法论',
                '项目模块概览', '快速延揽关键人才']  # 后两项用于检测项目时间线/目标图示页
    if any(k in ' '.join(texts) for k in keywords):
        return True
    
    # 规则3：包含大量岗位/部门名称（匹配正则）
    dept_pattern = r'(部|岗)\d+$'
    if len([t for t in texts if re.search(dept_pattern, t)]) > 5:
        return True
    
    return False
```

识别后会在该页内容后插入结构化描述占位符，需要人工补充具体描述内容。

## 注意事项

1. **脱敏规则需人工确认**：内置规则仅为模板，每次使用前必须根据具体项目调整公司名和机构名映射
2. **标题也需要脱敏**：输出MD的 `#` 标题、`##` 章节标题中如含公司名/咨询公司名，必须同步替换或删除，不能只脱敏正文
3. **图示描述需人工补充**：`--auto-describe` 只能识别图示页并插入占位符，具体的架构层级和流程环节需要人工根据原图补充
3. **表格错位问题**：复杂表格（尤其是合并单元格）提取后可能出现列错位，需要人工校对
4. **沙盒权限**：如果输出目录在工作区外（如用户桌面），可能遇到写入权限问题，建议先输出到工作目录再复制

## PDF 多列文本框与表格处理

### 多列文本框按 x 坐标分列提取

当 PDF 页面包含多个并列文本框（如三列并排的图示）时，
`extract_text()` 会按 y 坐标交错排列各列文字，导致句子碎片化。
应使用 `extract_words()` 获取每个词的位置，按 x 坐标分列重建：

```python
import pdfplumber

def group_by_lines(ws):
    """按 y 坐标分组为行，然后每行内按 x0 重排序确保视觉顺序"""
    if not ws: return []
    ws = sorted(ws, key=lambda w: (w['top'], w['x0']))
    lines, cur, cy = [], [ws[0]], ws[0]['top']
    for w in ws[1:]:
        if abs(w['top'] - cy) > 8:  # 8px 容差
            lines.append(cur)
            cur = [w]; cy = w['top']
        else:
            cur.append(w)
    if cur: lines.append(cur)
    # ⚠️ 关键：每行内按 x0 重排序，恢复视觉从左到右的顺序
    return [sorted(line, key=lambda w: w['x0']) for line in lines]

def col_words(ws, bound1, bound2):
    """按 x 坐标将 words 分为左/中/右三列"""
    c1, c2, c3 = [], [], []
    for w in ws:
        if w['x0'] < bound1: c1.append(w)
        elif w['x0'] < bound2: c2.append(w)
        else: c3.append(w)
    return c1, c2, c3

# 使用示例：第3页有两个区域，每区域三列并排
words = page.extract_words()
# 上半部分：三大目标，x分界 ≈ 300 / 550
goals = [w for w in words if 115 <= w['top'] < 310]
left, mid, right = col_words(goals, 300, 550)

# 对每列重建文字（第一行是标题，后续行是正文）
for col in [left, mid, right]:
    lines = group_by_lines(col)
    line_texts = []
    for lw in lines:
        t = ''.join(w['text'] for w in lw if w['text'] not in ['◼','▪','◆','●','•']).strip()
        if t: line_texts.append(t)
    title = line_texts[0]
    body = ''.join(line_texts[1:])
    print(f"{title}：{body}")
```

**常见分界值参考**：
- A4 竖版三列：≈ 200 / 400
- A4 横版三列：≈ 300 / 550
- 先打印几个 words 的 x0 值判断

### group_by_lines 中按 x0 重排序

**问题**：当同一行内 bullet 符号 `•` 的 y 坐标与相邻文字差 1-2px 时，
默认排序可能把文字排在 bullet 前面，导致 bullet 检测失败。

**修复**：在 `group_by_lines` 返回前，对每组内的 words 按 `x0` 再排序一次：
```python
return [sorted(line, key=lambda w: w['x0']) for line in lines]
```

这样确保 `texts[0]` 始终是该行最左侧的词（即 bullet），后续 `join_flowing_text` 中
的 `texts[0].strip() == '•'` 判断才能正确触发段落分割。

### 表格优先策略

对于有表格的 PDF 页面，`extract_text()` 输出的文字和 `extract_tables()` 输出的表格
会严重重复。应采用以下策略：

```python
if tables:
    # 有表格的页面：只输出 markdown 表格，不输出原始文本
    for tbl in tables:
        md_table = table_to_markdown(tbl)
        lines.append(md_table)
else:
    # 无表格的页面：输出清理后的文本
    lines.append(cleaned_text)
```

表格转 markdown 示例：
```python
def table_to_md(table):
    """将 pdfplumber 表格转为 markdown"""
    rows = []
    for row in table:
        r = [desensitize(str(c).replace('\n', '<br>')) if c else '' for c in row]
        rows.append(r)
    max_cols = max(len(r) for r in rows)
    md = []
    for i, row in enumerate(rows):
        row += [''] * (max_cols - len(row))
        safe = [c.replace('|', '\\|') for c in row]
        md.append('| ' + ' | '.join(safe) + ' |')
        if i == 0:
            md.append('|' + '|'.join(['---'] * max_cols) + '|')
    return '\n'.join(md)
```

### 年份脱敏增强

对于表格中孤立出现的年份数字（如"投成年份 2014"），需要单独处理：

```python
# 先处理带"年"的
text = re.sub(r'2014\s*年', 'Y年', text)
text = re.sub(r'2015\s*年', 'Y+1年', text)

# 再处理孤立的年份数字（前后非数字/逗号，避免替换金额）
text = re.sub(r'(?<![\d,])\b2014\b(?!\d|[\d,])', 'Y年', text)
text = re.sub(r'(?<![\d,])\b2015\b(?!\d|[\d,])', 'Y+1年', text)
```

**封面/编制时间等元数据年份**：直接删除，不保留 Y年。Y年标记仅保留在方案设计/时间线等与项目周期相关的上下文中。例如：
- 封面"2014年1月" → 直接删除整行，不输出"Y年"
- 正文"2014年投成共两个项目" → 保留"Y年投成共两个项目"

## 依赖安装

```bash
pip install python-pptx pdfplumber markitdown
```
