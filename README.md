# 喵的虎2.0

一个用于 PPT → Markdown 精细化转换的 WorkBuddy Skill。

## 由来

本 Skill 基于 [喵的虎](https://github.com/codebuddy-cn/markitdown)（markitdown 的 WorkBuddy 封装）扩展而来。

原 Skill 专注于**通用文档格式转换**（PDF/Word/PPT → Markdown），适合日常快速转换场景。

**喵的虎2.0** 针对**咨询报告、投研材料等需要精细控制**的场景做了扩展：

| 能力 | 喵的虎 | 喵的虎2.0 |
|------|--------|-----------|
| 指定页码提取 | ❌ 全文档 | ✅ 精确指定 |
| 多文件合并输出 | ❌ 单文件 | ✅ 多 PPT 合并 |
| 公司名/年份脱敏 | ❌ | ✅ 三级规则 |
| 架构图结构化描述 | ❌ 文字堆砌 | ✅ 标准化描述 |
| 流程图结构化描述 | ❌ 文字堆砌 | ✅ 标准化描述 |
| PPT 残留文本清理 | ❌ | ✅ 6类清理 |

## 适用场景

- 需要将 PPT 的**指定页码**提取为 Markdown
- 输出文档需要**脱敏**（公司名、年份、机构名等）
- PPT 中包含**组织架构图、流程图**，需要转为纯文本描述
- 多份 PPT 需要**合并为同一份** Markdown

## 快速开始

```bash
# 命令行使用
python scripts/wrapper.py \
  -i "report1.pptx" --pages "2-16" \
  -i "report2.pptx" --pages "17-27" \
  -o "output.md" \
  --auto-describe
```

```python
# Python API 使用
from scripts.wrapper import PPTtoMDConverter

converter = PPTtoMDConverter()
converter.configure_desensitization({
    '目标公司名称': '某目标公司',
    'PwC': '',
    '2018': 'Y年'
})
converter.convert('report.pptx', '2-16', 'output.md', auto_describe=True)
```

## 核心特性

### 1. 页码精确提取
支持单页（`5`）、范围（`2-16`）、多段（`2-5,8,10-12`）三种模式。

### 2. 三级脱敏规则
- **Level 1**：咨询公司/来源（PwC → 删除、普华永道 → 顾问建议）
- **Level 2**：目标公司（如中银集团投资有限公司 → 目标公司）
- **Level 3**：外部机构（黑石 → 某国际PE机构、鼎晖 → 某头部PE机构）
- **年份**：2018 → Y年、2019 → Y+1年

### 3. 架构图结构化描述
自动识别架构图页面，输出标准化描述：

```
> **【图示结构化描述：XXX架构图】**
>
> 公司下设X个部门，分别为A、B、C、D；
> A部门下设W、T、U三个岗位，配置Y人。
```

### 4. 流程图结构化描述
自动识别流程图页面，输出标准化描述：

```
> **【图示结构化描述：XXX流程图】**
>
> 该流程共有X个角色和Y个环节，按流程环节顺序分别为：
> ① K环节，由T角色承担；...
```

### 5. PPT 残留清理
自动清理6类 PPT 转换残留：
- 孤立页码数字
- 页眉页脚重复信息
- PPT 图示标签（风险合规/募资/财务等）
- 岗位人数零散文本
- 备注模板文本
- 资料来源标注

## 文件结构

```
喵的虎2.0/
├── SKILL.md           # WorkBuddy Skill 定义（必需）
├── README.md          # 本文件
└── scripts/
    └── wrapper.py     # 可执行脚本
```

## 依赖

- python-pptx
- 支持 Python 3.8+

## License

MIT
