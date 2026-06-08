#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
喵的虎2.0 — 高级PPT转MD工具
支持：指定页码提取、脱敏、架构图/流程图结构化描述、多PPT合并
"""

import argparse
import json
import os
import re
import sys
from typing import Dict, List, Optional, Tuple

from pptx import Presentation


class Desensitizer:
    """脱敏处理器"""

    def __init__(self, rules: Optional[Dict[str, str]] = None,
                 year_pattern: str = r'20\d{2}',
                 year_replacement: str = 'Y年'):
        """
        :param rules: 字符串替换规则，{原文: 替换文}
        :param year_pattern: 年份匹配正则
        :param year_replacement: 年份替换文本
        """
        self.rules = rules or {}
        self.year_pattern = year_pattern
        self.year_replacement = year_replacement

        # 内置默认规则（作为fallback，实际使用时会被传入的规则覆盖）
        self.default_rules = {
            # L1: 咨询公司
            'PwC': '',
            '普华永道': '顾问建议',
            # L2: 目标公司（占位符，实际使用时传入具体值）
            # L3: 外部机构（占位符，实际使用时传入具体值）
        }

    def apply(self, text: str) -> str:
        """应用脱敏规则"""
        if not text:
            return text

        # 1. 应用自定义规则（先长后短，避免部分匹配）
        # 按原字符串长度降序排列，长的先替换
        sorted_rules = sorted(self.rules.items(), key=lambda x: len(x[0]), reverse=True)
        for original, replacement in sorted_rules:
            text = text.replace(original, replacement)

        # 2. 应用默认规则
        for original, replacement in self.default_rules.items():
            if original not in self.rules:  # 避免覆盖自定义规则
                text = text.replace(original, replacement)

        # 3. 年份脱敏
        text = re.sub(self.year_pattern, self.year_replacement, text)

        # 4. 日期脱敏（月份 + 年份）
        months = '一月|二月|三月|四月|五月|六月|七月|八月|九月|十月|十一月|十二月'
        text = re.sub(rf'(\\d{{1,2}}\\s+)?({months})(\\s+\\d{{4}})?', '', text)
        text = re.sub(r'(\\d{1,2}月)(\\s+\\d{4})?', '', text)

        return text


class PPTCleaner:
    """PPT残留文本清理器"""

    # 孤立标签（不在表格上下文内时删除）
    ISOLATED_TAGS = {
        '风险合规', '募资', '财务', '运营', '人力资源', '行政办公',
        '基金', '后线', '存量', '增量',
        '治理结构', '决策机制',
        '岗位设置', '部门职责', '近期', '远期',
        '决策机构', '执行部门',
    }

    # 固定删除的标签
    ALWAYS_REMOVE = [
        '主责部门/岗位', '辅责部门/岗位',
    ]

    # 备注模板（含变体）
    REMOTE_PATTERNS = [
        r'备注：标红为新增人员，标绿为调任人员',
        r'关于公司的部门职能，标绿部分是从公司切分出来的职能，标红部分是公司新增的职能',
        r'资料来源：.*',
    ]

    @classmethod
    def clean(cls, text: str) -> str:
        """清理PPT残留文本"""
        lines = text.split('\\n')
        result = []

        for i, line in enumerate(lines):
            l = line.strip()

            # 1. 删除纯数字页码
            if re.match(r'^\\d+$', l):
                continue

            # 2. 删除空行或仅公司名
            if l in ['', '目标公司', '公司']:
                continue

            # 3. 删除固定标签
            if l in cls.ALWAYS_REMOVE:
                continue

            # 4. 删除孤立标签（前后不是表格上下文）
            if l in cls.ISOLATED_TAGS:
                prev = lines[i - 1].strip() if i > 0 else ''
                nxt = lines[i + 1].strip() if i + 1 < len(lines) else ''
                if not prev.startswith('|') and not nxt.startswith('|') and not l.startswith('|'):
                    continue

            # 5. 删除孤立的岗位人数文本
            if re.match(r'^(财务岗|运营岗|募资岗|行政岗|文秘岗|资讯岗|工勤岗|部门主管岗|部门副主管)\\s*\\d*$', l):
                prev = lines[i - 1].strip() if i > 0 else ''
                nxt = lines[i + 1].strip() if i + 1 < len(lines) else ''
                if not prev.startswith('|') and not nxt.startswith('|'):
                    continue

            # 6. 删除备注模板
            skip = False
            for pattern in cls.REMOTE_PATTERNS:
                if re.search(pattern, l):
                    skip = True
                    break
            if skip:
                continue

            result.append(line)

        return '\\n'.join(result)

    @classmethod
    def post_clean(cls, text: str) -> str:
        """后处理清理（合并后统一处理）"""
        # 清理多余空行
        text = re.sub(r'\\n{4,}', '\\n\\n\\n', text)
        text = re.sub(r'\\n{3,}', '\\n\\n', text)

        # 修复重复公司名
        text = text.replace('目标公司和公司', '目标公司和平台公司')
        text = text.replace('公司和公司后线', '公司与平台公司后线')

        # 修复日期残留
        text = text.replace('Y年年31日', 'Y年')
        text = text.replace('Y年年', 'Y年')

        return text


class DiagramDescriber:
    """图示页描述辅助器"""

    @staticmethod
    def is_diagram_page(slide) -> Tuple[bool, str]:
        """
        判断是否为架构图/流程图页
        返回: (是否图示页, 图示类型提示)
        """
        texts = [s.text.strip() for s in slide.shapes
                 if hasattr(s, 'text') and s.text.strip()]
        full_text = ' '.join(texts)

        # 规则1：文字量很少但形状多
        total_text_len = sum(len(t) for t in texts)
        shape_count = len([s for s in slide.shapes if hasattr(s, 'text')])
        if total_text_len < 300 and shape_count > 15:
            if '流程' in full_text or '职责边界' in full_text:
                return True, '流程图'
            return True, '架构图'

        # 规则2：包含流程/架构关键词
        flow_keywords = ['流程', '职责边界', '主责部门', '辅责部门', '决策机构']
        arch_keywords = ['岗位设置', '组织架构', '下设', '部门']

        if any(k in full_text for k in flow_keywords):
            return True, '流程图'
        if any(k in full_text for k in arch_keywords):
            return True, '架构图'

        # 规则3：包含大量岗位/部门名称
        dept_pattern = r'(部|岗)\\d+$'
        if len([t for t in texts if re.search(dept_pattern, t)]) > 5:
            return True, '架构图'

        return False, ''

    @staticmethod
    def placeholder(diagram_type: str, slide_title: str = '') -> str:
        """生成结构化描述占位符"""
        if diagram_type == '架构图':
            return f"""
> **【图示结构化描述：{slide_title or '组织架构图'}】**
>
> 公司下设X个部门，分别为A、B、C、D；
> A部门下设W、T、U等三个岗位，配置Y人；
> B部门下设...；
> ...
>
> 各岗位按XX序列分类：
> - **管理序列**：...
> - **专业/行政支持序列**：...
>
> （请根据原图补充具体部门、岗位和人数）
"""
        else:  # 流程图
            return f"""
> **【图示结构化描述：{slide_title or '流程图'}】**
>
> 该流程共有X个角色和Y个环节，按流程环节顺序分别为：
> ① **K环节**，由T角色承担：具体职责描述；
> ② **M环节**，由R角色承担：具体职责描述；
> ...
>
> 职责边界说明：
> - 主责部门：...
> - 辅责部门：...
>
> （请根据原图补充具体角色、环节和职责）
"""


class PPTtoMDConverter:
    """PPT转MD转换器"""

    def __init__(self, desensitize_rules: Optional[Dict[str, str]] = None,
                 year_pattern: str = r'20\\d{2}',
                 year_replacement: str = 'Y年'):
        self.desensitizer = Desensitizer(desensitize_rules, year_pattern, year_replacement)
        self.cleaner = PPTCleaner()
        self.describer = DiagramDescriber()

    def _parse_pages(self, pages_str: str, total: int) -> List[int]:
        """解析页码字符串为页码列表（0-based）"""
        if not pages_str:
            return list(range(total))

        result = []
        parts = pages_str.split(',')
        for part in parts:
            part = part.strip()
            if '-' in part:
                start, end = part.split('-')
                result.extend(range(int(start) - 1, int(end)))
            else:
                result.append(int(part) - 1)

        # 去重并限制在有效范围内
        result = sorted(set(p for p in result if 0 <= p < total))
        return result

    def _extract_slide(self, slide, slide_num: int, source_name: str = '') -> str:
        """提取单页PPT内容"""
        parts = []
        header = f"\\n### {source_name} 第{slide_num}页\\n" if source_name else f"\\n### 第{slide_num}页\\n"
        parts.append(header)

        for shape in slide.shapes:
            # 表格处理
            if shape.has_table:
                table = shape.table
                rows_data = []
                for row in table.rows:
                    cells = [cell.text.strip().replace('\\n', '<br>') for cell in row.cells]
                    if any(c for c in cells if c):
                        rows_data.append(cells)

                if rows_data:
                    max_cols = max(len(r) for r in rows_data)
                    parts.append('')
                    for r in rows_data:
                        while len(r) < max_cols:
                            r.append('')
                        parts.append('| ' + ' | '.join(r) + ' |')
                    parts.append('| ' + ' | '.join(['---'] * max_cols) + ' |')
                    parts.append('')
                continue

            # 普通文本
            if hasattr(shape, 'text') and shape.text.strip():
                txt = shape.text.strip()
                # 跳过纯页眉
                if txt in ['中银集团投资有限公司', '中银投', '中银资本', 'BOC']:
                    continue
                parts.append(txt)

        return '\\n'.join(parts)

    def convert(self, input_path: str, pages: str, output_path: str,
                auto_describe: bool = False, source_name: str = '') -> str:
        """
        转换单个PPT文件
        :return: 生成的MD内容
        """
        prs = Presentation(input_path)
        page_indices = self._parse_pages(pages, len(prs.slides))

        md_lines = []
        for idx in page_indices:
            slide = prs.slides[idx]
            raw = self._extract_slide(slide, idx + 1, source_name)

            # 脱敏
            cleaned = self.desensitizer.apply(raw)

            # 清理残留
            cleaned = self.cleaner.clean(cleaned)

            md_lines.append(cleaned)

            # 自动识别图示页并插入占位符
            if auto_describe:
                is_diagram, diag_type = self.describer.is_diagram_page(slide)
                if is_diagram:
                    # 获取页面标题（第一个非空文本）
                    title = ''
                    for shape in slide.shapes:
                        if hasattr(shape, 'text') and shape.text.strip():
                            t = shape.text.strip()
                            if t not in ['中银集团投资有限公司', '中银投', '中银资本']:
                                title = t[:30]
                                break
                    md_lines.append(self.describer.placeholder(diag_type, title))

        content = '\\n'.join(md_lines)
        content = self.cleaner.post_clean(content)

        with open(output_path, 'w', encoding='utf-8') as f:
            f.write(content)

        return content

    def convert_multi(self, inputs: List[Dict], output_path: str,
                      auto_describe: bool = False) -> str:
        """
        多PPT合并转换
        :param inputs: [{'path': 'a.pptx', 'pages': '2-16', 'section': '第一部分'}, ...]
        """
        md_lines = []
        md_lines.append('# 合并报告')
        md_lines.append('')
        md_lines.append('> **来源**：多份PPT报告节选')
        md_lines.append('> **说明**：本文档已做脱敏处理，公司名称已替换，年份已泛化')
        md_lines.append('')

        for item in inputs:
            path = item['path']
            pages = item.get('pages', '')
            section = item.get('section', os.path.basename(path))

            md_lines.append('---')
            md_lines.append('')
            md_lines.append(f'## {section}')
            md_lines.append('')

            content = self.convert(path, pages, '', auto_describe, section)
            # 去掉convert生成的标题（因为已经在上面加了）
            content = re.sub(r'^# .*?\n', '', content)
            md_lines.append(content)

        full_content = '\\n'.join(md_lines)
        full_content = self.cleaner.post_clean(full_content)

        with open(output_path, 'w', encoding='utf-8') as f:
            f.write(full_content)

        return full_content


def main():
    parser = argparse.ArgumentParser(description='喵的虎2.0 — 高级PPT转MD工具')
    parser.add_argument('-i', '--input', action='append', required=True,
                        help='输入PPT文件路径（可多次指定）')
    parser.add_argument('--pages', action='append',
                        help='页码范围，如 "2-16"（与 --input 顺序对应）')
    parser.add_argument('-o', '--output', required=True,
                        help='输出MD文件路径')
    parser.add_argument('--desensitize-config',
                        help='脱敏规则JSON文件路径（可选）')
    parser.add_argument('--auto-describe', action='store_true',
                        help='自动识别架构图/流程图页并插入结构化描述占位符')

    args = parser.parse_args()

    # 加载脱敏规则
    desensitize_rules = {}
    if args.desensitize_config and os.path.exists(args.desensitize_config):
        with open(args.desensitize_config, 'r', encoding='utf-8') as f:
            desensitize_rules = json.load(f)

    converter = PPTtoMDConverter(desensitize_rules)

    # 构建输入列表
    inputs = []
    for i, path in enumerate(args.input):
        pages = args.pages[i] if args.pages and i < len(args.pages) else ''
        inputs.append({
            'path': path,
            'pages': pages,
            'section': f'报告{i + 1}'
        })

    if len(inputs) == 1:
        content = converter.convert(
            inputs[0]['path'],
            inputs[0]['pages'],
            args.output,
            args.auto_describe,
            inputs[0]['section']
        )
    else:
        content = converter.convert_multi(inputs, args.output, args.auto_describe)

    print(f"已生成: {args.output}")
    print(f"大小: {len(content)} 字符")

    # 简单验证
    with open(args.output, 'r', encoding='utf-8') as f:
        final = f.read()
    if '【图示结构化描述】' in final:
        count = final.count('【图示结构化描述】')
        print(f"✓ 已插入 {count} 处图示结构化描述占位符")


if __name__ == '__main__':
    main()
