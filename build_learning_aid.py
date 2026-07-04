from __future__ import annotations

import csv
import re
from dataclasses import dataclass
from datetime import date
from pathlib import Path

import pdfplumber
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


ROOT = Path(__file__).resolve().parent
OUT = ROOT / "学习辅助"
TEXT_DIR = OUT / "资料全文"
NOTES_DIR = OUT / "我的笔记"


@dataclass(frozen=True)
class Material:
    filename: str
    role: str
    priority: int
    suggested_use: str


MATERIALS = [
    Material("00、系统架构设计师考情分析.pdf", "导学", 1, "了解考试结构、题型、备考投入和通过策略"),
    Material("01、系统架构第二版 大纲.pdf", "大纲", 1, "确定考试范围，作为知识点索引的边界"),
    Material("02、系统架构设计师考试简介.pdf", "导学", 1, "快速熟悉考试形式和能力要求"),
    Material("03、【带搜索】系统架构设计师第二版.pdf", "主教材", 1, "主线精读资料，按章节建立核心知识体系"),
    Material("04、考试32小时通关-第2版（新版）.pdf", "通关讲义", 2, "用于压缩复习、查漏补缺和形成考点表达"),
    Material("05、技术类专业英语词汇.pdf", "专项", 3, "英语题和论文/案例中常见专业词汇补充"),
    Material("06、系统架构设计师学习打卡计划表.pdf", "计划", 2, "拆解每日学习任务，可对照学情记录更新"),
    Material("07、系统架构设计师考前30天冲刺学习指南.pdf", "冲刺", 3, "考前一个月复盘重点、安排冲刺节奏"),
    Material("08、系统架构设计师60天软考上岸计划.pdf", "计划", 2, "作为 8-10 周学习节奏参考"),
    Material("09、系统架构设计师知识点集锦.pdf", "速查", 2, "复习时快速定位高频知识点"),
    Material("10、8天通过软考系统架构师经验总结.pdf", "经验", 3, "借鉴临考策略和时间分配"),
    Material("11、设计模式速记.pdf", "专项", 2, "设计模式专项记忆和案例题素材"),
    Material("12、系统架构设计师部分知识点整理.pdf", "速查", 2, "补充性知识点整理，用于查漏"),
]


TOPIC_PLAN = [
    ("M00", "考试认知与备考策略", "导学", "知道考什么、怎么考、如何分配时间", "00,01,02,10"),
    ("M01", "软件工程与生命周期", "基础", "掌握过程模型、需求、设计、测试、维护与项目管理", "03,04,09,12"),
    ("M02", "系统架构基础与架构风格", "核心", "理解架构定义、架构视图、常见架构风格和适用场景", "03,04,09"),
    ("M03", "质量属性与架构评估", "核心", "能围绕性能、可用性、安全性、可修改性等做权衡", "03,04,09"),
    ("M04", "设计模式", "核心", "掌握创建型、结构型、行为型模式的意图、结构和应用", "03,11,09"),
    ("M05", "UML 与建模", "基础", "能读懂并使用用例图、类图、时序图、状态图、活动图等", "03,04,09"),
    ("M06", "数据库与数据架构", "核心", "掌握关系数据库、规范化、事务、分布式数据和数据仓库", "03,04,09,12"),
    ("M07", "计算机网络与分布式系统", "核心", "掌握网络协议、分布式计算、中间件、负载均衡和一致性基础", "03,04,09"),
    ("M08", "信息安全与可信系统", "核心", "掌握安全机制、加密认证、访问控制、安全架构和风险治理", "03,04,09,12"),
    ("M09", "系统集成与企业应用", "核心", "理解 SOA、微服务、ESB、消息、集成模式和企业信息化", "03,04,09"),
    ("M10", "云计算、大数据与新技术", "扩展", "掌握云原生、大数据、物联网、人工智能等常见考点", "03,04,09,12"),
    ("M11", "案例分析解题能力", "应试", "能从题干提炼问题、套用架构原则并组织答案", "03,04,09,10"),
    ("M12", "论文写作素材库", "应试", "形成可复用的项目背景、架构设计、质量属性和技术选型素材", "03,04,09,10"),
    ("M13", "英语与术语", "专项", "积累常见专业词汇和英文题阅读能力", "05"),
    ("M14", "冲刺复盘与错题闭环", "冲刺", "用错题、记忆卡片和高频考点完成最后复盘", "06,07,08,09,11,12"),
]


KEYWORD_GROUPS = {
    "软件工程": ["软件工程", "生命周期", "需求", "测试", "维护", "项目管理"],
    "架构基础": ["体系结构", "架构", "架构风格", "视图", "构件", "连接件"],
    "质量属性": ["质量属性", "性能", "可用性", "可靠性", "安全性", "可修改性", "易用性"],
    "设计模式": ["设计模式", "单例", "工厂", "观察者", "代理", "适配器", "策略"],
    "UML": ["UML", "用例图", "类图", "时序图", "状态图", "活动图", "部署图"],
    "数据库": ["数据库", "事务", "范式", "SQL", "数据仓库", "分布式数据库"],
    "网络与分布式": ["网络", "分布式", "中间件", "负载均衡", "一致性", "消息队列"],
    "信息安全": ["安全", "加密", "认证", "授权", "访问控制", "数字签名", "防火墙"],
    "系统集成": ["SOA", "微服务", "ESB", "企业应用集成", "Web 服务", "服务治理"],
    "新技术": ["云计算", "大数据", "物联网", "人工智能", "区块链", "DevOps"],
    "案例分析": ["案例分析", "问题", "措施", "优点", "缺点", "原因"],
    "论文": ["论文", "摘要", "项目背景", "架构设计", "质量属性", "写作"],
}


def clean_text(text: str) -> str:
    text = text.replace("\x00", "")
    text = re.sub(r"[ \t]+", " ", text)
    text = re.sub(r"\n{3,}", "\n\n", text)
    return text.strip()


def extract_pdf(pdf_path: Path, txt_path: Path) -> tuple[int, int]:
    pages = []
    with pdfplumber.open(pdf_path) as pdf:
        for idx, page in enumerate(pdf.pages, 1):
            try:
                text = page.extract_text(x_tolerance=1, y_tolerance=3) or ""
            except Exception as exc:
                text = f"[第 {idx} 页文本抽取失败: {exc}]"
            pages.append(f"\n\n--- 第 {idx} 页 ---\n\n{clean_text(text)}")
        page_count = len(pdf.pages)
    full_text = clean_text("".join(pages))
    txt_path.write_text(full_text + "\n", encoding="utf-8")
    return page_count, len(full_text)


def csv_write(path: Path, rows: list[dict], fieldnames: list[str]) -> None:
    with path.open("w", encoding="utf-8-sig", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=fieldnames)
        writer.writeheader()
        writer.writerows(rows)


def searchable_level(chars: int, pages: int) -> str:
    if pages <= 0:
        return "未知"
    chars_per_page = chars / pages
    if chars_per_page >= 800:
        return "高"
    if chars_per_page >= 200:
        return "中"
    return "低-疑似扫描PDF"


def write_workbook(tables: dict[str, tuple[list[dict], list[str]]]) -> None:
    workbook = Workbook()
    workbook.remove(workbook.active)
    header_fill = PatternFill("solid", fgColor="1F4E78")
    header_font = Font(color="FFFFFF", bold=True)
    for sheet_name, (rows, headers) in tables.items():
        sheet = workbook.create_sheet(sheet_name)
        sheet.append(headers)
        for row in rows:
            sheet.append([row.get(header, "") for header in headers])
        sheet.freeze_panes = "A2"
        sheet.auto_filter.ref = sheet.dimensions
        for cell in sheet[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        for row in sheet.iter_rows(min_row=2):
            for cell in row:
                cell.alignment = Alignment(vertical="top", wrap_text=True)
        for col_idx, header in enumerate(headers, 1):
            values = [str(header)] + [str(row.get(header, "")) for row in rows[:80]]
            width = min(max(max(len(value) for value in values) + 2, 10), 42)
            sheet.column_dimensions[get_column_letter(col_idx)].width = width
    workbook.save(OUT / "学情与记忆表.xlsx")


def count_keywords(text: str) -> dict[str, int]:
    result = {}
    for group, words in KEYWORD_GROUPS.items():
        result[group] = sum(text.count(word) for word in words)
    return result


def main() -> None:
    OUT.mkdir(exist_ok=True)
    TEXT_DIR.mkdir(exist_ok=True)
    NOTES_DIR.mkdir(exist_ok=True)

    manifest_rows = []
    all_counts = {group: 0 for group in KEYWORD_GROUPS}

    for index, material in enumerate(MATERIALS, 1):
        pdf_path = ROOT / material.filename
        txt_name = pdf_path.with_suffix(".txt").name
        txt_path = TEXT_DIR / txt_name
        if not pdf_path.exists():
            manifest_rows.append({
                "编号": f"{index:02d}",
                "资料文件": material.filename,
                "角色": material.role,
                "优先级": material.priority,
                "页数": "",
                "抽取字数": "",
                "全文文本": "",
                "建议用途": "文件缺失，待补充",
            })
            continue
        page_count, chars = extract_pdf(pdf_path, txt_path)
        text = txt_path.read_text(encoding="utf-8", errors="ignore")
        counts = count_keywords(text)
        for key, value in counts.items():
            all_counts[key] += value
        manifest_rows.append({
            "编号": f"{index:02d}",
            "资料文件": material.filename,
            "角色": material.role,
                "优先级": material.priority,
                "页数": page_count,
                "抽取字数": chars,
                "可检索程度": searchable_level(chars, page_count),
                "全文文本": f"资料全文/{txt_name}",
                "建议用途": material.suggested_use,
            })

    csv_write(
        OUT / "资料清单.csv",
        manifest_rows,
        ["编号", "资料文件", "角色", "优先级", "页数", "抽取字数", "可检索程度", "全文文本", "建议用途"],
    )

    progress_rows = []
    today = date.today().isoformat()
    for module_id, topic, category, goal, refs in TOPIC_PLAN:
        progress_rows.append({
            "模块ID": module_id,
            "知识模块": topic,
            "类别": category,
            "学习目标": goal,
            "关联资料编号": refs,
            "状态": "未开始",
            "掌握度(0-5)": 0,
            "上次学习日期": "",
            "下次复习日期": "",
            "问题记录": "",
            "我的总结": "",
        })
    csv_write(
        OUT / "学情记录.csv",
        progress_rows,
        ["模块ID", "知识模块", "类别", "学习目标", "关联资料编号", "状态", "掌握度(0-5)", "上次学习日期", "下次复习日期", "问题记录", "我的总结"],
    )

    card_rows = []
    for module_id, topic, category, goal, refs in TOPIC_PLAN:
        card_rows.append({
            "卡片ID": f"C{module_id[1:]}-01",
            "模块ID": module_id,
            "知识点": topic,
            "问题": f"{topic}这一模块的核心考点是什么？",
            "答案要点": goal,
            "记忆提示": "先能讲清概念，再补典型场景、优缺点和考试表达。",
            "关联资料编号": refs,
            "熟悉度(0-5)": 0,
            "复习次数": 0,
            "上次复习": "",
            "下次复习": today,
            "易错点": "",
        })
    csv_write(
        OUT / "记忆卡片.csv",
        card_rows,
        ["卡片ID", "模块ID", "知识点", "问题", "答案要点", "记忆提示", "关联资料编号", "熟悉度(0-5)", "复习次数", "上次复习", "下次复习", "易错点"],
    )

    index_lines = [
        "# 系统架构设计师知识点索引",
        "",
        "这个索引用来把 PDF 资料串成可持续学习的路线。后续你问我“继续学习”时，我会优先读取 `学情记录.csv`、`记忆卡片.csv` 和相关全文文本。",
        "",
        "## 模块路线",
        "",
        "| 模块 | 类别 | 学习目标 | 关联资料 |",
        "|---|---|---|---|",
    ]
    for module_id, topic, category, goal, refs in TOPIC_PLAN:
        index_lines.append(f"| {module_id} {topic} | {category} | {goal} | {refs} |")
    index_lines.extend([
        "",
        "## 资料关键词粗索引",
        "",
        "关键词统计来自 PDF 抽取文本，只用于快速定位，不等同于真实考试权重。",
        "",
        "| 主题 | 命中次数 |",
        "|---|---:|",
    ])
    for group, count in sorted(all_counts.items(), key=lambda item: item[1], reverse=True):
        index_lines.append(f"| {group} | {count} |")
    (OUT / "知识点索引.md").write_text("\n".join(index_lines) + "\n", encoding="utf-8")

    route = """# 学习路线

## 使用方式

你每次可以直接说：

- 继续学习
- 讲 M02
- 复习今天该复习的卡片
- 我不懂质量属性，举例讲
- 把 M04 设计模式加入错题/易错点

我会根据 `学情记录.csv` 和 `记忆卡片.csv` 接着带你学。

## 推荐顺序

1. M00 考试认知与备考策略：先知道上午题、案例题、论文分别怎么拿分。
2. M01-M03：建立软件工程、架构基础、质量属性这三根主梁。
3. M04-M10：按专题推进，优先架构风格、设计模式、数据库、分布式、安全、系统集成。
4. M11-M12：进入案例分析和论文表达，把知识点转成答题语言。
5. M13-M14：英语、冲刺、错题和记忆卡片循环。

## 每个知识点的学习节奏

1. 先讲概念：用最短的话说清它是什么。
2. 再讲考点：软考喜欢怎么问。
3. 然后举例：放到真实系统架构场景里。
4. 最后小测：用 1-3 个问题检查是否记住。

## 文件分工

- `资料清单.csv`：资料来源、页数、抽取文本位置。
- `资料全文/`：PDF 抽取出来的全文，供检索和问答使用。
- `知识点索引.md`：学习模块和关键词索引。
- `学情记录.csv`：记录每个模块状态、掌握度、问题和总结。
- `记忆卡片.csv`：用于复习和间隔记忆。
- `我的笔记/`：你自己的专题笔记，可以逐步扩写。
"""
    (OUT / "学习路线.md").write_text(route, encoding="utf-8")

    usage = """# 使用说明

这是一个轻量学习辅助系统，不依赖数据库。

## 推荐工作流

1. 打开 `学习路线.md` 看今天该学什么。
2. 学完后更新 `学情记录.csv` 的状态、掌握度、问题记录。
3. 把需要反复背的点写入或更新 `记忆卡片.csv`。
4. 遇到不懂的地方，直接把模块号或问题发给我。

## 状态建议

- 未开始
- 学习中
- 待复习
- 已掌握

## 掌握度建议

- 0：没学
- 1：听过但说不清
- 2：能说概念
- 3：能做选择题
- 4：能做案例分析
- 5：能写进论文或完整表达
"""
    (OUT / "使用说明.md").write_text(usage, encoding="utf-8")

    for module_id, topic, *_ in TOPIC_PLAN:
        note_path = NOTES_DIR / f"{module_id}_{topic}.md"
        if not note_path.exists():
            note_path.write_text(f"# {module_id} {topic}\n\n## 我的理解\n\n\n## 易错点\n\n\n## 可用于案例/论文的表达\n\n\n", encoding="utf-8")

    write_workbook({
        "资料清单": (
            manifest_rows,
            ["编号", "资料文件", "角色", "优先级", "页数", "抽取字数", "可检索程度", "全文文本", "建议用途"],
        ),
        "学情记录": (
            progress_rows,
            ["模块ID", "知识模块", "类别", "学习目标", "关联资料编号", "状态", "掌握度(0-5)", "上次学习日期", "下次复习日期", "问题记录", "我的总结"],
        ),
        "记忆卡片": (
            card_rows,
            ["卡片ID", "模块ID", "知识点", "问题", "答案要点", "记忆提示", "关联资料编号", "熟悉度(0-5)", "复习次数", "上次复习", "下次复习", "易错点"],
        ),
    })

    print(f"generated: {OUT}")


if __name__ == "__main__":
    main()
