# AGENTS.md

## Project Purpose

This workspace is a lightweight study assistant for the Chinese Soft Exam "系统架构设计师".

The goal is not to build a heavy app or database. The user wants a file-based learning system that lets Codex:

- read the downloaded PDF materials,
- maintain a knowledge index,
- track learning progress,
- maintain memory/review cards,
- guide the user topic by topic,
- answer questions using the local materials when possible.

Prefer Markdown, CSV, and the existing Excel workbook over any database or web UI unless the user explicitly asks to upgrade.

## Important Paths

- Root workspace: repository root.
- Original PDFs: root-level `*.pdf` (local only; ignored by git in the public repository)
- Builder script: `build_learning_aid.py`
- Learning assistant folder: `学习辅助/`
- Extracted PDF text: `学习辅助/资料全文/` (generated locally; ignored by git)
- Material manifest: `学习辅助/资料清单.csv`
- Study route: `学习辅助/学习路线.md`
- Lesson plan: `学习辅助/课次学习计划.md` and `学习辅助/课次学习计划.csv`
- Lesson essence notes: `学习辅助/课次精华提要.md`
- Fast mastery lesson table: `学习辅助/快速掌握课次表.md` and `学习辅助/快速掌握课次表.csv`
- Per-lesson auto indexes: `学习辅助/课次索引/Fxx_*.md`
- Study execution protocol: `学习辅助/学习执行协议.md`
- Knowledge index: `学习辅助/知识点索引.md`
- Progress tracker: `学习辅助/学情记录.csv`
- Memory cards: `学习辅助/记忆卡片.csv`
- Excel companion workbook: `学习辅助/学情与记忆表.xlsx`
- User notes: `学习辅助/我的笔记/`

## Current Design

This is a lightweight file-based system:

1. `build_learning_aid.py` extracts text from PDFs and generates the learning assistant files.
2. `学情记录.csv` is the source of truth for module-level learning status.
3. `记忆卡片.csv` is the source of truth for spaced review and recall prompts.
4. `知识点索引.md` maps the exam into study modules `M00` through `M14`.
5. `课次学习计划.md` maps the materials into lesson sessions `L00` through `L33`.
6. `课次精华提要.md` summarizes the essence, exam angle, and official textbook supplement for every lesson.
7. `快速掌握课次表.md` is the optimized execution curriculum. Prefer this `F00` through `F32` sequence for fast mastery.
8. `课次索引/` stores one auto-index file per optimized lesson. Read the corresponding file before teaching a lesson.
9. `我的笔记/` stores per-module Markdown notes.
10. `学情与记忆表.xlsx` is a convenient human-readable Excel mirror, not a database.

Keep edits simple and auditable. Do not introduce a backend, vector database, web UI, or hidden state unless the user asks for it.

## Material Quality Notes

Not all PDFs are equally searchable.

In the public repository, original PDFs and extracted full text should remain local-only. Users should place their own PDFs in the repository root and run the builder scripts if they want local full-text search.

High-quality extracted text:

- `03、【带搜索】系统架构设计师第二版.pdf`
- `04、考试32小时通关-第2版（新版）.pdf`

Several other PDFs appear to be scan/image-heavy. Their extracted text is sparse and marked in `学习辅助/资料清单.csv` as `低-疑似扫描PDF`.

When answering detailed content questions, prefer the high-quality extracted text first. Use scanned/low-extraction PDFs as source metadata unless OCR is added later.

## How To Continue A Study Session

When the user says things like:

- `继续学习`
- `讲 M02`
- `复习今天的卡片`
- `我不懂质量属性`
- `把这个加入记忆卡片`

Do this:

1. Read `学习辅助/学情记录.csv`.
2. Read `学习辅助/记忆卡片.csv`.
3. Check `学习辅助/知识点索引.md` and `学习辅助/学习路线.md`.
4. Check `学习辅助/课次学习计划.md` when the user wants to study by lesson.
5. Check `学习辅助/课次精华提要.md` before teaching a lesson.
6. Prefer `学习辅助/快速掌握课次表.md` and `学习辅助/课次索引/Fxx_*.md` when the user wants fast mastery or says `开始 Fxx`.
7. Use the relevant extracted text under `学习辅助/资料全文/`, especially the main textbook and 32-hour guide.
8. Teach in this rhythm:
   - first explain the necessary basic knowledge in a beginner-friendly way,
   - then explain what the concept means,
   - then explain how the exam may ask it,
   - then connect it to architecture decisions or a concrete example,
   - then mark common traps or confusions,
   - only after the above, ask a short mini quiz.
9. After the user studies or answers, update:
   - module status,
   - mastery score,
   - question record,
   - memory-card familiarity/review count,
   - next review date when useful.

## Progress Fields

`学情记录.csv` columns:

- `模块ID`
- `知识模块`
- `类别`
- `学习目标`
- `关联资料编号`
- `状态`
- `掌握度(0-5)`
- `上次学习日期`
- `下次复习日期`
- `问题记录`
- `我的总结`

Recommended status values:

- `未开始`
- `学习中`
- `待复习`
- `已掌握`

Mastery score:

- `0`: not studied
- `1`: heard of it but cannot explain
- `2`: can explain the concept
- `3`: can answer multiple-choice questions
- `4`: can answer case-analysis questions
- `5`: can use it in essay/project expression

## Memory Card Fields

`记忆卡片.csv` columns:

- `卡片ID`
- `模块ID`
- `知识点`
- `问题`
- `答案要点`
- `记忆提示`
- `关联资料编号`
- `熟悉度(0-5)`
- `复习次数`
- `上次复习`
- `下次复习`
- `易错点`

When adding cards, keep them atomic. One card should test one concept, contrast, trap, formula, pattern, or exam expression.

Prefer concise answer points. Avoid pasting long textbook excerpts into cards.

## Editing Rules

- Preserve UTF-8 Chinese filenames.
- Use CSV for machine-editable updates.
- Keep Excel workbook in sync when making substantial changes to CSVs.
- Do not overwrite user notes in `学习辅助/我的笔记/`.
- Do not delete original PDFs.
- Do not regenerate everything if the user has added notes/progress unless you preserve their updates first.
- If rerunning `build_learning_aid.py`, be aware it currently overwrites generated CSV/Markdown index files and Excel output. It does not overwrite existing per-module note files.

## Regeneration

To regenerate extracted text and generated tables:

```bash
python3 build_learning_aid.py
python3 build_optimized_course.py
```

After regeneration, verify:

```bash
find 学习辅助 -maxdepth 2 -type f | sort
python3 - <<'PY'
from openpyxl import load_workbook
wb = load_workbook('学习辅助/学情与记忆表.xlsx', read_only=True, data_only=True)
for ws in wb.worksheets:
    print(ws.title, ws.max_row, ws.max_column)
PY
```

## Teaching Style

The user wants guided learning, not just summaries.

Be practical and exam-oriented:

- when starting a new topic, default to teaching the basic knowledge first before asking questions,
- explain what the concept means,
- explain how the exam may ask it,
- connect it to architecture decisions,
- give small concrete examples,
- mark common confusion points,
- ask short recall questions only after the basic explanation and examples,
- update learning records after meaningful progress.

Default to Chinese for teaching and study records.

## Future Improvements

Only do these if the user asks:

- OCR low-searchability PDFs,
- add a local web UI,
- create a spaced-repetition schedule,
- build a question bank,
- create essay templates,
- add charts to the Excel workbook,
- create daily/weekly learning plans.
