---
name: doc-format
description: 公文格式排版工具。将 doc/docx/wps/txt/md 文档按照公文排版习惯自动格式化，输出标准 docx。支持智能识别标题层级（一、/（一）/1./（1）、第X章/第X节/第X条）、题目/副标题、附件格式化、图表标题识别、页面边距、页码、行距、字体字号、标准样式统一、TXT/MD 空行模式、自定义配置和目录批量处理。当用户需要排版公文、格式化文档、统一文档格式、调整字体字号行距边距时使用此技能。关键词：公文排版、文档格式化、字体设置、标题层级、格式统一、排版工具。
---

# doc-format — 公文格式排版工具

使用 `scripts/wfp_cli.py` 将文档按公文排版规则格式化为标准 `.docx`。原始文件不原地修改，Word/WPS 类文档会先复制或转换到临时副本，再执行排版。

## 核心能力

- 支持 `.docx`、`.doc`、`.wps`、`.txt`、`.md`。
- 支持单文件、多文件、重复 `-i`、位置参数输入，以及一个或多个目录；目录输入默认递归扫描，输出目录保留原结构。
- 自动识别题目、副标题、四级标题、二级标题段内正文、图/表标题、附件标识。
- 点分多级编号（`1.`/`1.1.`/`1.1.1.`/`1.1.1.1.`）级别随文档结构判断、不写死三级：含传统标题（`一、`/`（一）`/章/节）时为 L3 起，只以点分编号为主干、无传统标题时为 L1~L4；编号识别优先于既有样式/格式。单右括号 `1)`/`a)` 与 `1.` 同级（复用点分上下文推断），双括号 `(1)`/`（1）` 是更末级标号，二者不同级。单独的 `(1)`/`(a)` 标号若无所属正文或下游标题则按正文处理、不给等级标题。
- 条标题（默认开启，`detect_article_title`）：`第X条`/`第XX条`/`第XXX条` 识别为条标题，级别跟随章/节顺延（有章=2 级、章+节=3 级、无章无节=1 级），条后空格清除，条后正文另起一段。
- 行距支持默认磅值模式和 Word 倍数模式；段落缩进支持厘米和字符两种单位。
- 段落等级确定后，各级格式写进 Word「标准样式」的 `正文` / `标题 1~4` 并套用到同级段落，同级文字共用一套样式；表格、页眉页脚、空行保持原有字体字号。开关 `use_builtin_styles` 默认开启，可用 `--disable-builtin-styles` 关闭。
- 可选题目/一级标题/二级标题/三级标题加粗（三态 `preserve`/`bold`/`normal`）、三级标题独立字体字号（`h3_font`/`h3_size`，默认 `inherit` 跟随正文）、「一是、二是」分项加粗（`enumeration_bold_mode`，默认 `off`）、表格内容自动调整、数字和字母单独字体。
- 首行缩进策略（`first_line_indent_mode`）：`smart` 智能缩进（默认，保护抬头、版头与特殊布局）、`preserve` 保留原有顶格、`all` 全部首行缩进；`first_line_indent_chars=0` 可取消缩进。
- 落款保护与可选格式化（`enable_signature_formatting`）：默认仅保护已识别署名和日期段落的原有布局；启用后支持盖章/不盖章排法、附件正文落款与日期规范化，未确认或超出版心时保留原样。
- 从样本文档提取格式（实验性，`extract-config`）：对一份或多份同类公文投票提取页边距、字体、字号、行距等候选配置，未识别项沿用基础配置，可导出 JSON 供 `--config` 复用。
- 可选增强（默认关闭）：浮动式图片/嵌入对象/表格转插入式（`convert_floating_objects`）、含图片/嵌入对象的段落改单倍行距（`media_single_line_spacing`）、相同格式标题等级合并与补齐跳级（`normalize_heading_levels`，需 `set_outline=true`）、章/节层级识别（`detect_chapter_section`）、中英文/数字间多余空格清理（`remove_cjk_spaces`）、保持源文件后缀（`keep_source_extension`）。OCR 识别错误由生产环境的 AI 修复流程处理，本工具不内置硬规则纠错。
- 多余空格清理：先把全角空格统一成半角，再删除中文语境下汉字/字母/数字/标点周围的多余空格；行首列表前缀空格保留，纯英文行只替换全角空格；`md` 围栏代码块不动。默认关闭，`--preset clean` 默认开启。
- 点分编号层级固定：`x.x` → 2 级、`x.x.x` → 3 级、`x.x.x.x` → 4 级、`x.x.x.x.x` → 5 级，自带标题样式或章/节顺延不改变该层级；单级 `1.` 仍按文档结构取基准级别。
- 保持源文件后缀：`txt`/`md` 输入直接输出同名同后缀文本，应用全部非格式化清洗（当前为多余空格清理）；字体/样式/大纲/表格/页眉页脚等 Word 专属选项跳过，`md` 结构、空行与围栏代码块原样保留。默认关闭，`--preset clean` 默认开启。
- 相同表头连续表格合并（`merge_repeated_table_headers`）：相邻表格表头行文字相同（优先 `w:tblHeader` 标记行）时合并为一个表格并删除重复表头。默认关闭，`--preset clean` 默认开启。
- 清除未使用自定义样式（`clear_unused_styles`，默认开启）与删除页眉页脚（`remove_headers_footers`，排版清洗预设开启）：分别删除未被引用的自定义样式、各节页眉页脚内容。
- 清洗顺序：中英文/数字间多余空格清理 → 相同表头连续表格合并，全部先于标题定级。
- 快捷配置（`--preset`）：`format` = 公文格式排版（页边距/A4、字体字号行距、大纲层级、附件与表格、章·节识别）；`clean` = 排版清洗（中英文/数字间多余空格清理、保持源文件后缀、相同表头连续表格合并、浮动对象、图片行距、章·节层级辅助判断、标题等级合并、清除未使用样式、删除页眉页脚）。两者可叠加，且在 `--set` 之前生效。
- TXT/MD 支持三种空行模式：不改动任何空行；删除单个空行，多个空行保留至 1 个空行；保留单个空行，多个空行保留至 1 个空行。
- TXT/MD 中手写数字编号（如 `1.`、`1.2.3`）按源文档保留，不自动递增重排。
- 支持自动读取当前目录 `wfp_config.json`、指定 JSON 配置文件、内联 JSON、`--set key=value` 和便利开关覆盖配置。

## 使用前检查

1. 确认脚本路径：脚本位于本 Skill 目录下的 `scripts/wfp_cli.py`。如果当前工作目录不是 Skill 目录，使用 `SKILL.md` 所在目录推导脚本绝对路径，或先 `cd` 到 Skill 目录。
2. 检查输入：如果用户没有给出文件或目录，请先要求提供输入路径；告知支持 `.docx/.doc/.wps/.txt/.md`，目录默认递归处理。
3. 检查配置：CLI 会自动读取当前工作目录的 `wfp_config.json`。如果用户指定 `--config` 或明确给出配置文件，使用用户指定配置；否则说明将使用当前目录配置或内置默认配置。
4. 检查转换条件：Windows 处理 `.doc/.wps` 时优先使用 WPS/Word 和 pywin32；macOS/Kylin/Linux 或 COM 不可用时，CLI 会尝试调用 LibreOffice `soffice` 转为 `.docx`。如果未安装 LibreOffice，旧格式文件会记录为跳过，继续处理 `.docx/.txt/.md`；如用户必须处理旧格式，再提示安装 LibreOffice、用 `--soffice` 指定路径，或先另存为 `.docx`。

## 常用命令

```bash
# 单文件
python scripts/wfp_cli.py format -i report.docx

# 指定输出文件
python scripts/wfp_cli.py format -i report.docx -o report_final.docx

# 目录批量处理，默认递归并保留目录结构
python scripts/wfp_cli.py format -i ./documents -o ./documents_formatted

# 多文件
python scripts/wfp_cli.py format -i a.docx -i b.txt c.md -o ./formatted_output

# 目录批量处理，只处理当前目录
python scripts/wfp_cli.py format -i ./documents -o ./documents_formatted --no-recursive

# 使用自定义配置
python scripts/wfp_cli.py format -i input.docx --config ./wfp_config.json

# macOS/Kylin/Linux 或 COM 不可用时，可指定 soffice 处理 .doc/.wps 转换
python scripts/wfp_cli.py format -i old.doc --soffice /Applications/LibreOffice.app/Contents/MacOS/soffice

# 临时覆盖配置
python scripts/wfp_cli.py format -i input.docx --set body_size=12 --enable-table-formatting

# 正文行距改为 1.5 倍
python scripts/wfp_cli.py format -i input.docx --set line_spacing_unit=multiple --set line_spacing_multiple=1.5

# 段落缩进改为字符单位
python scripts/wfp_cli.py format -i input.docx --set paragraph_indent_unit=chars --set left_indent_chars=0 --set right_indent_chars=0 --set first_line_indent_chars=2

# 内联 JSON 覆盖配置
python scripts/wfp_cli.py format -i input.docx --config-json "{\"force_a4\": true, \"line_spacing\": 30}"

# TXT/MD 文件转换
python scripts/wfp_cli.py format -i draft.md 

# 启用可选增强后处理
python scripts/wfp_cli.py format -i report.docx --convert-floating-objects --media-single-line-spacing --normalize-heading-levels

# 查看默认配置
python scripts/wfp_cli.py show-config

# 保存默认配置模板
python scripts/wfp_cli.py save-config

# 从样本文档提取排版配置（实验性）
python scripts/wfp_cli.py extract-config sample1.docx sample2.docx -o template.json
python scripts/wfp_cli.py format -i report.docx --config template.json

# 智能缩进 / 三级标题 / 分项加粗 / 落款
python scripts/wfp_cli.py format -i report.docx --set first_line_indent_mode=smart --set h3_bold=bold --set enumeration_bold_mode=marker --set enable_signature_formatting=true

# 显示 LibreOffice 安装提示
python scripts/wfp_cli.py install-help

# 运行内置单元测试
python scripts/wfp_cli.py test
```

## 配置处理流程

当用户要求调整字体、字号、边距、行距、表格、符号等配置时：

1. 运行 `show-config` 了解当前配置来源和值。
2. 将用户自然语言需求映射到配置字段。
3. 用 `save-config --set ...` 或便利开关保存到当前目录 `wfp_config.json`，或保存到用户指定路径。
4. 再运行 `format` 处理文档。

用户只要求一次性临时调整时，可用 `--config-json` 或 `--set` 直接运行 `format`。

行距字段默认使用磅值：正文 `line_spacing`、题目 `title_line_spacing`、副标题 `subtitle_line_spacing`、表格 `table_line_spacing`。如需倍数行距，将对应 `*_line_spacing_unit` 设为 `multiple`，并设置对应 `*_line_spacing_multiple`；倍数默认 `1.0`。

段落缩进默认使用厘米：`paragraph_indent_unit=cm` 时读取 `left_indent_cm/right_indent_cm`。如需按字符缩进，设为 `paragraph_indent_unit=chars`，并使用 `left_indent_chars/right_indent_chars/first_line_indent_chars`。

## 输出行为

- 成功生成的 `.docx` 绝对路径写入 stdout。
- 详细日志仅在使用 `-v/--verbose` 时写入 stderr。
- 退出码 `0` 表示没有失败；macOS/Kylin/Linux 未安装 LibreOffice 导致的 `.doc/.wps` 跳过会写入 stderr，但不会阻止其他文件处理。非 `0` 表示没有找到可处理文件或至少一个文件失败。
- 目录处理中单个文件失败不会阻止后续文件继续处理。
- 处理失败时，最终回复应说明失败文件和错误原因。

## 完成后必读

每次完成格式化后，都要提醒用户打开输出文件抽查题目、副标题、标题层级、附件、图/表标题、页码和表格。

如果处理过 `.doc/.wps` 或 Word/WPS 类文档，尤其要检查自动编号。自动编号未能确认转换成功时，编号文本、段落缩进、字体字号可能没有正常格式化；如果编号无法单独选中，说明可能仍是 Word/WPS 自动编号，必要时请将其转为手写文本编号后重新运行工具。

表格内容自动调整属于更容易影响版面的增强项，重要文件建议在副本上检查效果。

## Reference Files

- 需要完整命令格式、参数说明、更多命令示例时，读取 `references/cli-reference.md`。
- 需要把用户配置需求映射到字段、查看字号对照时，读取 `references/config-reference.md`。
- 需要说明默认排版规则、标题识别、页面段落、TXT/MD、表格和附件规则时，读取 `references/formatting-rules.md`。

## Agent 使用准则

1. 没有输入时不要直接运行 `format`。
2. 用户询问配置时运行 `show-config`，不要凭记忆列配置。
3. 用户提出配置修改时，优先保存配置，再用该配置处理文档。
4. 用户只要求一次性临时调整时，可用 `--config-json` 或 `--set` 直接运行 `format`。
5. 目录输入默认递归；只有用户明确要求“只处理当前目录”时才加 `--no-recursive`。
6. macOS/Kylin/Linux 或 COM 不可用环境下，可以处理 `.doc/.wps` 的前提是 LibreOffice `soffice` 可用；LibreOffice 不可用时旧格式会跳过，不要承诺可转换自动编号。
7. 处理结束后必须提示用户检查自动编号所在标题和段落的转换效果，并提醒用户如启用了表格内容自动调整、数字和字母单独字体，应重点抽查版面。
