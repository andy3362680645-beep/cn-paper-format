# Word/WPS 操作与验收

## 1. 读取和试改

优先使用本机办公软件或当前环境的文档工具。脚本使用 Python 3.9+ 与 lxml，工作目录放待处理副本和报告。命令里的 python 指环境提供的解释器，路径按实际技能根目录解析。不要在技能安装目录写论文、输出或测试数据。

```text
python <技能目录>/scripts/paper.py inspect "目标.docx" --out "原稿检查.json"
python <技能目录>/scripts/paper.py inspect "样文.docx" --out "样文检查.json"
python <技能目录>/scripts/paper.py apply "目标.docx" --plan "本次参数.json" --out "调整副本.docx"
python <技能目录>/scripts/paper.py inspect "调整副本.docx" --out "修改后检查.json"
```

- inspect 只读，默认每段预览 32 个字符。处理敏感文档可用 --preview 0，报告仍可能包含书签名，放本地。读取 body_paragraphs、body_tables、sections，三组编号分别从 1 起算。包括空段、图片段和分节段，按文档 XML 主体直接子节点计，表内段不占正文编号，控件内段、嵌套表和文本框需另查。每次结构变化后重新生成报告和编号。
- 字号字体候选按文档默认→段落样式及父样式→字符样式及父样式→直接属性粗查，按文字字符数计。bold_candidates 为粗体开关候选，inherit 表示未显式设定。主题映射、样式中粗体切换、脚本种类、编号定义、分散的域、兼容性选项和网格可能改变最终表现。页眉页脚还有继承、首页和奇偶页设置，链接按关系 ID 解析。不能凭原 XML 的第一处 sz、Normal 或报告候选宣布全稿合规。
- 原始缩进字段以 twip 或 1/100 字符计。检查 firstLineChars、hangingChars、leftChars、rightChars 及点值冲突。字段计数和 possible_broken_refs 为线索，拆分的域指令可能漏计。表格宽度预警用网格总宽和所在单栏节估算，未计边线、浮动位置、双面镜像、条件样式和自动挤压。估算未知显示 null。再次检查渲染版。
- 只有用户要求修改时才生成计划。下例针对一个**假定**首段为题名、12 至 16 和 19 段为正文、首表为 4 列单层数据表的文档。每次根据报告填写真实 sha256、编号和参数。修改范围可以只写 tables、paragraphs 或 sections 之一，无需用示例覆盖所有对象。每组中一个对象只能列一次，合并其修改项。

```json
{
  "sha256": "从原稿检查报告顶层复制64位摘要",
  "sections": [
    {"id": 1, "top": 25, "bottom": 25, "left": 30, "right": 25, "gutter": 0, "header": 15, "footer": 15}
  ],
  "paragraphs": [
    {"id": 1, "set": {"east": "黑体", "latin": "Times New Roman", "pt": 14, "align": "center", "first": 0, "before": 0, "after": 6, "keep_next": true}},
    {"id": "12-16,19", "set": {"east": "宋体", "latin": "Times New Roman", "pt": 12, "align": "both", "first": 24, "times": 1.5, "before": 0, "after": 0, "grid": false, "widow": true}}
  ],
  "tables": [
    {"id": 1, "headers": 1, "outer": 1.5, "inner": 0.75, "repeat": true, "cant_split": true, "clear_fill": true,
     "auto_height": true, "column_align": ["left", "left", "right", "right"], "widths_mm": [25, 40, 45, 44],
     "header_text": {"east": "黑体", "pt": 10.5, "bold": true, "align": "center", "first": 0, "times": 1.15, "before": 0, "after": 0},
     "body_text": {"east": "宋体", "pt": 10.5, "first": 0, "times": 1.15, "before": 0, "after": 0}}
  ]
}
```

- id 支持整数或逗号分隔的闭区间字符串。节边距、页眉页脚距边和列宽用 mm。段落 pt 为字体磅值，first 为首行缩进磅值，before、after 为磅，times 为倍数，exact 为固定磅值，两种行距不能并设。align 可选 left、center、right、both。bold、keep_next、keep_lines、page_before、widow、grid 接受 JSON 布尔值。未列段落属性不改。需改全篇默认样式、标题级别或编号时另用原生样式或 OOXML 处理，工具仅作选定段落的直接格式修改。跳过带字符样式、上下标和对象的特殊文字，必要时单独核对，不把编号字体当作普通文字。
- 最小三线表项只需 id、headers、outer、inner。headers 设 1。默认重复表头。outer 和 inner 是外线、表头分隔线磅值。clear_fill 仅在确认底纹无语义时设置 true。auto_height 去掉硬设行高。cant_split 禁止行内跨页，超长行不要使用。widths_mm 可省略，传入时列数应一致，含原有所有列。keep_table 只在确定短表可在一页放下时设 true，将除末行外的各行与下行同页，表前题注段另设 keep_next。长表使用续表规则。column_align 为表身逐列对齐数组，依次填 left、center、right、both 或 null，优先于 body_text 的 align。header_text、body_text 与 set 同义，仅在需改表中文字时指定。报告中 check_table_widths 是需复核的表序，不代表已自动修复。
- 工具只用于普通 Transitional DOCX。拒绝签名、文档保护、启用修订和部分复杂对象的直接修改。多层、合并、嵌套、带公式或绘图的表改用 [图表公式](objects.md) 中的方法。请勿为通过检查移除签名、修订或把公式转图片。脚本只改变 document.xml 并校验其他包部件，避免覆盖已有路径。它不生成封面、翻译、修改内容或负责最终排版引擎的页数计算。格式变更可能触发域结果重算，最终仍需验证。

## 2. 实施细节

- .doc、.wps 等先保留源文件，再通过兼容编辑器转副本检查。PDF 单独作为排版样本时能核页序、版心和视觉层级，通常无法反推 Word 内部的精确行距模式、段前后叠加及自动编号。只有 PDF 时优先找可编辑稿，需重建时说明损失并对照原页。LaTeX 以 cls、sty 和编译后的 PDF 为准，不套 DOCX 脚本。
- 映射标题 1、2、3 与多级列表。同一个编号定义关联各级，上级变化重启下级。检查 w:numPr、abstractNum、lvlText、suff、列表缩进、制表位与编号独立 rPr。无编号的摘要、参考文献和附录可使用专门大纲级别。不要把“目录”样式设成标题 1。原稿手工编号迁移前先核全部编号及引用，再移除已被自动编号取代的文字。
- 若 Word 字体对话框显示混合值，按语种、角色和字符区段查段落样式、字符样式与直接格式。中文 eastAsia、英文 ascii/hAnsi 和主题属性分别检查。用真正的段落/字符样式保留可维护性，避免覆盖内嵌强调。正文改小四时，首行两字应变成 24 pt。已有 21 pt 对应五号的两字。
- 常用字号转磅值为一号 26、小一 24、二号 22、小二 18、三号 16、小三 15、四号 14、小四 12、五号 10.5、小五 9、六号 7.5、小六 6.5。w:sz 用半磅，四号写 28，正文小四写 24。1 pt = 20 twip，1 inch = 1440 twip，1 cm ≈ 567 twip。字符缩进 2 字对应 firstLineChars 200。边线 sz 按 1/8 pt 另计。
- [OOXML 行距](https://learn.microsoft.com/zh-cn/dotnet/api/documentformat.openxml.wordprocessing.spacingbetweenlines.line?view=openxml-3.0.1)的 auto 按 240 分之一行计，单倍 240、1.25 倍 300、1.5 倍 360、双倍 480。exact 和 atLeast 按 twip 计，19.5 pt 固定行距为 390，22 pt 为 440。不能把 1.5 倍写成固定 18 pt。检查 snapToGrid、docGrid、contextualSpacing、beforeLines/afterLines 和自动段距。
- 需要单独编号时用下一页分节符。常见三节为无页码封面、罗马前置、阿拉伯正文。各页眉、页脚按默认、首页、偶数类型分别检查“链接到前一节”。先断开需要异化的链接，再删除封面页码，避免全篇同步消失。页脚用 PAGE 域。前置节 pgNumType 采用 upperRoman 或 lowerRoman，从 1 开始，正文 decimal 从 1 开始。横向表后续节保留连续编号，不能重新起 1。新章只换页时用段前分页，避免叠加分页符。双面右页起章排查必要的空白偶数页。
- 自动目录常用域代码 TOC \o "1-3" \h \z。不要把域代码当正文输入。用 TOC 1～3 样式控制缩进、右对齐和点引导符，制表位按所在版心计算。Word 菜单“引用 → 更新目录 → 更新整个目录”，章节和前置页稳定后再核对页码。图表和公式用 SEQ 与书签，正文交叉引用用 REF，指向页码用 PAGEREF。含章节号可配合 STYLEREF 和分章重启。已有外部链接、嵌入对象、宏或管理器引文时不要无差别刷新全部外部域。
- 只在本次创建的工作副本上执行更新。先保存当前结构，更新编号与内部交叉引用，再更新整个目录，重新分页，再更新页码，直到页数与对应关系稳定。Word 与 WPS 可能分页不同，以提交端校验。仅设置打开时更新或只改域代码都不能证明缓存正确。原生刷新不可用时尽量生成可靠的可见缓存，说明延后刷新和风险。

## 3. 交付检查清单

1. **原稿保护**。记录原稿与模板摘要值，另存后复查。比较正文段落、题名、两版摘要、数字和单位、表内数据、书目条目、图片数量与顺序、批注修订、公式和脚注。允许变化的项列明映射，比如图 2-1 改为图 1。不要只比较文件大小。
2. **结构**。检查标题层级是否跳级、重复编号、同名样式不一致、图表题注和正文引用是否双向一致。检查页眉页脚、首尾页、分节开始位置、图表清单、附录、文献、脚注和附带材料。章节标题、无编号标题及条目都应能按模板导航。
3. **页面**。用本地兼容编辑器或文档渲染工具生成预览，检查所有页面，逐项比对目录页码和所指标题。单独检查封面、首个罗马页、英文摘要、目录末页、正文第一页、横向节前后、每章首尾、所有图表跨页、最后一条文献及文末空白。区分物理页序、页脚显示与 PDF 页标签。
4. **故障**。查“错误! 未找到引用源”“未定义书签”“Error! Reference source not found”、孤立题注、图表重叠、窄列断字、公式截顶、页码重启、网格挤压、连续空段、链接断行、字形替换与页眉横线。发现问题后修复，刷新域，重新渲染受影响的全部后续页。
5. **报告**。告诉用户采用的文件与版本、覆盖或补足的数值、核过的页数和对象、仍需核实的学院要求或空栏。仅在实际完成时才报告“逐页核验”“所有引用匹配”等。只提交要求的结果。
