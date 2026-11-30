# 从真实 Word 和 Excel 回读

使用 `scripts/readback.py` 读取已保存的 `.docx` 和 `.xlsx`。它不接收工程量模型，直接解析Office文件中的文字、单元格、合并信息及公式缓存，生成可交给 `reconcile.py --readback` 的标准化结果。模板不同，先检查真实结构，再配置layout，不能套用某个项目的行列位置。

## 命令顺序

```text
python -X utf8 scripts/readback.py inspect --word final.docx --excel final.xlsx --output office-inventory.json
python -X utf8 scripts/readback.py extract --word final.docx --excel final.xlsx --layout layout.json --output readback.json
python -X utf8 scripts/reconcile.py model.json --readback readback.json --output reconciliation-final.json
```

确认layout后，也可直接提取并核验：

```text
python -X utf8 scripts/reconcile.py model.json --word final.docx --excel final.xlsx --layout layout.json --readback-output readback.json --output reconciliation-final.json
```

一步命令中的`--word`、`--excel`、`--layout`须同时提供，不能与`--readback`并用。`--readback-output`可选，只用于直接读取模式；建议保留以便复查实际捕获内容。提取函数不接收model，先从Office文件生成观察结果，再与model核验。最终是否通过以核验报告及退出码为准，不以readback文件已生成作为通过依据。

`--out`和`--output`等价。inspect无需layout；extract必须提供layout。检查命令退出码及JSON中的错误，不能拿旧的成功文件继续验收。输出路径不得覆盖源Word、Excel或layout；最终核验的报告也不得覆盖模型、readback及其声明的源文件。

核验器当前只支持模型明确授权的`equal_adopted`台账模式及空日期策略；它不会把实际入、出库量强制改成相等。实际流水模式不受支持时会拒绝核验，不能改写原文件来迁就模式。所需模型字段见[data-model.md](data-model.md)。

旧式`.doc`、`.xls`须先用Word/WPS或Excel明确另存为现代格式，再核对转换版。重命名扩展名不是转换。加密文件、损坏包、未接受修订、嵌套表或图像所承载的数据，不应靠忽略问题继续提取；图片文字另做OCR和原图复核。最终验收仍检查实际打印页面。

## inspect 提供什么

Word清单包含源路径和SHA256、正文直接顶层表格、正文直接段落及issues。`table`、`row`、`cell`均从1开始；cell是XML里实际存在的物理单元格序号，**不是视觉列号，也不是grid_column**。另有grid_span、grid_column和vmerge信息。纵向合并的延续格不复制锚点值，不能把它当成新的独立数量。单元格原文字保留段落换行、run内换行、制表和超链接显示文字。

Excel清单包含工作表名、坐标、已保存的值、数据类型、数字格式、公式及缓存状态、合并区域和实际范围。缺失或空白单元格与零有区别；共享字符串、内联字符串、普通数值和日期型值分开表示。合并延续格不自动填入锚点内容。

先查看两个文件的issues及完整结构。Word存在issues会阻断提取。Excel在所选字段、声明空列及参与计算的公式依赖上发现issues时会失败；工作簿或工作表级问题也会影响该范围。检查范围外的单元格问题保留在`coverage.ledger.inspection_issues`中，不因它们直接否定已核字段，也不表示其他单元格已通过。inspect是读取，不会执行Excel重算、接受Word修订或修改源文件。

## layout 的边界

固定 `schema_version: "physical-materials-layout/1"`。顶层包含 `word`、`ledger`及可选 `text_normalization`。

layout可以写位置、稳定ID、工程关联、主材/机械分类、核算范围和提取规则。它不能写“观察到的”名称、规格、单位、数量、日期或这些字段的默认值；不能把model里的预期值塞进layout来替代读取。匹配失败应检查原文件和规则，不得回填模型值来制造一致。

选择器只能包含 `pattern`、`group`、`match`、`nullable`、`normalize`，Excel选择器另含 `column`。无pattern时直接读取整格。使用pattern时，默认必须恰好匹配一次；`group`默认1，也可用命名组或0；只有真实存在多个匹配且位置已核清时才用从1起的`match`。`nullable: true`允许捕获空内容为null，不允许把未匹配当作空。数字须捕获纯十进制数量，不含单位、千位逗号或说明文字。

文字规范化可选 `strip`（仅首尾空白，默认）、`collapse_whitespace`（内部空白折成一个空格）、`compact`（去掉所有空白）。最终对名称、规格、单位使用顶层策略，核验时预期值与观察值使用相同策略；如果该策略使模型中的不同材料组变成同一组，核验会拒绝。不要靠compact掩盖规格差别。规范化不做单位换算、同义词替换、量纲转换或规格推断。原始文字和捕获片段留在evidence中。

## Word 配置

`word.tables`为覆盖规则数组，每个真实顶层表格恰好一条：

```json
{"table": 1, "work_cell": 1, "material_cell": 2}
```

扫描该表每行的指定物理格，不按手填的最后数据行截断。横向合并造成物理格不足的标题或签字行会跳过对应位置；纵向合并延续格只有确实为空才跳过。规则必须覆盖所有实际表格。该覆盖检查只针对所声明的作业格、材料格与识别模式，不能代替对整张模板的完整人工识别。

默认通过“数量：/测算量：”识别作业格；每格只能有一个作业量。可用`word.work_quantity_pattern`调整识别模式。材料按每段起首“名称：”拆块，默认每块读取“名称、规格、数量及单位”；可用`word.material_start_pattern`调整。材料格出现数量却没有可识别名称会报错。

- `word.works`：每条含`id`、`source`，可带`fields`覆盖名称、数量或单位的选择器。source写`{"table":1,"row":2,"cell":1}`。
- `word.materials`：每条含`id`、`work_ids`、`kind`、`scope_key`、`source`及`block`。block是该实际材料格中从1起的材料块序号。只把这些身份/关联元数据放进layout，名称、规格、数量、单位从实际块内读取。
- `word.work_fields`、`word.material_fields`可统一覆盖各角色字段规则；单条记录的fields优先级最高。工程默认名称是第一行，可按模板用正则提取实际标题；不能为匹配原清单名而写一个常量替换观察文字。
- `word.date_fields`、`word.blank_fields`是`{id,source,selector}`数组。source也可用`{"paragraph":1}`定位正文直接段落。selector应捕获标签后真正的填写区域；有下划线等占位符时须先核清再排除，不能把已填内容裁掉。blank_fields提取时立即要求为空；date_fields留给最终核验按项目空日期策略检查。

works/materials映射必须与扫描发现的全部作业格和材料块一一对应，漏项、重复定位或多余映射均失败。正文段落定位主要用于日期/签字，不能绕过表格覆盖核验把工程量转移到模型提供的文字中。机械也要映射为`kind: "machine"`留在确认书，台账只对应主材。

模型的`works[].name`保留原清单名称。若正文标题经过授权优化，可在模型中另存`display_name`作为预期显示标题；回读仍从实际左栏取标题。模型可另存`display_text`作为预期完整左栏文字，核验器会与该格实际`text`比对。二者属于模型预期字段，不能放进layout充当观察值；未提供display_name时按原name核验，未提供display_text时不执行全文比对。

## Excel 配置

`ledger.sheet`填写真实工作表名；`first_data_row`是首个数据行。**没有截止行**：脚本扫描到库存清单实际max_row，防止末尾新增材料被静默漏掉。在已映射列及blank_columns均无值、无公式的行才视为空行；空日期列不导致有名称/数量的材料行被跳过。

`ledger.fields`至少含 `name`、`spec`、`unit`、`in_qty`、`out_qty`、`in_date`、`out_date`。每个字段的选择器包含大写列字母`column`，例如`{"column":"C","nullable":true}`。数量必须是实际数值格或空格，不能是文本“8个”、日期格式数值、Excel错误或非数值公式结果。日期按原格值读取，不能利用正则清空一个已经填写的日期。

规格与单位共用一格时，可以给spec和unit分别配置同一column及不同正则；不要把整格误认成规格，也不要根据模型补单位。例：真实单元格为两行“规格A”“单位：个”，用spec捕获第一部分、unit捕获第二部分。

`scope_key`是默认核算范围，必要时用`row_scopes`按实际Excel行号字符串覆盖，例如`{"12":"zone-b"}`。这只声明分组范围，不改变观察值。`blank_columns`是应为空的确认/签字列字母数组，非空值或公式均失败。所有选中字段、空栏及公式引用若指向合并延续格均拒绝，不能把锚点在检查区外的有字合并格误判为空。

尾部总计、注释或签字等非材料行确需排除时，用`skip_rows`给每个行号写明实际依据和原因；不能填大段范围来隐藏遗漏。新增尾部材料应被自动扫描并提取或触发核验失败。当前仅检查选定工作表的映射列、声明空列和这些显式排除，其他字段仍需人工审查。

可选映射`balance`与`opening_qty`。余额按`期初 + 入库 - 出库`核验；没有期初列时，只有真实明确的零期初决定才可设`zero_opening_authorized: true`。存在未知入/出/期初量时余额也必须未知，不可填一个假0。没有零期初授权不能省略期初值。

## 最小合成 layout

此例对应一张两列表：第1行为表头，第2行左格为“成品安装”及数量行、右格为一条材料三段；第3行两格分别为“审核日期：”“签字：”。台账第2行开始，A为名称、B含规格与“单位：”两行，C/D为数字入/出库量，E/F为日期，G为空签字列，H为余额。仅为说明schema，不对应任何真实项目；将位置与字段模式按实际inspect结果调整。

```json
{
  "schema_version": "physical-materials-layout/1",
  "text_normalization": "strip",
  "word": {
    "tables": [{"table": 1, "work_cell": 1, "material_cell": 2}],
    "works": [
      {"id": "W1", "source": {"table": 1, "row": 2, "cell": 1}}
    ],
    "materials": [
      {
        "id": "M1", "work_ids": ["W1"], "kind": "main", "scope_key": "zone-a",
        "source": {"table": 1, "row": 2, "cell": 2}, "block": 1
      }
    ],
    "date_fields": [
      {
        "id": "review_date", "source": {"table": 1, "row": 3, "cell": 1},
        "selector": {"pattern": "(?s)^审核日期[：:]\\s*(.*?)\\s*$", "nullable": true}
      }
    ],
    "blank_fields": [
      {
        "id": "signature", "source": {"table": 1, "row": 3, "cell": 2},
        "selector": {"pattern": "(?s)^签字[：:]\\s*(.*?)\\s*$", "nullable": true}
      }
    ]
  },
  "ledger": {
    "sheet": "材料台账",
    "first_data_row": 2,
    "scope_key": "zone-a",
    "skip_rows": {},
    "blank_columns": ["G"],
    "zero_opening_authorized": true,
    "fields": {
      "name": {"column": "A"},
      "spec": {"column": "B", "pattern": "(?s)^(.*?)\\s*\\n单位\\s*[：:]", "nullable": true},
      "unit": {"column": "B", "pattern": "(?m)^单位\\s*[：:]\\s*(.*?)\\s*$"},
      "in_qty": {"column": "C", "nullable": true},
      "out_qty": {"column": "D", "nullable": true},
      "in_date": {"column": "E"},
      "out_date": {"column": "F"},
      "balance": {"column": "H", "nullable": true}
    }
  }
}
```

例中的零期初授权只为展示已获决定时的字段，不是任何项目的默认。若实际没有余额列，删除balance映射和此授权；如果有期初列，映射opening_qty按实核验。

## 公式、来源与最终门槛

读取器不会启动Excel重算。映射的数值公式须已有保存缓存，且只能是同工作表单元格引用、常数、括号与`+ - * /`的本地算术。程序用Decimal独立计算再核对缓存，缓存过期或不等、缺缓存、循环引用、除零、跨表/外链引用、函数及其他不支持表达式均失败；不能将缓存存在等同于计算正确。共享公式的空表达式延续等不能直接独立解释时也不得假通过。遇到缺缓存应在Office中重算并保存，再重新inspect和extract；不支持的公式必须另行核验或明确扩展支持。

输出readback保存真实Word/Excel的SHA256、layout的SHA256、字段原文、正则捕获范围、单元格位置、公式/缓存证据及扫描覆盖统计。最终`reconcile --readback`重新核对源文件hash；源文件任何修改后，旧readback应失效并重新提取。不要手改hash来复用旧观察值。

确认书结果同时保留每条记录的整格`text`。配置模型的`display_text`后可自动核对完整左栏；字段数量相等不能证明工序、部位、尺寸及范围未丢。即使全文比对通过，签章真实性、证据归属、图片识别及最终Word/Excel打印页面仍需单独审查。

`artifact_verified=true`只表示所支持字段、覆盖检查和源hash通过，不意味着资料已正式签认或数量已齐全。结合`complete`和待核项判断交付状态；原始工程量或未知量不得为使脚本通过而改写。
