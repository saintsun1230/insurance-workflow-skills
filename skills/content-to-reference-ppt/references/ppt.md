# SOP 03：内容选页、单命令制作与实际验收

先看参考可见画面，再读对象。按本页判断、信息关系、容量选完整页型；用户已认可的页沿用。最难或最有代表性的一页先渲染检查，再在已有授权内扩套。用户未认可的候选不称已认可。

## 路径与依赖

先按包根`先读我.md`发现本机已有可用Python≥3.10，并核对本Skill下requirements.txt；不能假定`python`别名存在。渲染另需已安装LibreOffice及参考所用字体。已有环境优先；缺项报告具体停止位置，不自动全局安装。以下`/ABS/...`均为待核实替换的绝对路径占位；参考文件和plan也须由执行者准备，不是网页自动产物。

命令从工具包根目录执行。若从其他cwd运行，脚本、plan、输入及输出分别写清绝对路径；仅绝对化脚本不会改变其他参数的相对基准。`PPT_TASK_WORK`须是已存在的本次工作目录，输出使用尚不存在的新名称。

```sh
PPT_TASK_PYTHON="/ABS/已核验的python3"
PPT_TASK_PACKAGE="/ABS/解压后的包根目录"
PPT_TASK_WORK="/ABS/已存在的工作目录"
PPT_TASK_SOFFICE="/ABS/实际可执行的soffice"
cd "$PPT_TASK_PACKAGE"
"$PPT_TASK_PYTHON" content-to-reference-ppt/scripts/ppt_workflow.py inspect --source "$PPT_TASK_WORK/reference.pptx" --pages '1,2,3' --output "$PPT_TASK_WORK/objects.json"
"$PPT_TASK_PYTHON" content-to-reference-ppt/scripts/ppt_workflow.py validate --plan "$PPT_TASK_WORK/plan.json"
"$PPT_TASK_PYTHON" content-to-reference-ppt/scripts/ppt_workflow.py build --plan "$PPT_TASK_WORK/plan.json" --output "$PPT_TASK_WORK/delivery-v1" --soffice "$PPT_TASK_SOFFICE"
```

`plan.json`是输入制作计划；`artifact-manifest.json`是输出成品指纹清单，不要把两者混用。inspect只读原生对象，没有OCR，图片盖住的旧字仍可能被读出，必须结合预览判定。

## 计划由执行者准备

```json
{"version":1,"label":"本次用途","source":{"path":"reference.pptx","sha256":"实际inspect所得SHA256"},"slides":[{"source_page":1,"purpose":"本页帮助回答的问题","edits":[{"shape_path":[2],"shape_id":4,"paragraph":0,"run":0,"expected":"源run完整原句","text":"拟替换短句"}],"notes":"自然讲述、来源、必要说明","visible_required_terms":["正文必须有的准确片段"],"notes_required_terms":[]}]}
```

上例只解释字段，真实可执行示例见包根下`content-to-reference-ppt/examples/plan.json`。source.path相对plan文件所在目录解析。source_page从1开始，slides顺序就是输出顺序，可重复同一参考页；shape_path、paragraph、run从0开始。shape_path是索引路径，shape_id是对象ID，两者都必须真实匹配。expected必须等于完整run，不猜编号、不模糊替换。新text不含换行；新增段落/表格/图表/结构另作适配。

必要片段先从原材料设锁，再改写；不要从结果反抄锁制造通过。visible_required_terms只查原生文字片段，不证明可见或语义正确。notes可写完整讲述；省略notes则保留源页备注，必须检查是否适合分享。原表格/图表保留，本入口不支持按计划改其数据；此类需求转合适原生制作能力，不以截图代替。

validate整套预检源SHA、原句、页号、重复编辑、对象和必要片段；build再预检，在临时目录制作后独占发布新目录，同名拒绝，不留半套冒充成功。渲染缺依赖或失败即失败。基线与成品图完全不变但改了字，会记录可能改到隐藏文字的卡点，不得直接附全通过审稿。

## 容量保护

已认可页装不下：先删非必要解释，讲法进备注，必要数字/日期/对象/条件保留同页；仍装不下时交精炼短句、未能装入的条件、独立变更候选，原页保留。拆页/换页/缩字/移框不静默执行；已有明确授权按授权处理。尚未认可的新页可另选容量合适的完整参考。没有支持范围时交可查看的缺口，不称完成。

## 实际字体与审图

build产物包括editable.pptx、baseline.pptx、notes.json/md、PDF、逐页PNG、映射和程序证据。先实际逐页看图核内容、关键条件、对齐、换行、图层和骨架。再读取实际PDF字体：

```sh
"$PPT_TASK_PYTHON" content-to-reference-ppt/scripts/actual_pdf_fonts.py --pptx "$PPT_TASK_WORK/delivery-v1/editable.pptx" --pdf "$PPT_TASK_WORK/delivery-v1/preview/editable.pdf" --aliases content-to-reference-ppt/assets/font-aliases.json --output-dir "$PPT_TASK_WORK/font-review-v1"
```

读输出JSON的font_result，不能以退出0代替通过。verified只覆盖本次PDF可提取、可定位的非空白字符，需明确PPT源字体和字重；不证明收件人机器、缺glyph或视觉无乱码。主题继承、东亚字体未声明、符号、表格/图表、组变换/旋转、不可解码/配准失败或未核别名可为unknown；实际不匹配是mismatch，不降级掩盖。别名只含经字体内部字段核对的名称与指纹，不附字体文件，不靠名称相似补造映射。新机器需真实检查。

实际看完每页后，自行写review JSON，包含artifact_manifest_sha256、reviewer_type（AI/human/not_done）、reviewer_name、真实method、pages；每页含page、facts/overflow/fonts/style（pass/fail/unverified）、observations、evidence_image（preview/page-01.png等）。字体报告verified且范围可解释时才将对应fonts标pass；unknown为unverified，mismatch为fail，observations注明报告与范围。未做就写未核，不伪造真人身份。

```sh
"$PPT_TASK_PYTHON" content-to-reference-ppt/scripts/ppt_workflow.py attach-review --delivery "$PPT_TASK_WORK/delivery-v1" --review "$PPT_TASK_WORK/review.json"
```

记录绑定成品指纹，成品变化后不能套旧记录；新增独立字体报告放交付目录之外，审查说明记录其路径和SHA。attach-review不验证审阅者身份，也不自动打ZIP或外发。程序报告原始pending保留，另看有效review；有未核项时不能宣称全部通过。

## 原单页严格改字（可选）

已有稳定单页基线时，可继续用lib旧工具：

```sh
"$PPT_TASK_PYTHON" content-to-reference-ppt/scripts/lib/replace_text_preserve_style.py --baseline "$PPT_TASK_WORK/baseline.pptx" --plan "$PPT_TASK_WORK/strict-plan.json" --output "$PPT_TASK_WORK/edited.pptx"
"$PPT_TASK_PYTHON" content-to-reference-ppt/scripts/lib/check_frozen_layout.py --baseline "$PPT_TASK_WORK/baseline.pptx" --candidate "$PPT_TASK_WORK/edited.pptx" --output "$PPT_TASK_WORK/frozen.json"
"$PPT_TASK_PYTHON" content-to-reference-ppt/scripts/lib/render_preview.py --pptx "$PPT_TASK_WORK/edited.pptx" --outdir "$PPT_TASK_WORK/preview-v1" --soffice "$PPT_TASK_SOFFICE"
```

旧strict-plan使用baseline_sha256、slides[].page和edits；它与默认制作计划的source/source_page结构不同，不混传。新增备注部件要在冻结基线前明确初始化。只做改字不重新选风格。常规优先默认制作器，避免手工遗漏步骤。

## 交付范围

交可编辑PPT、预览、备注、来源、参考映射和实际检查结论。检查原生对象及源结构只是程序证据，兼容渲染不是PowerPoint/WPS GUI编辑播放实测。公开包只收明确白名单，不混失败稿、客户原件、内部品牌、付费全文、经营目标或字体。未知项如实保留。
