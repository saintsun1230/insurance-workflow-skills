# SOP 01：一个内容单元

输入：原始材料、听众与场合、这一页帮助作的判断、必须保留的事实、参考课件。已有信息不重复补问。

|动作|产物|通过依据|失败出口|
|---|---|---|---|
|从原话确定一个问题|decision|对方能回答或拒绝的具体问题|多个问题拆单元，不从“促进转化”直接写文案|
|核对数字、对象、日期、条件|facts及内容锁|有原文出处，事实和推断分开|当前事实转SOP02，缺个体参数不补行业均值|
|找出材料新增的关系|insight及推断边界|说明这会改变哪个安排；本人有信息可核|只有情绪标签或常识口号则撤销结构|
|写标题和支撑短句|screen_title/lines/footer|一页一个主关系，必要条件同页可见|先减支线；已认可页仍放不下时列出缺口和变更候选，未认可新页再按容量选页|
|写自然讲述|speech|能解释短句，不伪造人物情节，不照念资料|比喻改变产品含义就换回真实问题|
|设置下一步和反例|next_action|可以继续，也可以暂缓或结束|已经安排好或拒绝者，不强挖需求|
|交给相应版式|reference_layout|信息关系、层级和容量匹配完整原页|没有合适原页时说明适配，不称完全复刻|

信息增量门槛：原来只看到什么，现在还应核对什么？本人用哪条信息能验证？对哪种人无须改变现状？回答不了，就不新增PPT页。

字数按听众、演讲方式和参考页容量决定；“一标题、少量短句”是起点，不是强行删定义、条件或表格的理由。公司业务目标放内部任务账，不写成客户必须购买的理由。

## 内容JSON

必填文本：`id,title,audience,input_text,decision,insight,inference_boundary,screen_title,speech,next_action,reference_layout`。id为1—40个英文字母、数字、下划线或短横。

必填列表：`facts`每项为`text/source`；`screen_lines`为非空句子；`must_keep`为准确片段，形式`{"text":"试行一周","where":"screen"}`，where取screen/speech/all。必要同页条件放`screen_footer`。语义审稿规则放`review_rules`，不要当作须逐字出现的锁。

先依据原始材料设锁，再改写；禁止从结果反抄锁后声称保真。关键词工具无法判定因果、适配与夸大，人工语义审稿不可省。

只做内容时，content_unit.py的prepare/audit/build仅使用Python标准库，不需要PPT依赖、LibreOffice或字体。先按包根说明发现实际可用的Python解释器，本包统一建议Python≥3.10，不假定存在`python`别名。以下`/ABS/...`均为待执行者核实替换的绝对路径占位；`raw.txt`须先有实际原始材料，工作父目录须存在，各输出使用新名。

```sh
PPT_TASK_PYTHON="/ABS/已核验的python3"
PPT_TASK_PACKAGE="/ABS/解压后的包根目录"
PPT_TASK_WORK="/ABS/已存在的工作目录"
cd "$PPT_TASK_PACKAGE"
"$PPT_TASK_PYTHON" content-to-reference-ppt/scripts/content_unit.py prepare "$PPT_TASK_WORK/raw.txt" --audience '实际听众' --decision '本页判断' --out "$PPT_TASK_WORK/task-v1.txt"
```

prepare只生成交给当前模型的任务；模型完成事实核对、精炼并保存内容JSON后，才能继续下面两步。不能把prepare成功当作已经写好内容。

```sh
"$PPT_TASK_PYTHON" content-to-reference-ppt/scripts/content_unit.py audit "$PPT_TASK_WORK/unit.json"
"$PPT_TASK_PYTHON" content-to-reference-ppt/scripts/content_unit.py build "$PPT_TASK_WORK/unit.json" --out "$PPT_TASK_WORK/content-v1"
```

从其他工作目录调用时，脚本也写为`"$PPT_TASK_PACKAGE/content-to-reference-ppt/scripts/content_unit.py"`，材料和输出继续使用已核实的绝对路径。build生成讲述稿和内容HTML，不直接生成PPT；脚本输出路径存在时会拒绝覆盖。语义、自然程度和客户理解仍需实际核对。
