# 保险人的 AI 工作流

给做保险的同行。拿到一段需求、几页资料，先弄清这次要跟对方讲什么，再整理成一页能讲的材料。需要做 PPT 时，可以接着用参考课件制作可编辑的版本。

## 可以先试什么

| 手头有的材料 | 可以做什么 | 会拿到什么 |
| --- | --- | --- |
| 一段已脱敏的需求或获准使用的资料 | 提炼一页讲解 | 上屏短句、口头讲法、原材料依据和待核项 |
| 已核材料和有权使用的参考课件 | 制作一页可编辑的讲解 PPT | PPTX、预览、讲述备注和来源 |
| 已确认的 PPT 和明确的修改要求 | 按原版式改指定文字 | 修改后的 PPTX 和核对结果 |

以上三种做法共用一个 Skill：[从内容到参考风格 PPT](skills/content-to-reference-ppt/SKILL.md)。

## 跑一遍示例

1. 下载或解压整个目录，在 Codex 中打开它。
2. 复制下面这段话。示例用的是原创模拟材料，可以直接试。

> 请先读 `skills/content-to-reference-ppt/SKILL.md`，再用 `examples/retirement-money/input.md` 做一页讲解。听众是正在考虑养老资金安排的家庭。请帮助这个家庭说清两笔钱各自什么时候要用，保留“两年内”和“八年后”这两个条件。给我一页短句、一段口头讲法和还要问清的问题。只做内容，交 Markdown。

3. 对照[这份讲解样稿](examples/retirement-money/expected.md)。表达可以不同，核对两笔钱的用途和时间有没有串，材料里缺的信息有没有原样留成问题。

只在对话中整理 Markdown，能读取本目录的 Codex 就可以开始。需要输出 HTML 卡片时，可让 Codex 把整理结果保存为内容单元 JSON，再用 Python 3.10 或更新版本运行下列命令，复现这份示例的导出结果。

```sh
python3 skills/content-to-reference-ppt/scripts/content_unit.py audit examples/retirement-money/content-unit.json
python3 skills/content-to-reference-ppt/scripts/content_unit.py build examples/retirement-money/content-unit.json --out retirement-money-demo
```

从仓库根目录运行。第二条命令会在新目录 `retirement-money-demo` 中输出 HTML 卡片、Markdown 和检查记录。再次运行时请换一个未使用的输出目录名。

## 需要做成 PPT 时

把已核资料、听众、用途和获准使用的参考 PPT 一起交给 Codex。先做一页代表页，打开预览核对关键内容，再扩成整套。PPT 流程需要 [Python 依赖](skills/content-to-reference-ppt/requirements.txt)、LibreOffice 和参考页所用的字体。目录内有原创参考和一个改字示例，见[制作说明](skills/content-to-reference-ppt/references/ppt.md)。

用自己的材料时，先去掉可识别客户身份的信息。涉及产品责任、费用、领取或利益演示，请回到当前适用的官方资料，分别交代保证利益和非保证演示，并在发给客户前人工核对。
