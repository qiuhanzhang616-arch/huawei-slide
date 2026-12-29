# Microsoft Office PowerPoint 操作

在任务工作目录中执行。PowerShell 示例以全局安装位置为例，移动技能后将 `$skill` 指向实际目录。使用 Python 3.9+ 和 lxml。若 `python` 不在 PATH，可用 Codex 自带解释器。渲染需 Windows 桌面版 Microsoft PowerPoint。

```powershell
$skill = Join-Path $HOME '.codex/skills/huawei-slide'
$tool = Join-Path $skill 'scripts/template.py'
$python = (Get-Command python -ErrorAction SilentlyContinue | Select-Object -First 1).Source
if (!$python) {
    $bin = (Get-Command pdftoppm -ErrorAction Stop).Source
    $python = Join-Path ($bin.Split('native\poppler')[0]) 'python\python.exe'
}
& $python -c "import lxml.etree"
& $python $tool plan 8 30 27 -o plan.json
```

## 按坐标填写

`plan` 按指定顺序选页，可重复。输出为 UTF-8 JSON 数组。每一项包含原页码 `page`、必填映射 `text`、只读提示 `objects` 和待删除图片 ID 数组 `remove_pictures`。

- 用 `objects` 找到对应元素。位置 `pt` 是左、上、宽、高，以 960 × 540 pt 画布为基准。组合内的坐标已折算，忽略旋转。表格坐标表示整张表。位置 `layout` 和字号 null 表示需检查继承值。原图是 1280 × 720 时坐标乘以 4/3。对象排列顺序与视觉顺序可能不同。
- 按每页的形状 ID 改写 `text`，表格键为 `形状ID.行.列`，行列从 1 起。多段文字逐段替换，保留数组长度。单段不用换行符。无内容时可显式填空字符串，再去掉多余项目符号和空框。不要全局替换同名占位词。
- `plan` 默认把第 8 页的图片 4 和 11 放入移除列表。需要原活动封面时改为 `[]`。保留背景 3。其他页默认保留所有图，逐张核查。清单不负责换图、自动缩字、调整布局或生成备注。
- 可省略整个 `objects`。请勿向清单添加无效操作字段。以下为可直接测试的最小清单。

```json
[
  {"page":8,"text":{"7":"交付质量评审","9":["自动化测试试点方案","研发与测试团队"]},"remove_pictures":["4","11"]},
  {"page":30,"text":{"2":"把上线前的集中验收拆到每次提交","19":"现状","20":"试点","21":"上线前集中排查","22":"提交时自动验证","23":["开发完成后统一提测","测试人员手动准备数据","发布当天汇总缺陷","出错后逐项定位变更"],"24":["每次提交触发关键用例","脚本自动准备测试数据","失败记录关联变更人","修复后自动重跑用例"],"18":"试点先覆盖登录和支付两条关键流程"}}
]
```

## 制作与验收

```powershell
& $python $tool build plan.json draft.pptx
& $python $tool audit draft.pptx
& (Join-Path $skill 'scripts/render-office.ps1') -Deck draft.pptx -OutputDirectory proof
```

1. 使用新的目标文件和导出目录。生成器复制所选页依赖的原生元素，清除原模板占位备注及旧文件属性。只处理内置模板，新稿需要另加来源和备注。编辑既有文稿时在 Office 中操作副本，保留用户备注。
2. 用 PowerPoint 的 `Presentations.Open` 打开工作副本后，按需更新图表、截图和备注。按位置与内容复核对象，组合图形递归查看 `GroupItems`。换图保持纵横比，图中数字、标签、遮罩随之更新。修改后另存为 PowerPoint 演示文稿格式。只关闭本次打开的文稿，勿退出用户已有的应用。
3. 对最终文件再跑 `audit` 和 `render-office.ps1`。前者报告潜在占位段落，命中时返回 1，需人工判断。后者核对微软程序路径与厂商，只读打开并逐页导出 PNG。若文件要求修复，先回查源元素与关系，再重建并验证。
4. 逐页检查导出图片，尤其是 8 的主副标题、9 的窄框、26 的浅灰大字、30 的小标签、表格最后一行和标注对位。核实文件在 PowerPoint 中可以选中文字、表格和图形。若设置或安装问题导致 Office 无法打开，记录具体限制，不用其他办公套件代替。
