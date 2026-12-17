# PPT 逐屏讲稿

一个给 Codex 使用的中文技能。上传演示文稿后，让 Codex 逐页写出可以直接照读的台词，并把操作提示和台词分开。适用于首次录课、培训、答辩和工作汇报。

## 怎么用

在 Codex 里附上课件，输入下面这句话。

> 请用 $ppt-speaker-script 给这份 PPT 写完整逐字稿。我第一次给学员讲，计划讲 25 分钟。告诉我每次按键后讲什么，视频开始和结束时怎么接，另外给我可选的拓展讲解。

拿到稿子后可以继续说“第三页提问太快了，留点时间再给答案”。技能先修这份稿，再判断是否有值得长期保留的偏好。新增、修改、删除都要逐条询问。只说“这次这样改”，不会将这条意见存为长期规则。

## 成品

- Word 逐屏讲稿，分别标出屏幕原文、操作、照读词、停顿、选讲和过渡。
- 离线 HTML 提词器，可以跳页、调整字号、逐步前进或返回。与放映软件各自控制。
- 主讲时长估算包含明确标注的停顿。媒体播放、选讲和现场互动另计。

[查看虚构的课堂和汇报样例](skills/ppt-speaker-script/references/writing.md) · [了解审批流程](skills/ppt-speaker-script/references/approval.md)

## 安装

把本仓库中 [skills/ppt-speaker-script](skills/ppt-speaker-script) 整个文件夹放进 `$CODEX_HOME/skills/`。未设置 CODEX_HOME 时放进 `~/.codex/skills/`。在新会话中使用 `$ppt-speaker-script`。已安装的副本请先核对版本。

需要 Python 3.11 或更新版本。Word 导出依赖 python-docx，若当前运行时没有这个库，在所用 Python 环境运行 `python -m pip install python-docx`。在仓库根目录执行 `python -m unittest discover -s tests -v` 可以用虚构数据跑自检。

## 能力边界与数据

Codex 负责理解课件、撰写台词、核实反馈和询问授权。脚本负责解析 PPTX、核对步骤与文字、管理经确认的个人规则及生成文档。PDF、截图、图片艺术字、复杂触发器和段落级动画需要结合页面画面人工复核。提取结果无法替代实际放映。

脚本不会把文件上传到 GitHub。请将个人课件、工作文件、成品、个人规则放在仓库以外。个人规则默认保存在本机 Codex 个人目录，新安装时为空。确认码用于防止预览后内容被替换，聊天中的授权由执行技能的助手核实。技能没有后台训练、自动修改源代码或自动发布功能。
