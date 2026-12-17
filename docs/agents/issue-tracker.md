# Issue tracker：GitHub

本仓库的 issue 和任务要求存放在 GitHub Issues 中。所有操作使用 `gh` CLI。

## 约定

- 认证：运行前先 `gh auth status` 确认已登录，未登录时执行 `gh auth login`。个人访问令牌需要 `repo` 范围，令牌存在系统密钥环里，不写进仓库。
- 创建 issue：`gh issue create --title "..." --body-file body.md`。多行正文先写进文件再传入，不塞进命令行参数。
- AI 贡献标记：AI 提交的 issue 与 PR 标题以 `[AI Generated][<类型>]` 开头（类型是大写标签，如 `[FIX]`、`[DOCS]`）。AI 写的评论在最后一行加标记，语言跟正文一致，写明 harness 与模型：中文用 `> 本评论由 <Harness> 的 <模型> 完成。` 或 `> 本评论由 <Harness> 的 <模型> 辅助完成。`，英文用 `> Written by <Harness> using <model>.` 或 `> Drafted by <Harness> using <model>, edited by a human.`
- 读取 issue：`gh issue view <number> --json number,title,body,labels,comments,state,author,createdAt`，用 `jq` 过滤评论，同时获取标签和元数据。
- 列出 issue：`gh issue list --state open`，按需加 `--label`、`--state` 过滤。列表不带正文与评论，要哪条再按上一条读。
- 评论 issue：`gh issue comment <number> --body-file body.md`。
- 添加 / 移除标签：`gh issue edit <number> --add-label "..."` / `--remove-label "..."`
- 列出标签：`gh label list --limit 200`。
- 创建标签：`gh label create <名称> --color <六位十六进制色值> --description "<含义>"`。已有同名标签要改颜色或说明时加 `--force`。
- 关闭：`gh issue close <number> --comment "..."`

从 `git remote -v` 推断仓库，`gh` 在 clone 内运行时自动识别。

## issue / PR / 评论的格式

文字质量由注入 `AGENTS.md` 的写作要求管，本节管结构与流程。分类、标签与推进面板见下文各节，本节不重复。

### 提案先行

- 动手写代码之前先发 issue 提案，末尾写明是否已有可用实现，得到维护者回应再动手。错别字、修法唯一的明显 bug 等小改动可以直接提 PR。
- 发 issue 前先搜：文档、README、既有 issue 与 PR。已有答案或已有进行中的讨论，评论到既有帖子里，不发新帖。

### issue

- 标题说清对象和目的，不写方案。
- 正文三段：Problem 讲现状与问题，用文档、代码行、真实实例作证据，不写抽象抱怨。Proposal 讲打算怎么改，具体到可判断（关键参数与默认值、保守用户退回现状的开关、为什么安全），有多个选项时给推荐和理由。上下文列出相关的前序 issue、commit、ADR。
- 需要维护者决策的点单独列出（待决策），没写就视为没有。后续在 PR 里落地的，合并前回 issue 评论决策结果。决策记在 issue，不记在 PR 描述里。

### PR

- 创建：`gh pr create --title "..." --body-file body.md --base main`。
- 标题回应 issue 标题：解决哪个 issue，就用它的词说同一件事，不按实现手段另起名字。
- Closes 置顶，其后五段：Summary 一段话讲做了什么。Motivation 为什么值得做，呼应 issue 的 Problem。Changes 逐个文件讲改动点与动机。Why this is safe 说明不变量未动、退路与边界情况。Test plan 逐项报结果，只报事实（命令、数字、截图），既存失败标注 pre-existing。
- 与 issue 方案不一致的落法单独交代。对不上账的，`Closes` 改 `Refs`。

### 评论

- 按身份说话：维护者评审外部 PR 时给结论（我认可 / 需要改 / 此条撤回），不用商量式的口气，也不替对方解释动机。
- 先立主线再展开：先说这条 issue / PR 在解决什么问题，用文件职责与流程对账作支撑。修了什么，先讲因果再讲改法。
- 收尾简短闭环。靠分析说服，不靠篇幅。不用引号包裹术语，不用破折号，不用装饰性符号。
- 不代改他人提交的内容：别人的 issue 正文、PR 描述、评论有问题，以评论提出请作者自己改。维护者直接改的只有 PR 标题、标签、里程碑这类元数据。
- AI 生成的 issue、PR 与评论按“约定”一节的标记规则标识。

## CI 与检查

必需检查：无。

本仓库未配置 CI。仓库没有 `.github/workflows/` 配置，规则集为空，PR 上没有检查项需要等待。

## 合并约定

合并方式：`squash`。

`gh pr merge <number> --squash`、`--merge`、`--rebase` 与取值一一对应。squash 用 `--subject` 显式给出提交标题，用 `--body-file` 给出正文。省略 `--subject` 时平台拿 PR 标题当提交标题，标题里的 AI 标记就进了提交历史。

仓库设置：只允许 `squash`，合并后自动删除源分支。

## 分支规则

未配置。`main` 分支没有线上规则集，仓库也没有 `.github/rulesets/` 下的规则集文件。

## Pull request 作为分诊渠道

PR 作为请求渠道：否。

## 编号空间

GitHub 的 issue 与 PR 共用一个编号序列，`#42` 可能是其中任一。解析引用时运行 `gh api "repos/ouyangjiahong26/nudt-journal-latex/issues/42" --jq '.pull_request != null'`，结果为 `true` 的是 PR。不要按编号猜类型，也不要先猜一种再回退到另一种。

## 工作状态

本项目技能不读写看板或项目字段。工作状态用标签表达，状态流转见 `/triage` 的角色与流转规则。

## 产品验证

`qa-loop` 与 `issue-pipeline` 从这里取产品验证的方式。

- 证据形态：`命令产物`。
- 证据命令：`make pdf` 与 `make docx`，产物为 `main.pdf` 与 `main.docx`。

证据形态为 `命令产物` 时，验证评论写明所用命令、产物路径、提交 SHA。

## 当技能说“发布到 issue tracker”时

创建一个 GitHub issue。

## 当技能说“读取某个 issue”时

运行 `gh issue view <number> --json number,title,body,labels,comments,state,author,createdAt`。
