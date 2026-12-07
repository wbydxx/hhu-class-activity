---
name: hhu-class-activity
description: 把一场班级活动做成一整套符合《公文格式设置规范》（依据 GB/T 9704-2012）的 Word 材料：活动前出策划书，活动后出不超过 400 字的总结，班委会前后出会议纪要。按「问—答—记—生成—回执」五步推进：先一次只问一题、每题给默认值，答案写进会话文件，答过的不再重复问，最后给一张回执卡说明哪些是假设。学校、学院、班级、人数、校区、场地、报备平台等校情一律从 class-profile.json 读取，封面标识可在「只有校徽校名 / 加学院名 / 只有校徽 / 只有校名 / 不放图 / 自备图片」之间切换，换班换校只改档案。当用户说「写一份 XX 活动策划书 / 策划案」「班级要办 XX 做个方案」「按公文格式排成策划书」「帮我总结一下 XX 活动」「写份活动总结」「活动回顾 / 小结」「把会议记录整理成纪要」「做个班委会 / 筹备会纪要」时使用；用户说「接着上次的」「之前那个活动做到哪了」「继续填」也走本技能。也用于「初始化班级档案」「换个班级用」「改封面 logo」「自检这个技能能不能跑」。策划书与纪要只交付 .docx；总结只在对话里给文字，不生成文档、不生成 PDF。
agent_created: true
---

# 班级活动内容开发（策划书 · 总结 · 纪要）

把一场班级活动的前、中、后写成三份东西：**活动前**一份可直接上交的公文版 `.docx` 策划书，**活动后**一段 ≤400 字的活动总结文字，**班委会前后**一份会议纪要 `.docx`。三件共用同一份事实文件 `content.json`，不必重复回忆活动细节。

学校、学院、班级、人数、校区、场地、报备平台、封面标识，全部只从 `class-profile.json` 读取，**指令、脚本、示例里不写死任何一所学校或一个班级**。换人使用只需换档案，必要时换一张标识图。

> 适用边界：只做策划书、总结、纪要三件。活动通知、主持词、新闻稿、签到表、参赛材料属于后续期次。

## 一、意图路由

| 用户说什么 | 走哪条流程 | 交付什么 |
| --- | --- | --- |
| 「第一次用」「初始化」「换个班用」「填一下我们班信息」 | 第 0 步 | `class-profile.json` |
| 「封面要不要加学院名」「换个 logo」「标识用哪种」 | 第 0 步 + 标识规则 | 改档案里的 `logo` |
| 「写一份 XX 活动策划书 / 策划案 / 方案」「按公文格式排」 | 阶段 A | `.docx` 策划书 |
| 「总结一下 XX 活动」「写份活动总结」「活动回顾 / 小结」 | 阶段 B | ≤400 字文字，直接回复 |
| 「整理成会议纪要」「班委会 / 筹备会 / 总结会纪要」 | 阶段 C | `.docx` 纪要 |
| 「接着上次」「做到哪了」「继续填」 | `flow.py status` | 进度 + 下一步 |
| 「自检」「能不能跑」「验证一下」 | `scripts/selfcheck.py` | 自检报告 + 两份演示成品 |

判为总结时绝不调 `build_plan.py` 出文档；判为策划书或纪要时绝不只回一段文字。

## 二、交互契约（本技能最要紧的部分）

新使用者拿到的不是一堆命令，而是**被一步步问着走完**。以下五条是硬规则，任何阶段都适用：

1. **先问再写，一次只问一题。** 每次只把一个问题摆到用户面前，等他回答，再问下一个。不要一次抛五个问题——那是审问，不是协助。
2. **每题都带默认值。** 除「活动叫什么」「讨论了什么」这类没有默认可言的核心事实，其余都给一句「不说就按 X 写」，让用户可以一直回「默认」。
3. **答完立刻记账。** 用户说的每一句都要用 `answer` 落到会话文件；**答案不落盘等于没问**。下次再问同一件事，是最伤信任的失误。
4. **已经答过的绝不重问。** 档案里有的（班级、人数、场地、报备平台）不问；会话里答过的不问；上一阶段 `content.json` 里写明的不问。
5. **交付时给回执卡。** 说清三件事：用了哪些事实、哪几处是按默认填的、成品在哪。**按默认的项必须点名**，不能让用户以为自己确认过。

四件事永远不替用户决定、也不编：**活动名称与主题、讨论了什么、定了什么、实际到场情况**。问不出来就说「这项需要你给」，不要用「圆满成功」「气氛热烈」之类的话糊过去。

## 三、五步流程

每一个阶段都走同一条路，命令都在**使用者的工作目录**执行：

```bash
python scripts/flow.py status      # ① 看进度：档案是否就绪、已答几条、下一步做什么
python scripts/flow.py ask         # ② 问下一题（一次一题）
python scripts/flow.py answer title=读书分享会 time=11月20日   # ③ 记账
python scripts/flow.py draft       # ④ 用档案+答案生成 content.json 骨架
python scripts/flow.py build       # ⑤ 生成 docx 并跑两道校验
python scripts/flow.py receipt     # ⑥ 出回执卡，贴给用户
```

几个必须知道的行为：

- `status` 会直接告诉你「下一步该敲什么」，用户说「接着上次」时先跑它。
- `answer` 支持多项一起记，值写 `默认` 表示这一项按默认走（会标成假设）。必答项不给默认，写「默认」会被挡回来。
- `draft` 生成的是**骨架**：九章结构齐全，每章一句「【待写】…」说明该写什么。此时 `build` 会拒绝出稿并列出还差哪几章——**这是故意的**，避免交出带占位符的半成品。
- 答了「封面标识」会自动写回 `class-profile.json` 并置 `logo_confirmed`，之后不再问。
- 会话存在工作目录 `.activity-session.json`，中途退出不丢进度；要重来用 `flow.py reset`。

## 四、第 0 步：初始化班级档案（首次必做）

```bash
python scripts/init_profile.py                 # 空白模板，填本班信息
python scripts/init_profile.py --from-example  # 用虚构示例先试跑
python scripts/init_profile.py --check         # 看当前档案、标识、环境
python scripts/init_profile.py --logo school   # 顺手把封面标识定下来
```

档案查找顺序：显式路径 → 环境变量 `CLASS_PROFILE` → 工作目录 `class-profile.json` → 技能包内示例（兜底，标 `_is_example`）。字段含义见 `references/profile-guide.md`。

读到 `_is_example = true` 时先提醒使用者尚未初始化；**信息缺失就提问，不硬编**。

## 五、阶段 A：写策划书

```bash
python scripts/flow.py --phase plan status
python scripts/flow.py ask                      # 一轮一题，问到活动名、时间、标识、场地、人数、主办
python scripts/flow.py answer title=… time=…    # 边问边记
python scripts/flow.py draft                    # 出「活动名-content.json」骨架
python scripts/flow.py build                    # 出 docx + 综合自检 + 八条审计
python scripts/flow.py receipt
```

`draft` 之后**由你补正文**（这是 AI 的活，不是使用者的）：

- 字段与写法见 `references/schema.md`、`references/content-guide.md`；完整成品参照 `assets/example-plan.json`（九章 + 可行性与预算表）或 `assets/example-reading.json`。
- 全文 2500 字以上，必含「活动背景」「活动流程」「活动可行性分析」「注意事项」。
- 一级标题只写裸名称，脚本自动加「一、」；二级标题自带「（一）」且不跳级。
- 主办必须是本班；不写具体人员分工，职责写「由班团组织统筹」。
- 党团理论与近期实事先查权威来源（新华社、人民网、官方发布），引原文、不演绎。
- 骨架里所有「【待写…】」段落都要替换掉，`build` 才放行。

其他体例（非主流程）：`--layout plain` / `--style plan` / `--style academy`；`--pdf` 仅供本地目检，不进交付物。`plan` / `academy` 体例跳过 `audit_spec.py`。

交付：只推 `.docx`，附回执卡，说明共几页、哪些信息按假设填写、需要改哪几处。

## 六、阶段 B：写活动总结

```bash
python scripts/flow.py --phase summary ask
```

三条就够，且会**自动跳过**上一阶段 `content.json` 里已经写明的事实：

1. **活动按计划办成了吗？** 时间、地点、到场人数有没有变——变了必须改，不能照抄策划。
2. **有什么要补充的？** 临时调整、突发情况、同学反馈、做出的成果。这是唯一无法从策划书推出来的部分。
3. **要不要写具体数据、点名表扬？** 默认不点名，只写人数与整体反馈。

素材优先级：本次 `content.json` 的既定事实 → 用户补充（以用户说的为准）→ 都不清楚的用稳妥表述，并在文末标「此处按常规情况表述」。

写法：300–400 字；先事实（何时、何地、谁、办了什么、多少人）后评价（过程一两点、成效一两句、不足与下一步各一句）；不写具体钟点与无关人名；口吻平实，不用「圆满成功」「气氛热烈」这类套话。

**直接在回复里给一段文字，不生成 Word / PDF，不调用 `present_files`。** `flow.py build` 在 summary 阶段只会回一句「按口径不生成文档」，不要绕过它。

## 七、阶段 C：写会议纪要

```bash
python scripts/flow.py --phase meeting ask
python scripts/flow.py --phase meeting draft    # 出「活动名-minutes-content.json」
python scripts/flow.py --phase meeting build    # 纯公文，无封面无目录
python scripts/flow.py --phase meeting receipt
```

第一题永远是**「讨论了哪几件事，最后怎么定的」**（必答、无默认），因为这是纪要的主线，缺了就不是纪要。其余依次问：什么会、时间地点形式、主持记录与应到实到、任务分工、写不写真实姓名、发给谁。

`draft` 会把「时间地点形式」「主持记录出席」这两句人话自动拆进 `meeting_info`（补年份、算应到实到、把「无人请假」写成「无」）。**拆错的要改**：核对 `meeting_info` 每一行是否符合实际。

正文要点：`doc_type: meeting` 走纯公文；`gov_title` 写完整标题，过长用 `gov_title_lines` 断成两行；一级标题建议「会议议题 → 讨论情况 → 议定事项 → 任务分工 →（需进一步确认的事项）」；**「议定事项」是核心章节**，每条一件事、可执行可核对；讨论情况要分小节时先写 `h2`「（一）」再用 `list`。

纪要**不适用** `audit_spec.py`（那是策划书八条审计），校验只看 `verify_docx.py --doc-type meeting`。缺项（如请假名单）写「无」或「待补」，不留空。

## 八、闭环：三件共用一份事实

`content.json` 是一场活动的唯一事实源：

- 阶段 A 产出它 → 阶段 B 直接引用（时间、地点、人数、流程）；
- 阶段 C 的「议定事项」就是阶段 A 活动的依据，反过来改活动安排时两处同步；
- 纪要与策划书冲突时，以**实际执行**为准，并在总结里说明调整。

同一次活动只维护一份内容文件。用户没有 `content.json` 又要写总结/纪要时，先问活动名称、时间、地点、人数、流程这几项，不凭印象补写。

## 九、封面标识：默认只用校徽和校名

| 变体 | 内容 | 什么时候用 |
| --- | --- | --- |
| `school`（**默认**） | 校徽 + 校名 | 通用。任何学校都能直接用，不会把别人的院名印上去 |
| `school-college` | 校徽 + 校名 + 学院名 + 英文院名 | 本院材料；**内置图是本校素材，换学校必须自备图片** |
| `emblem` | 只有校徽 | 简洁的内部材料 |
| `name` | 只有校名 | 纯文字标识 |
| `none` | 不放图 | 封面只留文字 |
| `custom` | 用户自己的图片 | 档案里 `{"variant":"custom","file":"路径或文件名"}` |

处理规矩：

- **首次使用必须问一次**「封面要不要带学院名」，默认答「不带」。`flow.py answer logo=…` 会写回档案并置 `logo_confirmed=true`，之后不再问。
- 使用者选了 `school-college` 而档案不是本校时，提醒一句：内置院名图会串校，请他提供自己的图或用 `school`。
- 图片缺失、格式不认识时**封面自动留白不报错**，并在回复里说明「标识未找到，封面按纯文字出」。不要因为缺图就停下不写稿。
- 换图三种办法：覆盖 `assets/logos/school.png`（文件名不变最省事）、档案里写 `custom` 路径、档案里设 `none`。详见 `assets/logos/README.md`。

## 十、通用性与隐私硬规矩

- 所有校情只从 `class-profile.json` 取；指令、脚本、示例里的学校与班级名一律是「示例大学 / 2026级软件工程1班」这类占位，不是默认值。
- 脚本用 `__file__` 相对定位资源，解释器用 `sys.executable`；**不出现任何本机绝对路径**。
- 封面标识默认 `school`（只有校徽与校名）。内置的院名版是本校素材，**不得当成通用默认**。
- 正文不写具体人员分工与人名；纪要默认写职务不写姓名（`minutes.write_names` 为 `false`）。示例包不含任何真实个人信息；提交参赛作品前不得把名单、班委姓名、学号写进技能包。
- 字体（方正小标宋简体 / 仿宋_GB2312 / 楷体_GB2312）或 WPS / pywin32 缺失时显式降级：目录只画点线不写页码、字体由 Word/WPS 回退，并在回复里说明。
- 内容须原创、健康合规、不涉密，不在其他赛事重复投稿。

## 十一、资源索引

| 路径 | 用途 |
| --- | --- |
| `QUICKSTART.md` | 5 分钟上手说明 |
| `GUIDE.html` | 图文导览，浏览器打开即可看懂 |
| `references/profile-guide.md` | 档案字段（含 logo、minutes）、换班流程 |
| `references/schema.md` | `content.json` 字段（含 meeting_info） |
| `references/content-guide.md` | 各章写法与成品段落范本 |
| `references/format-spec.md` | 公文排版精确参数与规范条款对照 |
| `references/contest.md` | 赛道二要求、评审五维自评表、提交清单 |
| `assets/class-profile.template.json` | 空白档案模板 |
| `assets/class-profile.example.json` | 虚构示例档案（自检兜底） |
| `assets/example-plan.json` / `example-reading.json` | 策划书内容示例 |
| `assets/example-minutes.json` | 会议纪要内容示例 |
| `assets/logos/` | 四种内置标识 + 换图说明（README） |
| `assets/demo/` | 自检生成的策划书与纪要成品 |
| `scripts/flow.py` | **交互编排**：status / ask / answer / draft / build / receipt |
| `scripts/session.py` | 会话状态（`.activity-session.json`），答过的不再问 |
| `scripts/intake.py` | 问题库（plan / summary / meeting 三套问题与默认值） |
| `scripts/profile.py` | 档案加载与标识解析，校情唯一入口 |
| `scripts/init_profile.py` | 首次初始化 + 环境探测 + 定标识 |
| `scripts/selfcheck.py` | 六步自检（含 17 项交互流程断言） |
| `scripts/build_plan.py` / `hhu_docx.py` | 内容 JSON → docx 排版引擎 |
| `scripts/verify_docx.py` / `audit_spec.py` | 综合自检 / 公文八条审计 |
| `scripts/fonts.py` / `pdf2png.py` | 字体回退 / 目检转图 |

## 十二、验收口径

1. 干净机器按 `QUICKSTART.md` 能独立跑出：策划书 `.docx`、一段总结、纪要 `.docx`。
2. `python scripts/selfcheck.py` 退出码 0；策划书过 `verify_docx.py` 与 `audit_spec.py`，纪要过 `verify_docx.py --doc-type meeting`，交互流程 17 项断言全绿。
3. 换一份班级档案、按新档案重写内容后，成品里不再出现原班级、原学校字样；**默认封面上没有学院名**。
4. 交互上：必答项不能被「默认」糊过去；同一问题不会问第二遍；标识答一次即写回档案；占位未填不许出稿；三阶段内容文件互不覆盖。
5. `description` 用 20 句真实问法试过能稳定触发。
