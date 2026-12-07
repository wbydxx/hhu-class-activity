# hhu-class-activity · 班级活动材料生成技能

> 说一句话，出符合《公文格式设置规范》（GB/T 9704-2012）的班级活动材料：**活动前**一份可直接上交的策划书 `.docx`，**活动后**一段 ≤400 字的活动总结，**班委会前后**一份会议纪要 `.docx`。

这是一个 [WorkBuddy](https://www.workbuddy.cn) 技能包（Skill）。装进技能目录就能用，不用会写代码，也不用记命令——它会先问你几个问题，再动笔。

---

## 它能做什么

| 你说一句 | 它给你 |
| --- | --- |
| 「班级要办一场读书分享会，帮我做个策划方案」 | 九章策划书 `.docx`：封面、目录、页码、2 号方正小标宋标题、3 号仿宋正文，全部排好 |
| 「把上周那场读书分享会总结一下」 | 300–400 字总结，先事实后评价，直接贴进材料或群里 |
| 「班委会讨论完了，帮我出份会议纪要」 | 会议纪要 `.docx`：会议基本情况、议题、讨论情况、议定事项、任务分工 |

三件共用一份 `content.json` 作为事实源，活动名称、时间、地点、人数不用重复回忆。

## 三个不太一样的地方

**1. 它一题一题问，问过就不再问。**
一次只问一个问题，每题都给默认值（答不上来就回「默认」）。答案写进会话文件，档案里有的、上一份策划书写过的都不会再问。封面标识答一次就写回档案。

**2. 它挡得住半成品。**
答完问题先搭好九章骨架，每章标着「【待写】该写什么」。只要还有一章没填，生成就会被拦住并列出还差哪几章——不会交出一份印着「待写」字样的稿子。

**3. 校情全部外置，换班换校只改一个文件。**
学校、学院、班级、人数、校区、场地、报备平台只从 `class-profile.json` 读取。指令里、脚本里、示例里没有任何一所具体的学校。封面标识有六种选法，**默认只用校徽和校名**，不会把别的学校的院名印到你的封面上。

---

## 快速开始

### 1. 放到技能目录

```bash
git clone https://github.com/wbydxx/hhu-class-activity.git \
  ~/.workbuddy/skills/hhu-class-activity
```

Windows 上等价于把文件夹放到：

```
%USERPROFILE%\.workbuddy\skills\hhu-class-activity\
```

放好后重启对话，技能生效。

**不想用 git？** 在仓库页面点 `Code` → `Download ZIP`（直链：
`https://github.com/wbydxx/hhu-class-activity/archive/refs/heads/main.zip`）。
解压出来的文件夹叫 `hhu-class-activity-main`，**必须改名为 `hhu-class-activity`**
再放进技能目录，否则技能名对不上、装不进去。

### 2. 初始化班级档案（约 2 分钟）

在**你平时干活的那个文件夹**里执行：

```bash
python ~/.workbuddy/skills/hhu-class-activity/scripts/init_profile.py
```

会生成 `class-profile.json`，把所有 `{{...}}` 换成你们班的真实信息。只想先看效果：

```bash
python ~/.workbuddy/skills/hhu-class-activity/scripts/init_profile.py --from-example
```

### 3. 说一句话

```
帮我写一份「书香伴成长」读书分享会的策划书
```

它会先问几题（封面标识、活动名称、时间地点人数……），然后出稿。

### 4. 验收（确认这台机器能跑）

```bash
python ~/.workbuddy/skills/hhu-class-activity/scripts/selfcheck.py
```

出现「全部通过」即可，同时会在 `assets/demo/` 下留两份演示成品给你看效果。

---

## 交互流程

每一个阶段都走同一条路：

```bash
python scripts/flow.py status     # 看进度：档案就绪没有、答了几条、下一步做什么
python scripts/flow.py ask        # 问下一题（一次一题）
python scripts/flow.py answer title=读书分享会 time=11月20日   # 记账
python scripts/flow.py draft      # 用档案+答案生成九章骨架
python scripts/flow.py build      # 出 docx 并跑两道校验
python scripts/flow.py receipt    # 出回执卡：哪些是事实、哪些是假设、成品在哪
```

中途关掉对话不丢进度（记在工作目录的 `.activity-session.json`），回来跑 `status` 就能接上；要重来用 `flow.py reset`。

---

## 封面标识

| 变体 | 内容 | 说明 |
| --- | --- | --- |
| `school` **默认** | 校徽 + 校名 | 任何学校都能直接用 |
| `school-college` | 校徽 + 校名 + 学院名 | **内置图是本校素材，换校须自备图片** |
| `emblem` | 只有校徽 | 简洁的内部材料 |
| `name` | 只有校名 | 纯文字标识 |
| `none` | 不放图 | 封面只留文字 |
| `custom` | 自己的图片 | 档案里写路径 |

换图三种办法（见 `assets/logos/README.md`）：覆盖 `assets/logos/school.png`、档案里写 `custom` 路径、档案里设 `none`。图片缺失时封面自动留白，不会因为缺图停下不写稿。

> 仓库里的标识图以 base64 存在 `assets/logos/_b64/`，首次读取标识时自动还原为 png，clone 后可直接用。

---

## 目录结构

```
hhu-class-activity/
├── SKILL.md              技能主流程与交互契约（AI 读这个）
├── QUICKSTART.md         5 分钟上手
├── GUIDE.html            图文导览，浏览器打开
├── README.md             本文件
├── references/           档案字段、content.json 结构、各章写法、公文参数、评审自评
├── assets/               档案模板、内容示例、标识图、演示成品
└── scripts/
    ├── flow.py           交互编排：status / ask / answer / draft / build / receipt
    ├── session.py        会话状态，答过的不再问
    ├── intake.py         三套问题库与默认值
    ├── profile.py        档案加载与标识解析（校情唯一入口）
    ├── init_profile.py   初始化档案 + 环境探测
    ├── selfcheck.py      六步自检（含 17 项交互流程断言）
    ├── build_plan.py / hhu_docx.py    内容 JSON → docx 排版引擎
    ├── verify_docx.py / audit_spec.py 综合自检 / 公文八条审计
    └── fonts.py / pdf2png.py          字体回退 / 目检转图
```

## 依赖

- Python 3.8+
- `pip install python-docx Pillow`

字体（方正小标宋简体 / 仿宋_GB2312 / 楷体_GB2312）或 WPS 缺失时会显式降级：Word/WPS 自动替换相近字体，目录只画点线不写页码，文件本身仍合规。

## 自检与可复现

`scripts/selfcheck.py` 用一条命令跑完六步：

```
0/6 封面标识矩阵 → 1/6 生成策划书 → 2/6 综合自检 → 3/6 公文八条审计
→ 4/6 生成会议纪要 → 5/6 纪要体例自检 → 6/6 交互流程回归（17 项断言）
```

退出码 0 即全部通过。第 6 步会在临时目录里把「问—答—记—生成—回执」重跑一遍，断言必答项不能被默认糊过去、答过的不再问、占位没填不许出稿、两个阶段的内容文件不互相覆盖。

## 隐私

- 示例档案、示例内容全部虚构（「示例大学 / 2026级软件工程1班」），不含任何真实姓名与名单。
- 正文不写具体人员分工；纪要默认写职务不写姓名（`minutes.write_names = false`）。
- `committee` 字段默认留空，填真实名单前请自行确认使用范围。

## 许可

学生课程/竞赛作品，仅供班级活动材料使用。内置的学院组合标识为原学校素材，**其他学校请替换为自己的图片**。
