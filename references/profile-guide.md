# 班级档案说明

`class-profile.json` 是**所有校情与班级信息的唯一来源**。技能包里的「示例大学 / 2026级软件工程1班 / 教学楼A / 第二课堂平台 / ×××」全部是示例占位，不是默认值。换班级使用只改这份档案，不改脚本、不改指令。

## 一、档案放哪、怎么找

由 `scripts/profile.py` 按以下顺序查找，命中即返回：

1. 调用方显式传入的路径
2. 环境变量 `CLASS_PROFILE`
3. 当前工作目录下的 `class-profile.json`
4. 当前工作目录下的 `.class-profile.json`
5. 技能包内 `assets/class-profile.example.json`（示例兜底，`_is_example = true`）

推荐放在**使用者的工作目录**，不要改技能包内的示例文件——这样升级技能包时档案不会丢。

生成方式：

```bash
python scripts/init_profile.py                    # 空白模板
python scripts/init_profile.py --from-example    # 虚构示例值，便于先试跑
python scripts/init_profile.py --check           # 查看当前生效档案 + 本机环境
python scripts/init_profile.py --logo school     # 顺手定下封面标识
```

档案没填全时不用慌：`python scripts/intake.py --phase plan|summary|meeting` 会按档案现状列出「已经明确的」和「还要问的」，每轮最多 3 条，每条带默认值。

## 二、字段表

| 字段 | 类型 | 用途 | 示例值 |
| --- | --- | --- | --- |
| `school` | 字符串 | 学校全称，写作时引用 | 示例大学 |
| `college` | 字符串 | 学院简称 | 计算机学院 |
| `college_full` | 字符串 | 拼 `class_full_name` 的前缀 | 示例大学计算机学院 |
| `class_short` | 字符串 | 封面第一行短名；`build_plan.py` 的默认班级 | 2026级软件工程1班 |
| `class_name` | 字符串 | 交付文件命名前缀 | 26软工1班 |
| `organizer_suffix` | 字符串 | 主办单位后缀；不需要就留空 | 团支部 |
| `student_count` | 数字 | 背景与面向对象段落的人事实 | 34 |
| `campus` | 字符串 | 校区名 | 示例校区 |
| `address` | 字符串 | 校区地址 | 示例市示例路1号 |
| `default_venue` | 字符串 | 常用场地，流程里引用 | 教学楼A |
| `report_platform` | 字符串 | 报备 / 签到平台；没有就留空 | 第二课堂平台 |
| `credit_name` | 字符串 | 学时或学分名称；没有就留空 | 素质拓展学时 |
| `advisor_title` | 字符串 | 指导老师称谓 | 班导师 |
| `logo` | 对象 | 封面标识，见下节 | `{"variant": "school"}` |
| `logo_confirmed` | 布尔 | 使用者是否已确认过封面标识；`true` 后不再询问 | false |
| `minutes` | 对象 | 纪要偏好 `{"write_names": false}`：默认只写职务不写姓名 | 见下 |
| `fact_words` | 字符串数组 | 自检时列出、要求人工核对的校情词 | 见下 |
| `committee` | 数组 | 班委名单，**默认留空** | [] |
| `notes` | 字符串 | 给使用者的备注 | — |

脚本实际读取的字段：`build_plan.py` 取 `class_short`、`college_full`、`organizer_suffix`、`logo`；`verify_docx.py` 取 `fact_words`；`intake.py` 取上述全部并据缺失情况生成询问清单。其余字段供写作时引用。

## 三、封面标识 `logo`

默认 **`school`**：只有校徽和校名，任何学校拿去都能用，不会印着别人的学院名。

| 写法 | 含义 |
| --- | --- |
| `{"variant": "school"}` | 校徽 + 校名（默认） |
| `{"variant": "school-college"}` | 校徽 + 校名 + 学院名（内置图是本校素材，换校须自备） |
| `{"variant": "emblem"}` | 只有校徽 |
| `{"variant": "name"}` | 只有校名（书法字） |
| `{"variant": "none"}` | 不放图，封面纯文字 |
| `{"variant": "custom", "file": "我校标识.png"}` | 自己的图片；只写文件名时在 `assets/` 或 `assets/logos/` 下查找 |
| `{"width": 0.5}` | 覆盖宽度（占版心比例），一般不写 |

简写也认：写字符串 `"school"` 等价于 `{"variant":"school"}`；旧版的 `"logo_combo.png"` 会自动映射到 `school-college`。

图片缺失时封面自动留白并在回复里说明，**不会因为缺图失败**。

## 四、`minutes` 纪要偏好

```json
"minutes": {"write_names": false}
```

`false`（默认）：纪要里用「班长」「学习委员」这类职务，不出现姓名。改成 `true` 之前想清楚：纪要可能外发，姓名属于个人信息。

## 五、`fact_words` 怎么用

这些词「容易被凭印象编造」，自检会把成品里出现的词列出来，要求逐个与实际核对。填本校真实的楼名、平台名、学时名称；**没有的项目不要填**，避免自检误报。

```json
"fact_words": ["示例校区", "教学楼A", "第二课堂平台", "班导师", "班助", "素质拓展学时"]
```

对应原则：拿不准的楼名、平台名、学时数、指导老师姓名，先向使用者确认，或在正文里写通用表述并标注「按假设填写」。

## 六、换班 / 换校流程

1. 在工作目录重新执行 `python scripts/init_profile.py --force`，或手工复制 `assets/class-profile.template.json`。
2. 填完所有 `{{...}}` 占位符。
3. 定封面标识：默认 `school` 就是校徽 + 校名，不用换图；要用院名版或自备图，见 `assets/logos/README.md`。
4. 执行 `python scripts/selfcheck.py`，确认成品里不再出现上一所学校、上一个班级的字样，且默认封面没有院名。
5. 旧活动的 `content.json` 不复用（里面写着旧校情），新活动从示例重新写。

## 七、隐私与合规

- `committee` 默认留空，正文一律不写具体人名与分工，职责写「由班团组织统筹」。
- 不把全班名单、学号、联系方式、照片写进技能包或提交材料。
- 示例档案、示例内容均为虚构，人名位置用 `×××` 表示。
- 参赛作品须原创、内容健康合规、不涉密，且不在其他赛事重复投稿。
- 党团理论、会议精神、政策表述必须先查权威来源（新华社、人民网、官方发布），引用原文，不自行演绎；拿不准就标注「待核实」。
