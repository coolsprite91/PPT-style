---
name: ppt-style-lab
version: 0.2.3
display_name: 个人PPT风格工坊
display_name_en: Personal Slide Style Lab
description: 面向普通职场人的个人 PPT 风格提炼与三层积木式生成工坊（V0.2.3）。支持从 1～N 份历史 PPT 中多信号合写预分诊、低负担提炼「L1 写稿场景 / L2 场景配套多框架与表达 / L3 多套真实母版皮肤（可绑定可独立）」三层活资产，并在日常按轻量双车道＋5 档口语化调用、支持临时参考融合、多轮人机交替手改时间线追踪，以及提炼完成回执教学与固定范式调用查询。当用户说“检查PPT-style是否就绪”“帮我建PPT风格工坊”“提炼我的PPT风格”“用我的风格写PPT/规划PPT/调排版”“怎么发起写PPT”或交回手改后的PPT时使用。
description_zh: 将个人 PPT 提炼沉淀为风格资产，供后续编写时直接复用。支持从不同场景、不同内容框架、不同视觉样式三个层面分别提炼与灵活搭配；也支持根据用户手动修改的定稿版本提取差异并持续学习，越用越懂用户。当用户经常做特定场景的 PPT、需要提炼或复用个人风格来规划/撰稿/排版/局部改页、希望快速将参考 PPT 或其中某部分复刻为自己的内容，或交回手改定稿沉淀偏好时使用。
description_en: Distills personal PPT decks into reusable style assets for future slide creation. Extracts and flexibly combines habits across three layers (presentation scenarios, content frameworks, and visual styles), and continuously learns from diffs in user-edited final decks to better match the user's preferences over time. Use when the user regularly creates PPTs for recurring scenarios, wants to extract or reuse their personal style for slide planning, drafting, layout, or partial edits, needs to quickly adapt a reference deck or specific slides into their own content, or returns a manually edited final deck to capture their preferences.
---

# PPT-style · 个人 PPT 风格提炼与分层生成工坊（V0.2.3）

**单一主技能常驻 ＋ 三层活资产自由排列组合**：电脑全局只装这一个技能（机读目录与标识名统一为小写 `ppt-style-lab`），同时服务“风格提炼建档”“日常 5 档写 PPT”“多轮手改进化”与“调用指南随时查”。全程按 C 端向导标准运行——**说人话、一步一动作、不抛黑话、绝不布置繁杂逐页人工填表**。

`<skill_dir>` 指本 `SKILL.md` 所在根目录；所有脚本调用默认使用真实 Python 3（先跑环境探针，自动避开 macOS 假桩与 Windows 应用商店空壳）。

---

## 3 秒验活握手口令（优先拦截，绝不糊弄）

当用户输入 **`检查 PPT-style 是否就绪`**、**`测试 PPT-style 安装成功了吗`** 或类似验活指令时：
1. 读取 `<skill_dir>/VERSION` 并运行 `<skill_dir>/scripts/workspace_manager.py status`（以及 `<skill_dir>/scripts/env_probe.py`）。
2. 回复**第一行必须严格按以下格式原样输出固定回执**：
   - `【PPT-style <VERSION> 已激活就绪 · 当前状态：<未建档 / 已启用档案：<档案名>>】`
3. 紧接着用 2 句话说明：① 本机读稿/写PPT组件是否齐备（若存在降级，按第一铁律第 2 条走三句话显式确认）；② 下一步建议（如“直接发一句 `帮我建 PPT 风格工坊` 并传 1 份以上 `.pptx` 即可开始，或问我 `怎么发起写 PPT` 查看口令”）。

---

## 第一铁律（开工必检，违反即停）

1. **首步环境探针（0 盲猜）**：任何流程开始前，先运行一次环境探针：
   ```bash
   python3 "<skill_dir>/scripts/env_probe.py"
   ```
   - 探针已自动实测避开 macOS Xcode 假桩与 Windows 应用商店空壳，并识别 Windows OneDrive 同步文档路径与跨平台安全字体。
2. **三句话显式降级确认（绝不静默降级）**：
   - 只要探测到任一降级条件（**一级轻装态**：缺 `python-pptx`；**二级沙箱态**：禁止写个人主目录；**三级纯对话态**：无可用 Python / 网页端 / 公司透明加密锁住文件），**严禁悄悄降级或直接硬干**，必须用以下三句话停下征求用户同意：
     1. **原因**：一句话说清卡在哪；
     2. **影响**：明说降级后什么还能用、什么功能会受限（例如“改为交付带排版说明的逐页文案稿”或“改用看图+PDF 纯对话提炼”）；
     3. **征求确认**：`请问你能接受先按这个降级效果继续吗？（A. 接受，直接继续 / B. 暂不继续，帮我按步骤补齐环境）`
   - 严禁在缺少 `python-pptx` 时手拼底层 XML 导致文件损坏。
3. **禁止将几十份全文塞入对话**：所有样本解析、聚类、同源折叠和比例统计必须在 `pptx_inspector.py` 与 `workspace_manager.py` 中本地算完，只把浓缩摘要与典型页码传给对话层。
4. **禁止对用户泄露出库细节**：重要回答必须先用 `output_guard.py check-reply` 核验——**严禁出现十六进制色号、脚本文件名、内部字段名或 XML 标签名**。
5. **安装备份隔离**：全局安装或升级时，旧备份一律移入 `~/.ppt-style/backups/`，严禁留在全局 `skills/` 同级目录下抢触发。

---

## 意图路由：先判断用户当前在做什么

### 路线 A｜建档提炼个人风格 / 追加新代表作
> 触发词：“建 PPT 风格工坊”“提炼我的 PPT 风格”“继续上次的风格建档”“我又写了几份好 PPT，帮我更新风格”。
- **必读手册**：`references/01-extract-wizard.md` & `references/03-communication-and-guardrails.md`
- **固定 6 步端到端向导（支持隔天新开窗口说“继续”断点接续）**：
  1. **工坊落点、收样与合写预分诊**：
     - **工坊落点规则**：用户未指定路径时，默认建在个人文档区（`env_probe` 自动识别 OneDrive 同步目录）`我的PPT风格工坊/`，不污染当前业务项目仓；**用户显式指定位置时 100% 尊重指定位置**（若在 Git 仓库内自动配好忽略清单并轻提醒；不可写则明说换路径）。给的是旧 PPT 文件夹默认只读引用；**用户在对话框手动上传的文件强制拷贝入库（`--from-upload`）**，防止临时缓存被清。
     - **多信号合写预分诊**：目录初筛用 `workspace_manager.py scan-dir --dir <目录>`，合写分组用 `pptx_inspector.py triage --path <文件或目录>`，拦截老式 `.ppt`/`.dps`/`.key`/`.odp` 及疑似透明加密文件（不卡整批）；自动分出**绿组（像纯个人）/ 黄组（疑似合写）/ 灰组（模板）**。黄组必须显式提醒防串味，让用户三选一：**A. 一键去掉暂不纳入（推荐） / B. 保留但报页码或关键词标出我的页 / C. 确认整份是我写的**。
  2. **纯 L3 视觉与母版摸底 ＋ 1 页纯皮肤预览先行**：
     - 用 `pptx_inspector.py scan` 分析画风，再用 `pptx_inspector.py extract-master` 逐份生成空白母版和色板。仅返回源文件引用时，不得将原稿当作空白母版。
     - **绝不混聊 L1/L2 内容**：每套主皮肤用 `pptx_builder.py build --mode preview` 生成 **1 页明确标为《纯视觉皮肤预览》的 `.pptx`**，只确认两件事：① 留哪几套母版皮肤；② 若旧稿存在小字号/贴边/框叠框等硬伤，选“按干净留白微调（推荐）还是照原样”。
  3. **三层积木核心对话（L1 场景 → L2 场景多框架 → L3 绑定关系，≤ 2 轮、每轮 ≤ 5 题）**：
     - 满足「出现率 ≥ 85% 且独立样本 ≥ 5 份」才列为免问确认卡（关末 ≤ 5 行，允许划掉旧公司习惯）。
     - **L1 写稿场景确认**：亮出聚类的主要场景（例会进展、项目复盘、方案评审、客户提案等），让用户确认、改名、合并或补充遗漏场景。
     - **L2 场景配套多框架（按置信度分层）**：一个场景可挂多套单页框架——高置信度自动拟纳入（一屏过目可划掉）；置信度一般亮出处供确认并**给出合理的框架微调建议**（原样收 / 按建议优化版收 / 不收）；偶发零散页默认忽略。
     - **L3 母版绑定 vs 独立解耦**：逐套皮肤确认是**默认绑定某些场景**，还是**保持独立随时切换**。
     - **核心轮答完必停分叉闸**：脚本返回 `CHECKPOINT_CORE_DONE` 与精确 **`remaining_optional_count`（及预计轮次）**，显式告知用户选「先开用，细节留日后改稿学（推荐）」还是「继续答完」。
  4. **三层组合试炼验收**：选一组常用搭配（L1 场景 + L2 框架 + L3 绑定母版），输出《三层风格体检卡》（≤ 10 条）、《迷你分页规划微卡》＋ 2～3 页试炼 `.pptx` 供改稿或口述验收。
  5. **脱敏入库 ＋ 完成回执教学（必发调用速查）**：
     - 先核对专名和路径，再用 `output_guard.py sanitize-rule` 检查日期和数值，脱敏后入库，刷新 `00-操作中心.md` 与 `03-我的PPT风格说明书.md`。
     - **强制动作**：调用 `workspace_manager.py usage-guide`，在建档完成回执里**简明扼要告诉用户“每种已提取场景怎么直接调用、5 档怎么发起、混搭和手改怎么用，以及随时问‘怎么发起写 PPT’可再查”**。
     - 若需确认全局安装，显式告知安装路径与“**必须新开一个对话窗口发送 `检查 PPT-style 是否就绪`**”，并附“查不到时的 4 步定向排查”引导。
  6. **增量更新**：新喂代表作按指纹只问增量变化。

### 路线 B｜日常 5 档口语化写 PPT & 参考融合 & 多轮手改时间线
> 触发词：“用我的风格写 PPT”“按我的 XX 场景做一套”“规划一下页数”“按大纲填内容”“一字不改重新排版”“在这份 PPT 里加/改几页”“按这个参考 PPT 来做”“我改好了”。
- **必读手册**：`references/02-writing-and-fusion.md` & `references/03-communication-and-guardrails.md`
- **每次生效首行硬规定**：先调用 `workspace_manager.py profile resolve-combo` 匹配场景、母版与轻量双车道建议（支持跨场景混搭），回复第一行必须亮出身份，例如：`【已按你的个人风格（<场景> · <皮肤名> · <快车道/标准道>）接管】`。
- **轻量双车道（与 5 档正交，绝不加填重型底账）**：
  - **快车道**：1～3 页且目标清晰、或档位 4（纯排版）/档位 5（局部改页）→ 开工合并一屏微卡（场景、页数、核心要点、皮肤）只停 **1 次**，确认后直接出稿；
  - **标准道**：4 页以上新整稿或逻辑尚未完全定型 → 按规划、内容、排版分步确认（用户口头要求快出或先出草稿时随时切快车道）。
- **5 档口语化输入追问（缺资料首行必报精确缺口数，档位 1/2/3 置顶 `0` 号逃生开关）**：
  - **档位 1（全套代写）**：口语问“给谁看、达成什么目的”＋“手头文档/要点/页数约束”；
  - **档位 2（只做页面规划）**：口语问“给谁看、讲清什么”＋“大概分哪几块（不用细数）”；
  - **档位 3（按大纲填内容）**：要“定好的逐页大纲”＋“每页素材或数字（纯观点/品牌页说明不硬卡口径）”；
  - **档位 4（定稿只美化排版）**：要“已分页定稿文字（未分页长文先问是否先切页）＋ 选哪套皮肤或参考”；执行双通道一字不改锁（数字/单位/符号零容忍，代码公式豁免）＋ 安全留白超载停机；
  - **档位 5（旧稿局部加/改页）**：要“原 PPT 文件 ＋ 在第几页后加几页或只改哪一页 ＋ 这几页内容”；每次 `patch` 只替换一页或只插入新页。多次修改时，每次另存、重新打开并核对页序，避免页面重复或丢失。
- **临时参考材料融合**：支持多份 `.pptx`/PDF/截图按层绑定（全套 / 只借视觉 / 只借结构）、主题自洽派生（借结构顺应参考色板留白）、剥离他司 Logo/页脚/旧数字，动笔前出 3～5 行融合结论且仅本轮生效。
- **多轮人机交替手改时间线（`revisions[]`）**：
  - AI 续改已有文档时，`pptx_builder.py` 自动继承原 `doc_id` 并在动工前补抓上一轮用户手改（`human_edit`），绝不吞掉前轮差异；
  - 用户说“我改好了”时调 `snapshot_diff.py diff --mode latest`（支持 `--mark-reviewed` 推进检查点不重复报）；项目最终收口提炼长期偏好时可调 `--mode cumulative_human` 汇总整条链上所有纯人工改动并剔除中间 AI 改动；系统自动前置过滤单次正文事实、配图素材与局部 1～2 处微调（默认仅归档），确认单仅呈交 **0～3 条**跨次可复用习惯候选并永远置顶 `0. 本次均为临时或本页专属调整，全部不记入长期风格`。

### 路线 C｜档案管理、多面具绑定、跳槽换壳与反悔重置
> 触发词：“修改上一题”“删除第 N 条习惯”“回滚版本”“恢复出厂”“把这套模板绑给月会场景”“保留写作习惯只换新公司模板”“导出风格包”。
- **必读手册**：`references/04-profile-schema-and-export.md`
- 调用 `workspace_manager.py` 的 `undo-last` 或 `profile`（`list / switch / split-mask / bind-mask / confirm-scenario / confirm-framework / resolve-combo / swap-visual-shell / delete-rule / rollback / reset / export-share`），变更前自动保存版本快照。

### 路线 D｜调用方式查询通道（固定 5 段范式）
> 触发词：“怎么发起写 PPT”“怎么调用我的风格”“有哪些口令”“怎么用 PPT-style”“查看调用指南”。
- **强制动作**：立即运行：
  ```bash
  python3 "<skill_dir>/scripts/workspace_manager.py" usage-guide
  ```
- 直接按其返回的固定 5 段结构输出（**`【你的 PPT 风格资产速览】` → `【按你的场景直接发起】` → `【日常 5 档怎么开口（按需点菜）】` → `【自由混搭与临时借参考】` → `【手改进化、反悔与随时查口令】`**），绝不临时拼凑漏段。

---

## 新开会话查不到技能时的 4 步定向排查 SOP

当用户安装后反馈“新开对话喊不出 PPT-style / 发了验活口令没反应”时，按当前客户端顺序排查：
1. **核对当前客户端真实加载目录**：对照用户客户端里任意一个**已经正常生效**的技能，反查该客户端实际读取的是哪个磁盘目录（如 `.agents/skills`、`.gemini/config/skills`、`.gemini/antigravity/skills`、`.claude/skills`、`.cursor/skills`、`.trae-cn/skills` 等）；
2. **检查目录规范与软链**：确认技能目录名为全小写 `ppt-style-lab`、`SKILL.md` 直接在 `ppt-style-lab/` 根下（未因解压 ZIP 多套一层目录），且对使用软链映射的目录已同步建好软链或实体副本；
3. **清理同级冲突残留**：检查同级目录是否留有旧版 `ppt-style`、`PPT-style` 或备份目录抢占触发（一律移至 `~/.ppt-style/backups/`）；
4. **验证重启/特殊加载入口**：提醒彻底重启客户端进程（部分客户端仅新开对话不刷新全局索引），或核对是否属于需走专属 Rules / 插件面板手动导入的客户端，摆正后重新发 `检查 PPT-style 是否就绪` 验活。
