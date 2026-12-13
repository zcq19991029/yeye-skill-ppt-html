# powerpoint-live-builder · 可编辑教学 PPT 制作、原生动画与现场搭建演示助手

> 一站式打造高质量、全对象可编辑的教学与备课 PowerPoint 课件（`.pptx`）：覆盖教学目标与学情设计、AI 教学插图生成、精准取色羽化融底、原生点击逐项显现动画、Office 渲染验收、可选的「从空白画布到成品」PowerPoint 现场搭建演示，以及 PPT 内嵌交互式 HTML 课件的防踩坑兼容规范。

---

## 一、适用场景与解决的痛点

用普通 AI 做教学 PPT 或课堂交互课件，经常遇到这 3 个令人头疼的问题：

1. **AI 生成的 PPT 要么像“大字报”，要么整页贴图根本改不了字**
   - **真实场景**：准备公开课、试讲或日常授课课件，AI 生成的页面文字溢出、版式杂乱，或者直接把整页渲染成图片塞进 PPT，老师想改一个公式或标题都改不了。
   - **本 Skill 解法**：坚持**全对象可编辑**（文字、形状、公式、图片全部原生可编辑），先做教学设计与知识点排序，再用脚本对插图做真实像素采样与边缘羽化融底（绝不靠肉眼猜色），并逐页渲染检查溢出。

2. **缺少“板书式”逐项点击显现动画，或想做现场搭建演示不知道怎么自动化**
   - **真实场景**：上课讲推导过程时，希望按“情境问题 → 图示 → 推导步骤 → 结论 → 练习”的顺序点击鼠标一步步出现，手动给几十页加动画太耗时；或者需要在汇报时演示 PowerPoint 从空白页自动搭建出整套课件。
   - **本 Skill 解法**：内置 Windows（PowerPoint COM/PowerShell）与 macOS（AppleScript）跨平台自动化脚本，自动按教学逻辑添加克制的 `0.35–0.5s` 点击淡入动画并校验 XML 时序；当用户明确要求演示时，另存 `-现场搭建演示.pptx` 副本，在真实 PowerPoint 窗口中逐层还原搭建过程。

3. **把交互式 HTML 课件嵌进 PPT 放映页，一上课就白屏、弹窗卡死、下拉框点不开**
   - **真实场景**：在 PPT 里用 WebView2 / LiveWeb 嵌入 HTML 仿真实验，结果 `alert()` 抢走焦点切出全屏、原生 `<select>` 被放映层遮挡、教室断网导致外链 CDN 加载失败。
   - **本 Skill 解法**：内置完整的**《PPT 内嵌交互式 HTML 兼容规范》**，严禁原生弹窗/裸 `<select>`/外链 CDN，直接提供开箱即用的纯 DOM 异步模态框（`uiAlert`/`uiConfirm`/`uiPrompt`）与自定义下拉框（`.csel`）模板，并附交付前一键正则自检命令。

---

## 二、核心能力与执行流程

本 Skill 默认**只产出成品文件、不擅自弹窗演示**，完整工作流共 6 步：

1. **教学需求确认与课程规划**
   - 核对学科主题、学情层次、课时长度、教学重难点、页数、视觉风格与动画偏好（不虚构学校信息，不照搬示例模板）。
   - 参考 `references/teaching-workflow.md` 梳理「目标 → 导入 → 知识建构 → 例题/实操 → 总结 → 练习」结构。
2. **定制教学插图与精准羽化融底**
   - 在需要直观图示的页面生成原创教学插图；
   - 使用 `scripts/sample-and-feather.sh` 对插图边缘像素进行真实采样与透明羽化，使其自然融入页面背景，不留生硬白框。
3. **生成全可编辑 `.pptx` 与逐页渲染质检**
   - 统一幻灯片尺寸、页边距、视觉层级与品牌配色；
   - 渲染每一页并执行溢出检查与 Office 工具校验。
4. **跨平台添加原生点击显现动画**
   - **Windows + Microsoft PowerPoint**：调用 `scripts/powerpoint-windows.ps1`（COM 对象模型）；
   - **macOS + Microsoft PowerPoint**：调用 `scripts/add-animations-macos.applescript`；
   - 交付前检查所有幻灯片 XML，确保动画时序真实写入。
5. **可选：真实 PowerPoint 现场搭建演示**
   - 仅在用户**明确要求演示**时触发：保留正常成品文件，另建 `-现场搭建演示.pptx` 副本，在 Microsoft PowerPoint 前台从空白画布按图层顺序逐页显现搭建。
6. **附带：PPT 内嵌交互式 HTML 课件开发与自检**
   - 若任务涉及制作嵌入 PPT 的交互式 HTML 课件，自动套用纯 DOM 组件、16:9 宽屏无滚动条适配、离线单文件要求，并在交付前跑正则扫描确保零原生弹窗/裸 `<select>`/外链 CDN。

---

## 三、触发口令与真实对话示例

你可以直接复制下面的模板发给 AI：

### 示例 1：制作一套带点击显现动画的可编辑教学 PPT
```text
请使用 $powerpoint-live-builder。
请帮我制作一套面向高职机电一年级学生的《三相异步电动机正反转控制》45 分钟公开课 PPT，共 12 页左右，风格清爽现代。
要求：所有文字和图形完全可编辑，重点电路原理页配清晰教学插图，并加上按讲解顺序点击显现的原生 PowerPoint 动画。先只生成文件，不需要打开演示。
```

### 示例 2：在 Microsoft PowerPoint 里做「从空白到成品」现场搭建演示
```text
请使用 $powerpoint-live-builder。
刚才那套《三相异步电动机正反转控制.pptx》我很满意。现在请帮我准备一份现场搭建演示副本，并在 Microsoft PowerPoint 前台演示一遍从空白画布逐层搭建的效果。
```

### 示例 3：制作可安全嵌入 PPT 放映页的离线交互式 HTML 课件
```text
请使用 $powerpoint-live-builder。
请帮我做一个要嵌入 PowerPoint 16:9 放映页的《欧姆定律交互仿真实验》单文件 HTML 课件。
要求严格遵守 PPT 内嵌 HTML 兼容规范：纯离线无 CDN、不能用原生 alert/select、适配触屏一体机，交付前帮我跑完正则自检。
```

---

## 四、目录结构说明

```text
powerpoint-live-builder/
├── SKILL.md                                # 核心指令：教学 PPT 工作流、动画默认规范、平台路由与 PPT 内嵌 HTML 兼容规范
├── README.md                               # 本使用说明文档
├── agents/
│   └── openai.yaml                         # Agent 配置声明
├── references/
│   ├── teaching-workflow.md                # 通用备课结构与课堂教学质量检查清单
│   ├── visual-quality.md                   # 插图背景采样、羽化融底、版面层级与视觉 QA 规则
│   ├── live-demonstration.md               # 仅输出模式 vs 现场搭建演示的安全边界与演示顺序
│   └── platform-automation.md              # macOS AppleScript 与 Windows PowerPoint COM 自动化对照说明
└── scripts/
    ├── powerpoint-windows.ps1              # Windows 端：通过 PowerPoint COM 添加原生动画或执行现场演示
    ├── add-animations-macos.applescript    # macOS 端：为无动画课件批量添加点击淡入效果
    ├── live-reveal-macos.sh                # macOS 端：生成演示副本并在 PowerPoint 中逐层显现
    └── sample-and-feather.sh               # 插图处理：精准采样背景色并生成边缘羽化透明 PNG
```

---

## 五、安装与更新方式

- **推荐方式（一键安装与更新）**：在 Orca 中打开侧边栏插件 **「夜夜 Agent 工作台 → Skill 管家」**，搜索 `powerpoint-live-builder` 一键安装或拉取最新版本。
- **唯一最新标准（SSOT）**：本 GitHub 仓库为 `powerpoint-live-builder` 的唯一权威源（Single Source of Truth）。所有工作流规范、自动化脚本与兼容模板均以本仓库 `main` 分支为准。
