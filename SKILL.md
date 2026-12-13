---
name: ppt-html
description: 制作高质量可编辑教学与备课 PPTX 课件：含学习目标、学情分析、知识点编排、AI 教学插图与羽化融底、分步板书动效、Office 校验及本地实时演示。
---

# PPT 交互式教学课件构建（ppt-html）

先完整生成 `.pptx` 成品并校验通过，再为其添加原生 PowerPoint 逐条显现动画；现场逐步搭建演示作为单独可选模式，默认不主动打开软件。

本技能面向各学科教学场景（数学、机电、自动化、语言、职教、理工、软件与职业培训等），不预设学科、学校、配色、页数或黑板风格，除非用户明确指定。

## 核心铁律

- 若缺少关键教学信息（学科/主题、学情层次、课时、学习目标、重难点、页数、视觉风格、动画方式），先向用户确认，严禁编造学校事实或教学要求。
- 默认仅输出成品文件，除非用户明确要求现场演示，否则不主动拉起 PowerPoint 窗口。
- 若用户明确要求现场搭建演示，在真实 Microsoft PowerPoint 前台按图层顺序逐页逐步显现元素，并单独保存 `-现场搭建演示.pptx` 副本，保留正常交付版不受影响。
- 优先使用 Microsoft PowerPoint；WPS macOS 缺乏可靠的外部动画/对象模型，不承诺同等自动化能力。
- 保留可编辑文字、图形、公式与图片，严禁把整页幻灯片拍平为截图。

## 执行流程

1. 加载演示文稿生成能力，按标准渲染与校验流程执行。
2. 完整阅读教学源材料并做好备课规划（参考 `references/teaching-workflow.md`）。
3. 需要教学插图辅助理解时，使用生图能力生成原创教学配图。
4. 独立输出 `.pptx` 文件，统一页面尺寸、视觉层级、边距与品牌强调色。
5. 按 `references/visual-quality.md` 的精确采样与羽化融底步骤处理插图，禁止肉眼凭感觉取色。
6. 逐页渲染检查排版、执行文字溢出测试，并在具备 Office 工具时完成 `.pptx` 校验。
7. 使用 `scripts/` 中对应平台的脚本添加原生点击显现动画。
8. 交付前确认所有幻灯片 XML 均已包含动画时序节点。
9. 仅当用户明确要求现场演示时，再阅读 `references/live-demonstration.md` 并执行平台演示脚本。

## 动画默认规范

- 保持全页背景、固定页眉、页码与页脚常显；其余内容按教学逻辑顺序（情境导入 → 前置知识 → 图示证据 → 标注 → 推导 → 结论 → 练习）分步显现。
- 使用克制的淡入动画（`0.35–0.5 秒`），默认单击触发；仅当用户要求自动播放时改为「上一动画之后」并设置合理延迟。
- 逻辑上属于同一标签的装饰边框与文字应组合或连续显现，避免零碎闪烁。

## 平台脚本路由

- **Windows + Microsoft PowerPoint**：使用 `scripts/powerpoint-windows.ps1`（调用 PowerPoint COM 对象模型）。
- **macOS + Microsoft PowerPoint**：使用 `scripts/add-animations-macos.applescript`；仅在明确要求现场演示时使用 `scripts/live-reveal-macos.sh`。
- **WPS**：正常交付 `.pptx`，并说明原生 PowerPoint 动画/现场自动化可能不完全兼容。
- **无桌面自动化环境**：照常生成并校验 `.pptx`，并说明当前环境无法执行桌面实时演示。

## 配套资源

- `references/visual-quality.md`：图片背景采样、羽化融底、版式与质量验收规范。
- `references/teaching-workflow.md`：通用备课结构与课堂教学质量核查。
- `references/live-demonstration.md`：安全仅输出模式与现场演示流程。
- `references/platform-automation.md`：macOS AppleScript 与 Windows COM 映射说明。
- `scripts/sample-and-feather.sh`：采样图片背景并生成边缘羽化透明 PNG。
- `scripts/add-animations-macos.applescript` / `live-reveal-macos.sh` / `powerpoint-windows.ps1`：各平台动画注入与演示脚本。

---

# PPT 内嵌交互式 HTML 兼容规范

制作或改造要嵌入 **PowerPoint / WPS 放映页**（WebView2 / CEF / LiveWeb / 教学一体机内嵌 WebView）运行的交互式 HTML 课件、仿真实验或课堂工具时，必须严格遵守本规范。

> **核心原则**：在 PPT 放映宿主中，一切依赖操作系统原生窗口句柄（HWND）或宿主弹窗拦截机制的 Web API 都可能**静默失效、白屏卡死或被放映层遮挡**。所有交互控件必须用**页面内纯 DOM** 自绘实现。

---

## 一、硬性禁令（违背任一条即判不兼容）

| 禁用项 | 典型症状（PPT 内嵌 WebView 下） | 替代方案 |
|---|---|---|
| `window.alert()` / `confirm()` / `prompt()` | 静默吞掉直接返回 `false`/`null`，或弹出系统模态框抢走 PPT 放映焦点导致切出全屏/卡死 | 统一使用页面内纯 DOM 异步模态框 `uiAlert` / `uiConfirm` / `uiPrompt` |
| 裸 `<select>` | 系统级原生下拉弹窗经常被全屏放映层遮挡、位置错位，或在触控一体机上点不开 | 统一使用纯 DOM 自定义下拉组件 `.csel` |
| `<input type="date">` / `<input type="time">` / `<input type="color">` | 同属系统原生浮层控件，WebView2/CEF 宿主中极易无法弹出或焦点丢失 | 改用纯 DOM 面板（色板按钮组、步进器或自定义选择器） |
| `window.open()` / `<a target="_blank">` | 被内嵌宿主直接拦截无反应，或意外拉起外部浏览器打断 PPT 授课 | 改为页内抽屉/模态框展示，或提供「复制链接」按钮 + 离线二维码 |
| 原生 `<dialog>` + `showModal()` | 慎用！部分老版本 CEF / WPS 内嵌内核对 Top-Layer (`::backdrop`) 与全屏缩放存在层级错乱或键盘事件异常 | 优先使用普通 `<div class="ui-modal-mask">` + 高 `z-index`（如 `9999`） |

---

## 二、可直接复用的纯 DOM 组件模板

### 1. 纯 DOM 异步模态框：`uiAlert` / `uiConfirm` / `uiPrompt`

将以下 CSS、HTML、JS 直接内联到单文件 HTML 中，业务代码用 `await uiAlert(...)` / `await uiConfirm(...)` / `await uiPrompt(...)` 替换原生弹窗：

```html
<style>
  .ui-mask {
    position: fixed; inset: 0; z-index: 9999;
    background: rgba(15, 23, 42, .48);
    display: none; align-items: center; justify-content: center;
    padding: 16px; box-sizing: border-box;
  }
  .ui-mask.open { display: flex; }
  .ui-box {
    width: min(440px, 92vw); background: #fff; color: #0f172a;
    border-radius: 14px; padding: 20px 22px;
    box-shadow: 0 20px 50px rgba(15, 23, 42, .25);
    font-family: system-ui, -apple-system, "Microsoft YaHei", sans-serif;
  }
  .ui-title { font-size: 18px; font-weight: 700; margin: 0 0 10px; }
  .ui-msg { font-size: 15px; line-height: 1.6; color: #334155; margin: 0 0 16px; white-space: pre-wrap; }
  .ui-input {
    width: 100%; box-sizing: border-box; padding: 10px 12px; margin-bottom: 16px;
    border: 1px solid #cbd5e1; border-radius: 8px; font-size: 15px; outline: none;
  }
  .ui-input:focus { border-color: #4f46e5; box-shadow: 0 0 0 3px rgba(79, 70, 229, .15); }
  .ui-acts { display: flex; justify-content: flex-end; gap: 10px; }
  .ui-btn {
    border: 0; border-radius: 8px; padding: 9px 18px; font-size: 14px;
    font-weight: 600; cursor: pointer;
  }
  .ui-btn.cancel { background: #e2e8f0; color: #334155; }
  .ui-btn.ok { background: #4f46e5; color: #fff; }
</style>

<div id="uiMask" class="ui-mask" role="dialog" aria-modal="true">
  <div class="ui-box">
    <h3 id="uiTitle" class="ui-title">提示</h3>
    <p id="uiMsg" class="ui-msg"></p>
    <input id="uiInput" class="ui-input" type="text" style="display:none" />
    <div class="ui-acts">
      <button id="uiCancel" class="ui-btn cancel" type="button">取消</button>
      <button id="uiOk" class="ui-btn ok" type="button">确定</button>
    </div>
  </div>
</div>

<script>
  function _uiModal({ title = '提示', message = '', mode = 'alert', defaultValue = '', placeholder = '' }) {
    return new Promise((resolve) => {
      const mask = document.getElementById('uiMask');
      const elTitle = document.getElementById('uiTitle');
      const elMsg = document.getElementById('uiMsg');
      const elInput = document.getElementById('uiInput');
      const btnCancel = document.getElementById('uiCancel');
      const btnOk = document.getElementById('uiOk');

      elTitle.textContent = title;
      elMsg.textContent = message;
      elInput.style.display = mode === 'prompt' ? 'block' : 'none';
      elInput.value = defaultValue;
      elInput.placeholder = placeholder;
      btnCancel.style.display = mode === 'alert' ? 'none' : 'inline-block';

      const close = (val) => {
        mask.classList.remove('open');
        btnOk.onclick = btnCancel.onclick = mask.onclick = null;
        document.removeEventListener('keydown', onKey);
        resolve(val);
      };
      const onKey = (e) => {
        if (e.key === 'Escape') close(mode === 'prompt' ? null : false);
        if (e.key === 'Enter') close(mode === 'prompt' ? elInput.value : true);
      };

      btnOk.onclick = () => close(mode === 'prompt' ? elInput.value : true);
      btnCancel.onclick = () => close(mode === 'prompt' ? null : false);
      mask.onclick = (e) => { if (e.target === mask) close(mode === 'prompt' ? null : false); };
      document.addEventListener('keydown', onKey);

      mask.classList.add('open');
      if (mode === 'prompt') { elInput.focus(); elInput.select(); }
      else { btnOk.focus(); }
    });
  }

  const uiAlert = (message, title = '提示') => _uiModal({ title, message, mode: 'alert' });
  const uiConfirm = (message, title = '请确认') => _uiModal({ title, message, mode: 'confirm' });
  const uiPrompt = (message, defaultValue = '', title = '请输入') => _uiModal({ title, message, defaultValue, mode: 'prompt' });
</script>
```

### 2. 纯 DOM 自定义下拉组件：`.csel`

彻底替代 `<select>`，无系统窗口穿透，支持鼠标点击与触屏一体机：

```html
<style>
  .csel { position: relative; display: inline-block; min-width: 150px; user-select: none; }
  .csel-btn {
    width: 100%; display: flex; align-items: center; justify-content: space-between; gap: 8px;
    padding: 8px 12px; border: 1px solid #cbd5e1; border-radius: 8px;
    background: #fff; color: #0f172a; font-size: 14px; cursor: pointer;
  }
  .csel-btn::after { content: "▾"; font-size: 12px; color: #64748b; }
  .csel-menu {
    position: absolute; left: 0; right: 0; top: calc(100% + 4px); z-index: 9000;
    background: #fff; border: 1px solid #cbd5e1; border-radius: 8px;
    box-shadow: 0 10px 28px rgba(15, 23, 42, .16);
    max-height: 240px; overflow-y: auto; display: none; padding: 4px;
  }
  .csel.open .csel-menu { display: block; }
  .csel-opt {
    padding: 8px 10px; border-radius: 6px; font-size: 14px; color: #1e293b; cursor: pointer;
  }
  .csel-opt:hover { background: #f1f5f9; }
  .csel-opt.active { background: #eef2ff; color: #4f46e5; font-weight: 600; }
</style>

<script>
  /**
   * 挂载纯 DOM 自定义下拉框
   * @param {HTMLElement} host 容器元素
   * @param {Array<{value:string, label:string}>} options 选项列表
   * @param {string} initialValue 初始值
   * @param {(value:string)=>void} onChange 变更回调
   */
  function mountCsel(host, options, initialValue, onChange) {
    let current = initialValue ?? (options[0] ? options[0].value : '');
    host.classList.add('csel');
    host.innerHTML = `<button type="button" class="csel-btn"><span class="csel-label"></span></button><div class="csel-menu"></div>`;
    const btn = host.querySelector('.csel-btn');
    const label = host.querySelector('.csel-label');
    const menu = host.querySelector('.csel-menu');

    const render = () => {
      const hit = options.find((o) => o.value === current) || options[0];
      label.textContent = hit ? hit.label : '请选择';
      menu.innerHTML = '';
      options.forEach((o) => {
        const item = document.createElement('div');
        item.className = 'csel-opt' + (o.value === current ? ' active' : '');
        item.textContent = o.label;
        item.onclick = (e) => {
          e.stopPropagation();
          current = o.value;
          host.classList.remove('open');
          render();
          if (onChange) onChange(current);
        };
        menu.appendChild(item);
      });
    };

    btn.onclick = (e) => {
      e.stopPropagation();
      document.querySelectorAll('.csel.open').forEach((el) => { if (el !== host) el.classList.remove('open'); });
      host.classList.toggle('open');
    };
    document.addEventListener('click', () => host.classList.remove('open'));
    render();
    return { setValue(v) { current = v; render(); }, getValue() { return current; } };
  }
</script>
```

---

## 三、PPT 16:9 宽屏放映适配与单文件离线要求

1. **16:9 视口铺满（零横向滚动条）**：
   - 根容器使用 `width: 100vw; height: 100vh; overflow: hidden;`（或主内容区内部独立滚动），避免在 PPT 放映框内出现双滚动条或左右白边。
   - 优先以 `1280×720` / `1920×1080`（16:9）为基准设计字号与按钮热区：正文 ≥ `14px`–`16px`，标题 ≥ `20px`，触控按钮高度 ≥ `36px`。
   - 不写死 `min-width: 1200px` 这类硬下限，改用 `min-width: 0` + `flex` / `grid` 自适应。
2. **键盘事件不抢占 PPT 翻页（按需处理）**：
   - 仅在输入框聚焦或模态框打开时消费 `Escape` / `Enter` / 方向键；非交互态不全局 `preventDefault()` 方向键与 `PageUp`/`PageDown`，以免阻塞教师翻页笔。
3. **纯单文件离线可运行**：
   - 所有 HTML / CSS / JS / SVG 图标全部内联在单个 `.html` 文件中，**禁止外链 CDN（如 jsdelivr、unpkg、Google Fonts）**。
   - 状态持久化使用 `localStorage` 并包裹 `try/catch`（部分受限 `file://` 或无痕 WebView 环境下 `localStorage` 可能抛 `SecurityError`，需优雅降级到内存状态）。

---

## 四、交付前自检命令

在交付任何嵌入 PPT 的 `.html` 文件前，必须运行正则扫描确认**零命中**（PowerShell 5.1）：

```powershell
# 扫描原生弹窗、裸 <select>、系统级 input、新窗口打开与外链 CDN
$target = "你的课件.html"
Select-String -Path $target -Pattern '\b(alert|confirm|prompt|window\.open)\s*\(|<select\b|type\s*=\s*["''](date|time|color)["'']|target\s*=\s*["'']_blank["'']|<dialog\b|https?://(cdn\.|unpkg\.|fonts\.googleapis)'
```

> 预期输出：**空（0 命中）**。若存在命中项，必须逐条替换为本文第二节的纯 DOM 组件或内联资源后再交付。
