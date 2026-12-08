#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
本地一键可视化控制台 HTML 模板（单文件零外部 CDN 依赖）
"""

UI_HTML = r"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>智学网年度报告 · 一键生成工具</title>
  <style>
    :root {
      --bg: #060914;
      --card: rgba(255, 255, 255, 0.05);
      --card-hover: rgba(255, 255, 255, 0.075);
      --border: rgba(255, 255, 255, 0.11);
      --text: #f8fafc;
      --muted: #94a3b8;
      --sky: #38bdf8;
      --purple: #a855f7;
      --rose: #fb7185;
      --green: #34d399;
      --amber: #fbbf24;
    }
    * { box-sizing: border-box; margin: 0; padding: 0; }
    body {
      min-height: 100vh;
      font-family: -apple-system, BlinkMacSystemFont, "SF Pro Display", "PingFang SC", "Microsoft YaHei", sans-serif;
      background:
        radial-gradient(circle at 12% 10%, rgba(56, 189, 248, 0.18), transparent 36%),
        radial-gradient(circle at 88% 15%, rgba(168, 85, 247, 0.20), transparent 38%),
        radial-gradient(circle at 50% 95%, rgba(251, 113, 133, 0.12), transparent 42%),
        var(--bg);
      color: var(--text);
      padding: 28px 18px 64px;
    }
    .wrap {
      max-width: 820px;
      margin: 0 auto;
    }
    header {
      display: flex;
      align-items: flex-start;
      justify-content: space-between;
      gap: 16px;
      margin-bottom: 24px;
    }
    .pill {
      display: inline-flex;
      align-items: center;
      gap: 8px;
      font-size: 12px;
      font-weight: 600;
      padding: 5px 12px;
      border-radius: 999px;
      background: rgba(56, 189, 248, 0.13);
      border: 1px solid rgba(56, 189, 248, 0.30);
      color: #7dd3fc;
      margin-bottom: 10px;
    }
    h1 {
      font-size: clamp(24px, 4vw, 34px);
      font-weight: 800;
      letter-spacing: -0.02em;
      background: linear-gradient(120deg, #ffffff 0%, #bae6fd 52%, #e9d5ff 100%);
      -webkit-background-clip: text;
      -webkit-text-fill-color: transparent;
      margin-bottom: 6px;
    }
    .lead {
      font-size: 14px;
      color: var(--muted);
      line-height: 1.6;
    }
    .btn-quit {
      flex-shrink: 0;
      background: rgba(255, 255, 255, 0.06);
      border: 1px solid var(--border);
      color: var(--muted);
      border-radius: 10px;
      padding: 8px 14px;
      font-size: 13px;
      cursor: pointer;
      transition: all 0.18s ease;
    }
    .btn-quit:hover {
      color: #fecdd3;
      border-color: rgba(251, 113, 133, 0.45);
      background: rgba(251, 113, 133, 0.12);
    }

    .step-card {
      background: var(--card);
      border: 1px solid var(--border);
      border-radius: 20px;
      padding: 22px 24px;
      margin-bottom: 16px;
      backdrop-filter: blur(18px);
    }
    .step-head {
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 12px;
      margin-bottom: 12px;
    }
    .step-title {
      display: flex;
      align-items: center;
      gap: 12px;
      font-size: 17px;
      font-weight: 700;
    }
    .step-num {
      width: 28px;
      height: 28px;
      border-radius: 9px;
      display: inline-flex;
      align-items: center;
      justify-content: center;
      font-size: 14px;
      font-weight: 800;
      background: linear-gradient(135deg, rgba(56, 189, 248, 0.28), rgba(168, 85, 247, 0.28));
      border: 1px solid rgba(125, 211, 252, 0.35);
      color: #e0f2fe;
    }
    .status-badge {
      font-size: 12px;
      font-weight: 600;
      padding: 4px 11px;
      border-radius: 999px;
      border: 1px solid var(--border);
      color: var(--muted);
      background: rgba(255, 255, 255, 0.04);
    }
    .status-badge.ok {
      color: #6ee7b7;
      border-color: rgba(52, 211, 153, 0.4);
      background: rgba(52, 211, 153, 0.12);
    }
    .status-badge.waiting {
      color: #fde68a;
      border-color: rgba(251, 191, 36, 0.45);
      background: rgba(251, 191, 36, 0.12);
    }
    .status-badge.err {
      color: #fda4af;
      border-color: rgba(251, 113, 133, 0.45);
      background: rgba(251, 113, 133, 0.12);
    }
    .desc {
      font-size: 13.5px;
      color: var(--muted);
      line-height: 1.65;
      margin-bottom: 16px;
    }

    .btn-row {
      display: flex;
      flex-wrap: wrap;
      gap: 10px;
      align-items: center;
    }
    button.primary {
      border: none;
      border-radius: 12px;
      padding: 11px 20px;
      font-size: 14.5px;
      font-weight: 700;
      color: #ffffff;
      cursor: pointer;
      background: linear-gradient(135deg, #0284c7 0%, #6366f1 55%, #a855f7 100%);
      box-shadow: 0 8px 24px rgba(99, 102, 241, 0.28);
      transition: transform 0.16s ease, opacity 0.16s ease, box-shadow 0.16s ease;
    }
    button.primary:hover:not(:disabled) {
      transform: translateY(-1px);
      box-shadow: 0 10px 28px rgba(99, 102, 241, 0.40);
    }
    button.primary:disabled {
      opacity: 0.45;
      cursor: not-allowed;
      box-shadow: none;
    }
    button.secondary {
      border: 1px solid rgba(255, 255, 255, 0.16);
      border-radius: 12px;
      padding: 10px 16px;
      font-size: 13.5px;
      font-weight: 600;
      color: #e2e8f0;
      background: rgba(255, 255, 255, 0.06);
      cursor: pointer;
      transition: all 0.16s ease;
    }
    button.secondary:hover:not(:disabled) {
      background: rgba(255, 255, 255, 0.12);
      border-color: rgba(255, 255, 255, 0.28);
    }
    button.secondary:disabled {
      opacity: 0.45;
      cursor: not-allowed;
    }

    .msg-box {
      margin-top: 12px;
      padding: 10px 14px;
      border-radius: 11px;
      font-size: 13px;
      line-height: 1.55;
      background: rgba(15, 23, 42, 0.7);
      border: 1px solid rgba(255, 255, 255, 0.08);
      color: #cbd5e1;
      display: none;
    }
    .msg-box.show { display: block; }
    .msg-box.ok { border-color: rgba(52, 211, 153, 0.35); color: #a7f3d0; }
    .msg-box.err { border-color: rgba(251, 113, 133, 0.4); color: #fecdd3; }

    details.alt-box {
      margin-top: 14px;
      border-top: 1px solid rgba(255, 255, 255, 0.08);
      padding-top: 12px;
    }
    details.alt-box summary {
      font-size: 13px;
      color: #93c5fd;
      cursor: pointer;
      user-select: none;
    }
    .upload-grid {
      display: grid;
      grid-template-columns: repeat(auto-fit, minmax(220px, 1fr));
      gap: 10px;
      margin-top: 12px;
    }
    .upload-tile {
      padding: 12px 14px;
      border-radius: 12px;
      background: rgba(255, 255, 255, 0.035);
      border: 1px dashed rgba(255, 255, 255, 0.18);
      font-size: 12.5px;
      color: var(--muted);
    }
    .upload-tile strong {
      display: block;
      color: #e2e8f0;
      margin-bottom: 6px;
      font-size: 13px;
    }
    .upload-tile input[type="file"] {
      width: 100%;
      font-size: 12px;
      color: #cbd5e1;
      margin-top: 4px;
    }

    .form-grid {
      display: grid;
      grid-template-columns: 1fr;
      gap: 14px;
    }
    .field label.lbl {
      display: block;
      font-size: 13px;
      font-weight: 600;
      color: #e2e8f0;
      margin-bottom: 6px;
    }
    .field input[type="text"] {
      width: 100%;
      padding: 10px 13px;
      border-radius: 11px;
      border: 1px solid rgba(255, 255, 255, 0.15);
      background: rgba(15, 23, 42, 0.72);
      color: #ffffff;
      font-size: 14px;
      outline: none;
    }
    .field input[type="text"]:focus {
      border-color: var(--sky);
    }
    .toggles {
      display: flex;
      flex-wrap: wrap;
      gap: 18px;
    }
    .toggle {
      display: inline-flex;
      align-items: center;
      gap: 9px;
      font-size: 13.5px;
      color: #e2e8f0;
      cursor: pointer;
      user-select: none;
    }
    .toggle input {
      width: 17px;
      height: 17px;
      accent-color: #6366f1;
      cursor: pointer;
    }

    .progress-wrap {
      margin-top: 16px;
      display: none;
    }
    .progress-wrap.show { display: block; }
    .progress-meta {
      display: flex;
      justify-content: space-between;
      font-size: 13px;
      color: #cbd5e1;
      margin-bottom: 7px;
    }
    .bar-bg {
      height: 10px;
      border-radius: 999px;
      background: rgba(255, 255, 255, 0.08);
      overflow: hidden;
    }
    .bar-fill {
      height: 100%;
      width: 0%;
      border-radius: 999px;
      background: linear-gradient(90deg, #38bdf8, #818cf8, #e879f9);
      transition: width 0.35s ease;
    }
    .log-box {
      margin-top: 12px;
      max-height: 180px;
      overflow-y: auto;
      padding: 12px 14px;
      border-radius: 12px;
      background: rgba(2, 6, 23, 0.78);
      border: 1px solid rgba(255, 255, 255, 0.08);
      font-family: ui-monospace, SFMono-Regular, Menlo, Consolas, monospace;
      font-size: 12px;
      line-height: 1.6;
      color: #94a3b8;
      white-space: pre-wrap;
      word-break: break-word;
    }

    .result-card {
      display: none;
      margin-top: 18px;
      padding: 20px;
      border-radius: 16px;
      background: linear-gradient(135deg, rgba(52, 211, 153, 0.12), rgba(56, 189, 248, 0.12));
      border: 1px solid rgba(52, 211, 153, 0.35);
    }
    .result-card.show { display: block; }
    .result-card h3 {
      font-size: 16px;
      font-weight: 700;
      color: #a7f3d0;
      margin-bottom: 6px;
    }
    .result-card p {
      font-size: 13px;
      color: #cbd5e1;
      margin-bottom: 14px;
    }
    .result-actions {
      display: flex;
      flex-wrap: wrap;
      gap: 10px;
    }
    a.action-link {
      display: inline-flex;
      align-items: center;
      gap: 6px;
      text-decoration: none;
      border-radius: 11px;
      padding: 10px 16px;
      font-size: 13.5px;
      font-weight: 700;
      color: #ffffff;
      background: linear-gradient(135deg, #0ea5e9, #6366f1);
    }
    a.action-link.wrapped {
      background: linear-gradient(135deg, #ec4899, #8b5cf6);
    }
    .privacy-foot {
      text-align: center;
      font-size: 12.5px;
      color: #64748b;
      margin-top: 22px;
      line-height: 1.6;
    }
  </style>
</head>
<body>
  <div class="wrap">
    <header>
      <div>
        <div class="pill">纯本地运行 · 零数据上传 · 双版本离线报告</div>
        <h1>智学网年度报告 · 一键生成工具</h1>
        <p class="lead">无需安装 Python，无需敲命令。3 步自动抓取你的全部历史成绩与像素级精准排名，解锁 23 种专属学业人格，生成「暗夜星轨年鉴版」+「Replay / Wrapped 活力版」与 Excel 成绩总表。</p>
      </div>
      <button class="btn-quit" id="quitBtn" onclick="shutdownApp()">安全退出</button>
    </header>

    <!-- Step 1 -->
    <section class="step-card">
      <div class="step-head">
        <div class="step-title"><span class="step-num">1</span>登录智学网</div>
        <span class="status-badge" id="loginBadge">未登录</span>
      </div>
      <p class="desc">
        点击下方按钮会自动打开你电脑自带的 Edge / Chrome 浏览器并进入智学网。请在弹出的窗口中输入账号密码（或扫码）完成登录，登录成功后本页面会自动识别并关闭登录窗口。
      </p>
      <div class="btn-row">
        <button class="primary" id="loginBtn" onclick="startLogin()">打开浏览器登录智学网</button>
        <button class="secondary" id="checkLoginBtn" onclick="checkLoginNow()" style="display:none;">我已登录完成，立即检测</button>
      </div>
      <div class="msg-box" id="loginMsg"></div>

      <details class="alt-box">
        <summary>备用方式：已有 .har 抓包文件或 Excel 成绩总表？点此直接导入</summary>
        <div class="upload-grid">
          <div class="upload-tile">
            <strong>导入浏览器导出的 .har 文件</strong>
            <div>如果无法自动弹出浏览器，可上传智学网 HAR 文件提取登录态。</div>
            <input type="file" id="harInput" accept=".har,.json" onchange="uploadHar(this)" />
          </div>
          <div class="upload-tile">
            <strong>导入已有 Excel 成绩总表（免联网）</strong>
            <div>直接上传《智学网全部历史成绩总表.xlsx》，2 秒生成两份 HTML。</div>
            <input type="file" id="excelInput" accept=".xlsx" onchange="uploadExcel(this)" />
          </div>
        </div>
      </details>
    </section>

    <!-- Step 2 -->
    <section class="step-card">
      <div class="step-head">
        <div class="step-title"><span class="step-num">2</span>个性化与隐私设置（可选）</div>
      </div>
      <div class="form-grid">
        <div class="field">
          <label class="lbl" for="nicknameInput">报告封面自定义昵称（留空则自动生成，如“2023级 · 物化生行者”）</label>
          <input type="text" id="nicknameInput" placeholder="例如：星轨行者 / 小明同学（留空自动命名）" />
        </div>
        <div class="toggles">
          <label class="toggle">
            <input type="checkbox" id="hideSchoolCheck" />
            <span>隐藏学校名称（隐私脱敏模式，分享/录屏推荐勾选）</span>
          </label>
          <label class="toggle">
            <input type="checkbox" id="fastModeCheck" />
            <span>极速抓取模式（跳过单科知识点诊断，耗时更短）</span>
          </label>
        </div>
      </div>
    </section>

    <!-- Step 3 -->
    <section class="step-card">
      <div class="step-head">
        <div class="step-title"><span class="step-num">3</span>一键生成年度报告</div>
        <span class="status-badge" id="genBadge">待开始</span>
      </div>
      <p class="desc">
        首次全量抓取全部学年成绩与 2400×810 趋势图精准排名约需 30~90 秒（取决于你的考试场次）。之后修改昵称或脱敏选项可点击“本地缓存极速重生成”，2 秒即可完成！
      </p>
      <div class="btn-row">
        <button class="primary" id="genFullBtn" onclick="startGenerate('full')" disabled>开始抓取并生成双版本报告</button>
        <button class="secondary" id="genExcelBtn" onclick="startGenerate('excel')" style="display:none;">仅修改设置重新生成（2 秒）</button>
      </div>

      <div class="progress-wrap" id="progressWrap">
        <div class="progress-meta">
          <span id="progressText">准备中...</span>
          <span id="progressPct">0%</span>
        </div>
        <div class="bar-bg"><div class="bar-fill" id="progressBar"></div></div>
        <div class="log-box" id="logBox"></div>
      </div>

      <div class="result-card" id="resultCard">
        <h3>生成完成！你的专属高中年度报告已就绪</h3>
        <p id="resultSummary">已保存到本地输出文件夹，所有报告均为单文件离线 HTML，可直接发送或永久珍藏。</p>
        <div class="result-actions">
          <a class="action-link" href="/reports/star" target="_blank">打开「暗夜星轨年鉴版」</a>
          <a class="action-link wrapped" href="/reports/wrapped" target="_blank">打开「Wrapped 活力故事流版」</a>
          <button class="secondary" onclick="openFolder()">打开本地输出文件夹（含 Excel）</button>
        </div>
      </div>
    </section>

    <div class="privacy-foot">
      所有账号登录、成绩抓取与报告生成均在你的本机完成，不会向任何第三方服务器发送任何个人数据。<br />
      输出目录：<code id="outputDirText">加载中...</code>
    </div>
  </div>

  <script>
    let pollTimer = null;

    async function api(path, opts = {}) {
      const res = await fetch(path, opts);
      return await res.json();
    }

    function setMsg(elId, text, kind = "") {
      const el = document.getElementById(elId);
      if (!text) {
        el.className = "msg-box";
        el.textContent = "";
        return;
      }
      el.className = "msg-box show" + (kind ? " " + kind : "");
      el.textContent = text;
    }

    function renderState(s) {
      document.getElementById("outputDirText").textContent = s.output_dir || "";

      // Login badge & buttons
      const lBadge = document.getElementById("loginBadge");
      const checkBtn = document.getElementById("checkLoginBtn");
      const loginBtn = document.getElementById("loginBtn");

      if (s.login_state === "logged_in") {
        lBadge.textContent = "已登录 ✓";
        lBadge.className = "status-badge ok";
        loginBtn.textContent = "重新登录 / 切换账号";
        checkBtn.style.display = "none";
        setMsg("loginMsg", s.login_message, "ok");
      } else if (s.login_state === "waiting") {
        lBadge.textContent = "等待浏览器登录...";
        lBadge.className = "status-badge waiting";
        loginBtn.textContent = "等待登录中...";
        checkBtn.style.display = "inline-block";
        setMsg("loginMsg", s.login_message, "");
      } else if (s.login_state === "error") {
        lBadge.textContent = "需重试";
        lBadge.className = "status-badge err";
        loginBtn.textContent = "打开浏览器登录智学网";
        checkBtn.style.display = "none";
        setMsg("loginMsg", s.login_message, "err");
      } else {
        lBadge.textContent = "未登录";
        lBadge.className = "status-badge";
        loginBtn.textContent = "打开浏览器登录智学网";
        checkBtn.style.display = "none";
        setMsg("loginMsg", s.login_message, "");
      }

      // Generate buttons
      const running = s.gen_state === "running";
      const genFullBtn = document.getElementById("genFullBtn");
      const genExcelBtn = document.getElementById("genExcelBtn");
      genFullBtn.disabled = running || !s.has_auth;
      loginBtn.disabled = running;

      if (s.has_excel || s.has_cache) {
        genExcelBtn.style.display = "inline-block";
        genExcelBtn.disabled = running;
      } else {
        genExcelBtn.style.display = "none";
      }

      const gBadge = document.getElementById("genBadge");
      if (s.gen_state === "running") {
        gBadge.textContent = "生成中...";
        gBadge.className = "status-badge waiting";
      } else if (s.gen_state === "done") {
        gBadge.textContent = "已完成 ✓";
        gBadge.className = "status-badge ok";
      } else if (s.gen_state === "error") {
        gBadge.textContent = "出错";
        gBadge.className = "status-badge err";
      } else {
        gBadge.textContent = "待开始";
        gBadge.className = "status-badge";
      }

      // Progress & logs
      const pWrap = document.getElementById("progressWrap");
      if (s.gen_state !== "idle" || (s.logs && s.logs.length > 0)) {
        pWrap.classList.add("show");
        document.getElementById("progressText").textContent = s.progress_text || "";
        document.getElementById("progressPct").textContent = (s.progress_pct || 0) + "%";
        document.getElementById("progressBar").style.width = (s.progress_pct || 0) + "%";
        const logBox = document.getElementById("logBox");
        const nextText = (s.logs || []).join("\n");
        if (logBox.textContent !== nextText) {
          logBox.textContent = nextText;
          logBox.scrollTop = logBox.scrollHeight;
        }
      }

      // Result card
      const rCard = document.getElementById("resultCard");
      if (s.has_reports && !running) {
        rCard.classList.add("show");
        if (s.result_summary) {
          document.getElementById("resultSummary").textContent = s.result_summary;
        }
      } else if (running) {
        rCard.classList.remove("show");
      }
    }

    async function refreshStatus() {
      try {
        const s = await api("/api/status");
        renderState(s);
      } catch (e) {
        // Server exited
      }
    }

    async function startLogin() {
      const res = await api("/api/login/start", { method: "POST" });
      if (!res.ok) {
        setMsg("loginMsg", res.message || "启动失败", "err");
      }
      await refreshStatus();
    }

    async function checkLoginNow() {
      const res = await api("/api/login/check", { method: "POST" });
      setMsg("loginMsg", res.message || "", res.ok ? "ok" : "err");
      await refreshStatus();
    }

    async function uploadHar(input) {
      const file = input.files && input.files[0];
      if (!file) return;
      setMsg("loginMsg", "正在解析 HAR 文件并验证登录态...", "");
      const buf = await file.arrayBuffer();
      const res = await api("/api/upload-har", {
        method: "POST",
        headers: { "Content-Type": "application/octet-stream" },
        body: buf,
      });
      setMsg("loginMsg", res.message || "", res.ok ? "ok" : "err");
      input.value = "";
      await refreshStatus();
    }

    async function uploadExcel(input) {
      const file = input.files && input.files[0];
      if (!file) return;
      setMsg("loginMsg", "正在导入 Excel 成绩总表...", "");
      const buf = await file.arrayBuffer();
      const res = await api("/api/upload-excel", {
        method: "POST",
        headers: { "Content-Type": "application/octet-stream" },
        body: buf,
      });
      setMsg("loginMsg", res.message || "", res.ok ? "ok" : "err");
      input.value = "";
      await refreshStatus();
    }

    async function startGenerate(mode) {
      const payload = {
        mode,
        name: document.getElementById("nicknameInput").value.trim() || null,
        hide_school: document.getElementById("hideSchoolCheck").checked,
        fast: document.getElementById("fastModeCheck").checked,
      };
      const res = await api("/api/generate", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify(payload),
      });
      if (!res.ok) {
        alert(res.message || "无法开始生成");
      }
      await refreshStatus();
    }

    async function openFolder() {
      await api("/api/open-folder", { method: "POST" });
    }

    async function shutdownApp() {
      if (!confirm("确定要安全退出本地工具吗？退出后已生成的 HTML 报告仍可随时在本地文件夹双击打开。")) {
        return;
      }
      try {
        await api("/api/shutdown", { method: "POST" });
      } catch (e) {}
      document.body.innerHTML =
        '<div style="max-width:520px;margin:120px auto;text-align:center;color:#e2e8f0;font-family:sans-serif;">' +
        '<h2 style="margin-bottom:12px;">工具已安全退出</h2>' +
        '<p style="color:#94a3b8;font-size:14px;">你现在可以关闭此浏览器标签页，生成的报告与 Excel 仍保存在本地输出文件夹中。</p>' +
        '</div>';
    }

    refreshStatus();
    pollTimer = setInterval(refreshStatus, 1200);
    setInterval(() => {
      fetch("/api/heartbeat", { method: "POST" }).catch(() => {});
    }, 4000);
  </script>
</body>
</html>
"""
