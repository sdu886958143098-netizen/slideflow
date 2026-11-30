(() => {
  const apiBase = String(window.PPT_API_BASE || "").replace(/\/+$/, "");
  const apiStatus = document.getElementById("apiStatus");
  const apiStatusText = document.getElementById("apiStatusText");
  const resultMessage = document.getElementById("resultMessage");
  const createForm = document.getElementById("createForm");
  const reviseForm = document.getElementById("reviseForm");
  const createTab = document.getElementById("createTab");
  const reviseTab = document.getElementById("reviseTab");
  const createPanel = document.getElementById("createPanel");
  const revisePanel = document.getElementById("revisePanel");
  let ghTemplateFile = null; // { name, blob }

  function setMode(mode) {
    const creating = mode === "create";
    createTab.classList.toggle("is-active", creating);
    reviseTab.classList.toggle("is-active", !creating);
    createTab.setAttribute("aria-selected", String(creating));
    reviseTab.setAttribute("aria-selected", String(!creating));
    createPanel.hidden = !creating;
    revisePanel.hidden = creating;
    hideResult();
  }
  createTab.addEventListener("click", () => setMode("create"));
  reviseTab.addEventListener("click", () => setMode("revise"));

  const content = createForm.elements.content;
  const contentCount = document.getElementById("contentCount");
  content.addEventListener("input", () => {
    contentCount.textContent = `${content.value.length} / 12000`;
  });

  document.getElementById("templateFile").addEventListener("change", (event) => {
    const file = event.target.files[0];
    document.getElementById("templateName").textContent = file ? file.name : "上传 .pptx 模板";
    if (file) ghTemplateFile = null;
  });
  document.getElementById("imageFiles").addEventListener("change", (event) => {
    const files = Array.from(event.target.files);
    document.getElementById("imageNames").textContent = files.length
      ? files.length === 1 ? files[0].name : `已选择 ${files.length} 张图片`
      : "添加图片素材";
  });
  document.getElementById("draftFile").addEventListener("change", (event) => {
    document.getElementById("draftName").textContent = event.target.files[0]?.name || "选择要优化的 .pptx 文件";
  });

  function showResult(message, kind) {
    resultMessage.replaceChildren();
    resultMessage.className = `result-message is-${kind}`;
    resultMessage.hidden = false;
    resultMessage.append(document.createTextNode(message));
  }
  function showDownload(message, blob, filename) {
    const url = URL.createObjectURL(blob);
    resultMessage.replaceChildren(document.createTextNode(`${message} `));
    const link = document.createElement("a");
    link.href = url;
    link.download = filename;
    link.textContent = "下载演示文稿";
    resultMessage.append(link);
    resultMessage.className = "result-message is-success";
    resultMessage.hidden = false;
    link.addEventListener("click", () => window.setTimeout(() => URL.revokeObjectURL(url), 60000), { once: true });
  }
  function hideResult() {
    resultMessage.hidden = true;
    resultMessage.replaceChildren();
  }
  function setBusy(form, busy, label) {
    const button = form.querySelector("button[type=submit]");
    button.disabled = busy;
    button.dataset.originalLabel ||= button.querySelector("span").textContent;
    button.querySelector("span").textContent = busy ? label : button.dataset.originalLabel;
  }
  function fileName(value, fallback) {
    const cleaned = value.trim().replace(/[\\/:*?"<>|]+/g, "-").replace(/\s+/g, "-").slice(0, 60);
    return cleaned || fallback;
  }
  async function submit(form, endpoint, payload, outputName, busyText) {
    hideResult();
    const submitButtonForm = form;
    setBusy(submitButtonForm, true, busyText);
    try {
      const response = await fetch(`${apiBase}${endpoint}`, { method: "POST", body: payload });
      if (!response.ok) {
        let detail = "服务暂时无法处理请求，请稍后重试。";
        try {
          const error = await response.json();
          detail = error.detail || detail;
        } catch { /* The server may return a non-JSON error. */ }
        throw new Error(detail);
      }
      const blob = await response.blob();
      showDownload("文件已生成。请下载后检查内容与数据。", blob, outputName);
    } catch (error) {
      const message = error instanceof TypeError
        ? "无法连接后端服务，请确认服务已启动且地址正确。"
        : error.message;
      showResult(message, "error");
    } finally {
      setBusy(submitButtonForm, false, busyText);
    }
  }

  createForm.addEventListener("submit", (event) => {
    event.preventDefault();
    const data = new FormData();
    data.append("title", createForm.elements.title.value.trim());
    data.append("subtitle", createForm.elements.subtitle.value.trim());
    data.append("content", createForm.elements.content.value.trim());
    const template = document.getElementById("templateFile").files[0];
    if (template) {
      data.append("template", template);
    } else if (ghTemplateFile) {
      data.append("template", ghTemplateFile.blob, ghTemplateFile.name);
    }
    Array.from(document.getElementById("imageFiles").files).forEach((image) => data.append("images", image));
    const name = fileName(createForm.elements.title.value, "new-presentation");
    submit(createForm, "/api/generate", data, `${name}.pptx`, "正在整理内容…");
  });

  reviseForm.addEventListener("submit", (event) => {
    event.preventDefault();
    const draft = document.getElementById("draftFile").files[0];
    const data = new FormData();
    data.append("draft", draft);
    data.append("instructions", reviseForm.elements.instructions.value.trim());
    const name = fileName(draft.name.replace(/\.pptx$/i, ""), "revised-presentation");
    submit(reviseForm, "/api/revise", data, `${name}-优化版.pptx`, "正在优化初稿…");
  });

  // ---- GitHub template search / import ----
  const templateNameEl = document.getElementById("templateName");
  const templateFileInput = document.getElementById("templateFile");
  const ghToggle = document.getElementById("ghToggle");
  const ghPanel = document.getElementById("ghPanel");
  const ghQuery = document.getElementById("ghQuery");
  const ghSearchBtn = document.getElementById("ghSearchBtn");
  const ghStatus = document.getElementById("ghStatus");
  const ghResults = document.getElementById("ghResults");

  function ghShowStatus(message) {
    ghStatus.textContent = message;
    ghStatus.hidden = !message;
  }

  function setGhTemplate(name, blob) {
    ghTemplateFile = { name, blob };
    templateFileInput.value = "";
    templateNameEl.textContent = name;
    ghShowStatus(`已选择模板：${name}`);
  }

  ghToggle.addEventListener("click", () => {
    const open = ghPanel.hidden;
    ghPanel.hidden = !open;
    ghToggle.setAttribute("aria-expanded", String(open));
    if (!open) ghShowStatus("");
  });

  async function searchGh() {
    const q = ghQuery.value.trim();
    if (!q) { ghShowStatus("请输入搜索关键词。"); return; }
    ghSearchBtn.disabled = true;
    ghShowStatus("正在搜索仓库…");
    ghResults.replaceChildren();
    try {
      const response = await fetch(`${apiBase}/api/templates/search?q=${encodeURIComponent(q)}`);
      const data = await response.json();
      if (!response.ok) throw new Error(data.detail || "搜索失败。");
      renderGhRepos(data.results || []);
    } catch (error) {
      ghShowStatus(error.message || "搜索失败，请稍后重试。");
    } finally {
      ghSearchBtn.disabled = false;
    }
  }

  function renderGhRepos(results) {
    ghShowStatus("");
    ghResults.replaceChildren();
    if (!results.length) {
      const empty = document.createElement("li");
      empty.className = "gh-empty";
      empty.textContent = "没有找到匹配的仓库，换个关键词试试。";
      ghResults.append(empty);
      return;
    }
    for (const repo of results) {
      const li = document.createElement("li");
      li.className = "gh-result";
      const name = document.createElement("span");
      name.className = "gh-name";
      name.textContent = repo.full_name;
      const meta = document.createElement("div");
      meta.className = "gh-meta";
      const stars = document.createElement("span");
      stars.textContent = `★ ${repo.stars}`;
      const desc = document.createElement("span");
      desc.className = "gh-desc";
      desc.textContent = repo.description || "";
      meta.append(stars, desc);
      li.append(name, meta);
      li.addEventListener("click", () => loadGhFiles(repo));
      ghResults.append(li);
    }
  }

  async function loadGhFiles(repo) {
    const branch = repo.default_branch || "main";
    ghShowStatus(`正在读取 ${repo.full_name} 的模板文件…`);
    ghResults.replaceChildren();
    try {
      const response = await fetch(`${apiBase}/api/templates/files?repo=${encodeURIComponent(repo.full_name)}&branch=${encodeURIComponent(branch)}`);
      const data = await response.json();
      if (!response.ok) throw new Error(data.detail || "读取文件失败。");
      renderGhFiles(repo, data.files || []);
    } catch (error) {
      ghShowStatus(error.message || "读取文件失败，请稍后重试。");
    }
  }

  function renderGhFiles(repo, files) {
    ghShowStatus("");
    ghResults.replaceChildren();
    const backLi = document.createElement("li");
    const backBtn = document.createElement("button");
    backBtn.type = "button";
    backBtn.className = "gh-back";
    backBtn.textContent = "← 返回仓库列表";
    backBtn.addEventListener("click", () => searchGh());
    backLi.append(backBtn);
    ghResults.append(backLi);
    if (!files.length) {
      const empty = document.createElement("li");
      empty.className = "gh-empty";
      empty.textContent = "该仓库里没有找到 .pptx / .potx 文件。";
      ghResults.append(empty);
      return;
    }
    for (const path of files) {
      const li = document.createElement("li");
      li.className = "gh-result";
      const name = document.createElement("span");
      name.className = "gh-name";
      name.textContent = path;
      li.append(name);
      li.addEventListener("click", () => pickGhTemplate(repo, path));
      ghResults.append(li);
    }
  }

  async function pickGhTemplate(repo, path) {
    const branch = repo.default_branch || "main";
    ghShowStatus("正在下载模板…");
    try {
      const response = await fetch(`${apiBase}/api/templates/download?repo=${encodeURIComponent(repo.full_name)}&branch=${encodeURIComponent(branch)}&path=${encodeURIComponent(path)}`);
      if (!response.ok) {
        let detail = "下载失败。";
        try { detail = (await response.json()).detail || detail; } catch { /* non-JSON */ }
        throw new Error(detail);
      }
      const blob = await response.blob();
      const fileName = path.split("/").pop() || "github-template.pptx";
      setGhTemplate(`${repo.full_name} · ${fileName}`, blob);
    } catch (error) {
      ghShowStatus(error.message || "下载失败，请稍后重试。");
    }
  }

  ghSearchBtn.addEventListener("click", searchGh);
  ghQuery.addEventListener("keydown", (event) => {
    if (event.key === "Enter") searchGh();
  });

  async function checkApi() {
    try {
      const response = await fetch(`${apiBase}/health`, { method: "GET" });
      if (!response.ok) throw new Error("health check failed");
      const health = await response.json();
      apiStatusText.textContent = health.ai_configured ? "AI 已配置" : "后端已连接 · 待配置 AI";
      apiStatus.classList.toggle("is-online", Boolean(health.ai_configured));
      apiStatus.classList.toggle("is-offline", !health.ai_configured);
    } catch {
      apiStatusText.textContent = "后端暂不可用";
      apiStatus.classList.add("is-offline");
    }
  }
  checkApi();
})();
