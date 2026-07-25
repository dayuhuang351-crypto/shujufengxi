let state = {
  projects: [],
  stages: [],
  projectTypes: [],
  disciplines: [],
  previewToken: null,
  lastRows: [],
};

const $ = (id) => document.getElementById(id);
const money = (v) => v === null || v === undefined || v === "" ? "-" : Number(v).toLocaleString("zh-CN", { minimumFractionDigits: 2, maximumFractionDigits: 2 });
const qty = (v) => v === null || v === undefined || v === "" ? "-" : Number(v).toLocaleString("zh-CN", { maximumFractionDigits: 3 });
const pct = (v) => v === null || v === undefined || v === "" ? "-" : `${(Number(v) * 100).toFixed(2)}%`;

async function api(path, options = {}) {
  const isFormData = options.body instanceof FormData;
  const res = await fetch(path, {
    headers: isFormData ? {} : { "Content-Type": "application/json" },
    ...options,
  });
  const data = await res.json();
  if (!res.ok || data.error) throw new Error(data.error || "请求失败");
  return data;
}

async function runAction(fn) {
  try {
    await fn();
  } catch (err) {
    alert(err.message || "操作失败");
  }
}

function setImportStatus(text, type = "") {
  const el = $("importStatus");
  if (!el) return;
  el.textContent = text;
  el.className = `import-status ${type}`;
}

function updateBeijingTime() {
  const el = $("beijingTime");
  if (!el) return;
  const text = new Intl.DateTimeFormat("zh-CN", {
    timeZone: "Asia/Shanghai",
    year: "numeric",
    month: "2-digit",
    day: "2-digit",
    hour: "2-digit",
    minute: "2-digit",
    second: "2-digit",
    hour12: false,
  }).format(new Date());
  el.textContent = `北京时间 ${text}`;
}

function fillSelect(el, values, firstText) {
  el.innerHTML = firstText ? `<option value="">${firstText}</option>` : "";
  values.forEach((value) => {
    const opt = document.createElement("option");
    opt.value = value;
    opt.textContent = value;
    el.appendChild(opt);
  });
}

function switchView(id) {
  document.querySelectorAll(".view").forEach((v) => v.classList.toggle("active", v.id === id));
  document.querySelectorAll(".nav").forEach((b) => b.classList.toggle("active", b.dataset.view === id));
}

function renderProjects() {
  fillSelect($("importProject"), state.projects.map((p) => p.name), "请选择项目");
  [...$("importProject").options].forEach((opt) => {
    const project = state.projects.find((p) => p.name === opt.value);
    if (project) opt.value = project.id;
  });
  fillSelect($("importedProject"), state.projects.map((p) => p.name), "全部项目");
  [...$("importedProject").options].forEach((opt) => {
    const project = state.projects.find((p) => p.name === opt.value);
    if (project) opt.value = project.id;
  });
  fillSelect($("averageProject"), state.projects.map((p) => p.name), "全部项目");
  [...$("averageProject").options].forEach((opt) => {
    const project = state.projects.find((p) => p.name === opt.value);
    if (project) opt.value = project.id;
  });
  $("projectCount").textContent = `${state.projects.length} 个项目`;
  $("projectList").innerHTML = state.projects.map((p) => `
    <div class="project">
      <strong>${p.name}</strong>
      <span>${p.region || "未填地区"} · ${p.project_type || "未填类型"} · ${p.tags || "无标签"}</span>
      <span>Excel：${p.file_count || 0} 个 · 清单/材料：${p.item_count || 0} 条</span>
      <span>建筑面积：${qty(p.total_area)} m² · 总造价：${money(p.total_cost)}</span>
    </div>
  `).join("");
}

async function bootstrap() {
  const data = await api("/api/bootstrap");
  state = { ...state, projects: data.projects, stages: data.stages, projectTypes: data.project_types, disciplines: data.disciplines };
  fillSelect($("stageFilter"), state.stages, "全部阶段");
  fillSelect($("disciplineFilter"), state.disciplines, "全部专业");
  fillSelect($("importStage"), state.stages, "请选择阶段");
  fillSelect($("importDiscipline"), state.disciplines, "自动识别/手动选择");
  fillSelect($("importedStage"), state.stages, "全部阶段");
  fillSelect($("importedDiscipline"), state.disciplines, "全部专业");
  fillSelect($("averageStage"), state.stages, "全部阶段");
  fillSelect($("averageDiscipline"), state.disciplines, "全部专业");
  fillSelect($("projectType"), state.projectTypes, "请选择类型");
  renderProjects();
  await loadSettings();
}

async function loadSettings() {
  const settings = await api("/api/settings");
  $("aiEnabled").value = settings.ai_enabled || "0";
  $("dailyNameLimit").value = settings.daily_name_limit || "1000";
  $("dailyAnalysisLimit").value = settings.daily_analysis_limit || "50";
  $("keyStatus").textContent = settings.deepseek_api_key_saved ? `已保存 API Key：${settings.deepseek_api_key_masked}` : "尚未保存 API Key";
}

async function saveSettings() {
  await api("/api/settings", {
    method: "POST",
    body: JSON.stringify({
      deepseek_api_key: $("deepseekKey").value.trim(),
      ai_enabled: $("aiEnabled").value,
      daily_name_limit: $("dailyNameLimit").value.trim(),
      daily_analysis_limit: $("dailyAnalysisLimit").value.trim(),
    }),
  });
  $("deepseekKey").value = "";
  await loadSettings();
  alert("设置已保存");
}

function renderPreview(rows) {
  $("previewTable").querySelector("tbody").innerHTML = rows.map((r) => `
    <tr>
      <td>${r.row_no || ""}</td>
      <td>${r.division || ""}</td>
      <td class="name" title="${r.item_name || ""}">${r.item_name || ""}</td>
      <td>${r.unit || ""}</td>
      <td class="num">${qty(r.quantity)}</td>
      <td class="num">${money(r.labor_unit_price)}</td>
      <td class="num">${money(r.main_material_unit_price)}</td>
      <td class="num">${money(r.aux_material_unit_price)}</td>
      <td class="num">${money(r.machinery_unit_price)}</td>
      <td class="num">${money(r.comprehensive_unit_price)}</td>
      <td class="num">${money(r.component_unit_price)}</td>
      <td class="num">${money(r.total_price)}</td>
    </tr>
  `).join("");
}

function renderSearch(data) {
  const s = data.stats;
  $("statSamples").textContent = s.sample_count || 0;
  $("statProjects").textContent = s.project_count || 0;
  $("statWeighted").textContent = money(s.weighted_avg);
  $("statRange").textContent = s.min === null || s.min === undefined ? "-" : `${money(s.min)} / ${money(s.max)}`;
  state.lastRows = data.rows;
  $("resultTable").querySelector("tbody").innerHTML = data.rows.map((r) => `
    <tr>
      <td class="name" title="${r.item_name || ""}">${r.item_name || ""}</td>
      <td>${r.unit || ""}</td>
      <td class="num">${qty(r.quantity)}</td>
      <td class="num">${money(r.labor_unit_price)}</td>
      <td class="num">${money(r.main_material_unit_price)}</td>
      <td class="num">${money(r.aux_material_unit_price)}</td>
      <td class="num">${money(r.machinery_unit_price)}</td>
      <td class="num">${money(r.comprehensive_unit_price)}</td>
      <td>${r.project_name || ""}</td>
      <td>${r.stage || ""}</td>
      <td>${r.discipline || ""}</td>
      <td>${r.price_year || ""}</td>
      <td><button class="source-btn" data-path="${r.archive_path || r.original_path || ""}">来源</button></td>
    </tr>
  `).join("");
  renderListLibrary(data.rows || []);
}

function renderListLibrary(rows) {
  const table = $("listLibraryTable");
  if (!table) return;
  table.querySelector("tbody").innerHTML = rows.map((r) => `
    <tr>
      <td class="name" title="${r.item_name || ""}">${r.item_name || ""}</td>
      <td>${r.unit || ""}</td>
      <td class="num">${qty(r.quantity)}</td>
      <td class="num">${money(r.labor_unit_price)}</td>
      <td class="num">${money(r.main_material_unit_price)}</td>
      <td class="num">${money(r.aux_material_unit_price)}</td>
      <td class="num">${money(r.machinery_unit_price)}</td>
      <td class="num">${money(r.comprehensive_unit_price)}</td>
      <td class="num">${money(r.total_price)}</td>
      <td>${r.project_name || ""}</td>
      <td>${r.stage || ""}</td>
      <td>${r.discipline || ""}</td>
    </tr>
  `).join("");
}

function renderImported(data) {
  $("importedMeta").textContent = `${data.total_count || 0} 条`;
  const groups = data.groups || [];
  if (!groups.length) {
    $("importedGroups").innerHTML = `<div class="empty-state">暂无已导入清单</div>`;
    return;
  }
  $("importedGroups").innerHTML = groups.map((group, index) => `
    <details class="discipline-group" ${index === 0 ? "open" : ""}>
      <summary>
        <strong>${group.discipline}</strong>
        <span>${group.item_count} 条 · 有单价 ${group.priced_count} 条 · 合价 ${money(group.total_price)}</span>
      </summary>
      <div class="table-wrap compact-table">
        <table>
          <thead>
            <tr>
              <th>行号</th>
              <th>分部</th>
              <th>清单名称</th>
              <th>单位</th>
              <th>工程量</th>
              <th>综合单价</th>
              <th>合价</th>
              <th>项目</th>
              <th>阶段</th>
              <th>来源文件</th>
            </tr>
          </thead>
          <tbody>
            ${group.rows.map((r) => `
              <tr>
                <td>${r.row_no || ""}</td>
                <td>${r.division || ""}</td>
                <td class="name" title="${r.item_name || ""}">${r.item_name || ""}</td>
                <td>${r.unit || ""}</td>
                <td class="num">${qty(r.quantity)}</td>
                <td class="num">${money(r.comprehensive_unit_price)}</td>
                <td class="num">${money(r.total_price)}</td>
                <td>${r.project_name || ""}</td>
                <td>${r.stage || ""}</td>
                <td class="name" title="${r.file_name || ""}">${r.file_name || ""}</td>
              </tr>
            `).join("")}
          </tbody>
        </table>
      </div>
    </details>
  `).join("");
}

async function loadImported() {
  const params = new URLSearchParams({
    project_id: $("importedProject").value,
    stage: $("importedStage").value,
    discipline: $("importedDiscipline").value,
  });
  renderImported(await api(`/api/imported-items?${params.toString()}`));
  await loadSourceFiles();
}

async function loadAverage() {
  const params = new URLSearchParams({
    project_id: $("averageProject").value,
    stage: $("averageStage").value,
    discipline: $("averageDiscipline").value,
  });
  const data = await api(`/api/imported-items?${params.toString()}`);
  renderWeightedGroups(data.weighted_groups || []);
}

async function loadMaterialLibrary() {
  const data = await api("/api/material-library");
  $("materialStats").textContent = `${data.stats.sample_count || 0} 条 · 中位价 ${money(data.stats.median)} · 区间 ${money(data.stats.min)} / ${money(data.stats.max)}`;
  $("materialTable").querySelector("tbody").innerHTML = (data.rows || []).map((r) => `
    <tr><td class="name">${r.name || ""}</td><td>${r.spec || ""}</td><td>${r.brand || ""}</td><td>${r.unit || ""}</td><td class="num">${money(r.price)}</td><td class="num">${money(r.total_price)}</td><td>${r.project_name || ""}</td><td>${r.stage || ""}</td><td>${r.discipline || ""}</td><td>${r.price_year || ""}</td><td>${r.supplier || ""}</td></tr>
  `).join("");
}

async function loadLaborLibrary() {
  const data = await api("/api/labor-library");
  $("laborStats").textContent = `${data.stats.sample_count || 0} 条 · 均价 ${money(data.stats.avg)} · 区间 ${money(data.stats.min)} / ${money(data.stats.max)}`;
  $("laborTable").querySelector("tbody").innerHTML = (data.rows || []).map((r) => `
    <tr><td class="name">${r.item_name || ""}</td><td>${r.unit || ""}</td><td class="num">${qty(r.quantity)}</td><td class="num">${money(r.labor_unit_price)}</td><td class="num">${money(r.labor_total_price)}</td><td class="num">${money(r.comprehensive_unit_price)}</td><td class="num">${pct(r.labor_ratio)}</td><td>${r.project_name || ""}</td><td>${r.region || ""}</td><td>${r.stage || ""}</td><td>${r.discipline || ""}</td><td>${r.price_year || ""}</td></tr>
  `).join("");
}

async function loadIndicatorLibrary() {
  const data = await api("/api/indicator-library");
  $("indicatorStats").textContent = `导入合价核对值 ${money(data.total_imported)}`;
  $("projectIndicatorTable").querySelector("tbody").innerHTML = (data.projects || []).map((r) => `
    <tr><td>${r.project_name || ""}</td><td class="num">${qty(r.area)}</td><td class="num">${money(r.manual_total_cost)}</td><td class="num">${money(r.imported_total)}</td><td class="num">${money(r.unit_cost)}</td></tr>
  `).join("");
  const rows = [];
  (data.disciplines || []).forEach((r) => rows.push({...r, division: ""}));
  (data.divisions || []).forEach((r) => rows.push(r));
  $("disciplineIndicatorTable").querySelector("tbody").innerHTML = rows.map((r) => `
    <tr><td>${r.project_name || ""}</td><td>${r.discipline || ""}</td><td>${r.division || "专业汇总"}</td><td class="num">${money(r.total)}</td><td class="num">${money(r.unit_cost)}</td><td class="num">${pct(r.ratio)}</td></tr>
  `).join("");
}

async function loadStandardLibrary() {
  const data = await api("/api/standard-library");
  $("pendingStandardMeta").textContent = `${(data.pending || []).length} 组`;
  $("pendingStandardTable").querySelector("tbody").innerHTML = (data.pending || []).map((r) => `
    <tr><td class="name">${r.item_name || ""}</td><td>${r.short_name || ""}</td><td>${r.discipline || ""}</td><td>${r.unit || ""}</td><td class="num">${r.sample_count || 0}</td></tr>
  `).join("");
  $("ruleMeta").textContent = `${(data.rules || []).length} 条`;
  $("ruleTable").querySelector("tbody").innerHTML = (data.rules || []).map((r) => `
    <tr><td>${r.pattern || ""}</td><td>${r.standard_name || ""}</td><td>${r.scope || ""}</td><td>${r.created_at || ""}</td></tr>
  `).join("");
}

async function saveStandardRule() {
  const pattern = $("rulePattern").value.trim();
  const standardName = $("ruleStandardName").value.trim();
  if (!pattern || !standardName) return alert("请填写原始关键词和标准名称");
  const data = await api("/api/standard-rules", {
    method: "POST",
    body: JSON.stringify({ pattern, standard_name: standardName, scope: $("ruleScope").value }),
  });
  alert(`规则已保存，影响 ${data.affected} 条清单`);
  $("rulePattern").value = "";
  $("ruleStandardName").value = "";
  await loadStandardLibrary();
  await doSearch();
  await loadAverage();
}

async function loadAnalysisRecords() {
  const data = await api("/api/analysis-records");
  $("analysisMeta").textContent = `${(data.records || []).length} 条`;
  $("analysisList").innerHTML = (data.records || []).map((r) => `
    <div class="analysis-card"><strong>${r.query_text || "未命名分析"}</strong><span>${r.created_at || ""}</span><p>${r.edited_text || r.ai_text || ""}</p></div>
  `).join("") || `<div class="empty-state">暂无分析记录</div>`;
}

async function saveAnalysisRecord() {
  const title = $("analysisTitle").value.trim();
  const text = $("analysisText").value.trim();
  if (!title) return alert("请填写分析主题");
  await api("/api/analysis-records", {
    method: "POST",
    body: JSON.stringify({ query_text: title, edited_text: text, snapshot: { current_search_stats: $("statSamples").textContent } }),
  });
  $("analysisTitle").value = "";
  $("analysisText").value = "";
  await loadAnalysisRecords();
}

function renderWeightedGroups(groups) {
  $("weightedMeta").textContent = `${groups.length} 组`;
  $("weightedTable").querySelector("tbody").innerHTML = groups.map((r) => `
    <tr>
      <td>${r.discipline || ""}</td>
      <td class="name" title="${r.brief_name || ""}">${r.brief_name || ""}</td>
      <td>${r.unit || ""}</td>
      <td class="num">${r.sample_count || 0}</td>
      <td class="num">${r.project_count || 0}</td>
      <td class="num">${qty(r.quantity_sum)}</td>
      <td class="num">${money(r.weighted_avg)}</td>
      <td class="num">${money(r.min)}</td>
      <td class="num">${money(r.max)}</td>
    </tr>
  `).join("");
}

function renderSourceFiles(files) {
  $("sourceFileTable").querySelector("tbody").innerHTML = files.map((f) => `
    <tr>
      <td><input class="import-check" type="checkbox" value="${f.id}" /></td>
      <td>${f.imported_at || ""}</td>
      <td>${f.project_name || ""}</td>
      <td>${f.stage || ""}</td>
      <td>${f.discipline || ""}</td>
      <td class="name" title="${f.file_name || ""}">${f.file_name || ""}</td>
      <td class="num">${f.item_count || 0}</td>
      <td class="num">${money(f.total_price)}</td>
      <td>${f.provider || ""}</td>
    </tr>
  `).join("");
  $("selectAllImports").checked = false;
}

async function loadSourceFiles() {
  const params = new URLSearchParams({
    project_id: $("importedProject").value,
    stage: $("importedStage").value,
    discipline: $("importedDiscipline").value,
  });
  const data = await api(`/api/source-files?${params.toString()}`);
  renderSourceFiles(data.files || []);
}

async function deleteSelectedImports() {
  const ids = [...document.querySelectorAll(".import-check:checked")].map((el) => el.value);
  if (!ids.length) return alert("请先勾选要删除的导入批次");
  if (!confirm(`确定删除选中的 ${ids.length} 个导入批次吗？对应清单记录会从数据库移除，档案文件暂时保留。`)) return;
  const data = await api("/api/delete-source-files", {
    method: "POST",
    body: JSON.stringify({ ids }),
  });
  alert(`已删除 ${data.deleted} 个导入批次`);
  await bootstrap();
  await loadImported();
  await loadAverage();
  await loadMaterialLibrary();
  await loadLaborLibrary();
  await loadIndicatorLibrary();
  await loadStandardLibrary();
  await doSearch();
}

async function doSearch() {
  const params = new URLSearchParams({
    q: $("searchText").value.trim(),
    stage: $("stageFilter").value,
    discipline: $("disciplineFilter").value,
    price_year: $("yearFilter").value.trim(),
  });
  renderSearch(await api(`/api/search?${params.toString()}`));
}

async function createProject() {
  if (!$("projectName").value.trim()) return alert("请填写项目名称");
  await api("/api/projects", {
    method: "POST",
    body: JSON.stringify({
      name: $("projectName").value.trim(),
      region: $("projectRegion").value.trim(),
      project_type: $("projectType").value,
      total_area: $("totalArea").value.trim(),
      total_cost: $("totalCost").value.trim(),
      tags: $("projectTags").value.trim(),
    }),
  });
  ["projectName", "projectRegion", "totalArea", "totalCost", "projectTags"].forEach((id) => $(id).value = "");
  await bootstrap();
}

async function previewImport(allowNewVersion = false) {
  if (!$("importProject").value) return alert("请选择项目");
  $("previewBtn").disabled = true;
  setImportStatus("正在读取 Excel，请稍候...", "busy");
  const selectedFile = $("filePicker").files[0];
  try {
    if (selectedFile) {
    const form = new FormData();
    form.append("file", selectedFile);
    form.append("project_id", $("importProject").value);
    form.append("table_type", $("tableType").value);
    form.append("stage", $("importStage").value);
    form.append("discipline", $("importDiscipline").value);
    form.append("price_year", $("priceYear").value.trim());
    form.append("tax_status", $("taxStatus").value);
    form.append("provider", $("provider").value.trim());
    form.append("allow_new_version", allowNewVersion ? "true" : "false");
    const data = await api("/api/preview-upload", { method: "POST", body: form });
    if (data.duplicate) {
      if (confirm("这个文件已经导入过。是否作为新版本导入？")) return previewImport(true);
      return;
    }
    state.previewToken = data.token;
    $("filePath").value = data.uploaded_name || selectedFile.name;
    $("previewMeta").textContent = `文件：${data.uploaded_name || selectedFile.name} · Sheet：${data.sheet_name} · 表头第 ${data.header_row} 行 · 识别 ${data.row_count} 条`;
    setImportStatus(`预览完成：识别 ${data.row_count} 条`, "ok");
    $("importBtn").disabled = false;
    renderPreview(data.rows);
    return;
  }
  if (!$("filePath").value.trim()) {
    setImportStatus("请先选择 Excel 文件", "error");
    return alert("请点击“选择文件”，或手动填写 Excel 完整路径");
  }
  const data = await api("/api/preview", {
    method: "POST",
    body: JSON.stringify({
      project_id: $("importProject").value,
      path: $("filePath").value.trim().replace(/^["']|["']$/g, ""),
      table_type: $("tableType").value,
      stage: $("importStage").value,
      discipline: $("importDiscipline").value,
      price_year: $("priceYear").value.trim(),
      tax_status: $("taxStatus").value,
      provider: $("provider").value.trim(),
      allow_new_version: allowNewVersion,
    }),
  });
  if (data.duplicate) {
    if (confirm("这个文件已经导入过。是否作为新版本导入？")) return previewImport(true);
    return;
  }
  state.previewToken = data.token;
  $("previewMeta").textContent = `Sheet：${data.sheet_name} · 表头第 ${data.header_row} 行 · 识别 ${data.row_count} 条`;
  setImportStatus(`预览完成：识别 ${data.row_count} 条`, "ok");
  $("importBtn").disabled = false;
  renderPreview(data.rows);
  } catch (err) {
    setImportStatus(err.message || "预览失败", "error");
    throw err;
  } finally {
    $("previewBtn").disabled = false;
  }
}

async function confirmImport() {
  if (!state.previewToken) return;
  const data = await api("/api/import", {
    method: "POST",
    body: JSON.stringify({
      token: state.previewToken,
      project_id: $("importProject").value,
      table_type: $("tableType").value,
      stage: $("importStage").value,
      discipline: $("importDiscipline").value,
      price_year: $("priceYear").value.trim(),
      tax_status: $("taxStatus").value,
      provider: $("provider").value.trim(),
    }),
  });
  alert(`导入完成：${data.imported} 条`);
  state.previewToken = null;
  $("importBtn").disabled = true;
  await bootstrap();
  await loadImported();
  await loadAverage();
  await loadMaterialLibrary();
  await loadLaborLibrary();
  await loadIndicatorLibrary();
  await loadStandardLibrary();
  switchView("search");
  await doSearch();
}

function copyTable() {
  const header = ["清单名称", "单位", "工程量", "人工费", "主材费", "辅材费", "机械费", "综合单价", "项目", "阶段", "专业", "年份", "来源"];
  const lines = [header.join("\t")];
  state.lastRows.forEach((r) => {
    lines.push([r.item_name, r.unit, r.quantity, r.labor_unit_price, r.main_material_unit_price, r.aux_material_unit_price, r.machinery_unit_price, r.comprehensive_unit_price, r.project_name, r.stage, r.discipline, r.price_year, r.archive_path].map((v) => v ?? "").join("\t"));
  });
  navigator.clipboard.writeText(lines.join("\n"));
}

document.querySelectorAll(".nav").forEach((b) => b.addEventListener("click", () => switchView(b.dataset.view)));
$("createProjectBtn").addEventListener("click", () => runAction(createProject));
$("previewBtn").addEventListener("click", () => runAction(() => previewImport(false)));
$("importBtn").addEventListener("click", () => runAction(confirmImport));
$("searchBtn").addEventListener("click", () => runAction(doSearch));
$("loadImportedBtn").addEventListener("click", () => runAction(loadImported));
$("importedProject").addEventListener("change", () => runAction(loadImported));
$("importedStage").addEventListener("change", () => runAction(loadImported));
$("importedDiscipline").addEventListener("change", () => runAction(loadImported));
$("loadAverageBtn").addEventListener("click", () => runAction(loadAverage));
$("averageProject").addEventListener("change", () => runAction(loadAverage));
$("averageStage").addEventListener("change", () => runAction(loadAverage));
$("averageDiscipline").addEventListener("change", () => runAction(loadAverage));
$("deleteImportsBtn").addEventListener("click", () => runAction(deleteSelectedImports));
$("selectAllImports").addEventListener("change", () => {
  document.querySelectorAll(".import-check").forEach((el) => {
    el.checked = $("selectAllImports").checked;
  });
});
$("saveSettingsBtn").addEventListener("click", () => runAction(saveSettings));
$("saveRuleBtn").addEventListener("click", () => runAction(saveStandardRule));
$("saveAnalysisBtn").addEventListener("click", () => runAction(saveAnalysisRecord));
$("filePicker").addEventListener("change", () => {
  const selectedFile = $("filePicker").files[0];
  if (selectedFile) $("filePath").value = selectedFile.name;
});
$("searchText").addEventListener("keydown", (e) => { if (e.key === "Enter") runAction(doSearch); });
$("copyTableBtn").addEventListener("click", copyTable);
document.addEventListener("click", (e) => {
  if (e.target.matches(".source-btn")) alert(`来源档案：\n${e.target.dataset.path}`);
});

updateBeijingTime();
setInterval(updateBeijingTime, 1000);

bootstrap().then(async () => {
  await doSearch();
  await loadImported();
  await loadAverage();
  await loadMaterialLibrary();
  await loadLaborLibrary();
  await loadIndicatorLibrary();
  await loadStandardLibrary();
  await loadAnalysisRecords();
}).catch((err) => alert(err.message));
