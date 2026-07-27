const authView = document.querySelector("#authView");
const appView = document.querySelector("#appView");
const loginForm = document.querySelector("#loginForm");
const registerForm = document.querySelector("#registerForm");
const showLogin = document.querySelector("#showLogin");
const showRegister = document.querySelector("#showRegister");
const authMessage = document.querySelector("#authMessage");
const companyName = document.querySelector("#companyName");
const logoutButton = document.querySelector("#logout");

const form = document.querySelector("#entryForm");
const table = document.querySelector("#entriesTable");
const chart = document.querySelector("#categoryChart");
const incomeTotal = document.querySelector("#incomeTotal");
const expenseTotal = document.querySelector("#expenseTotal");
const balanceTotal = document.querySelector("#balanceTotal");
const topCategory = document.querySelector("#topCategory");
const topDepartment = document.querySelector("#topDepartment");
const monthFilter = document.querySelector("#monthFilter");
const typeFilter = document.querySelector("#typeFilter");
const departmentFilter = document.querySelector("#departmentFilter");
const exportPdf = document.querySelector("#exportPdf");
const exportCsv = document.querySelector("#exportCsv");
const clearData = document.querySelector("#clearData");

let entries = [];

const money = new Intl.NumberFormat("pt-BR", {
  style: "currency",
  currency: "BRL",
});

document.querySelector("#date").value = new Date().toISOString().slice(0, 10);
monthFilter.value = new Date().toISOString().slice(0, 7);

function escapeHtml(value) {
  return String(value).replace(/[&<>"']/g, (char) => {
    const map = { "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#039;" };
    return map[char];
  });
}

function setAuthMessage(message, type = "error") {
  authMessage.textContent = message;
  authMessage.className = `form-message ${type}`;
}

async function api(path, options = {}) {
  let response;
  try {
    response = await fetch(path, {
      headers: { "Content-Type": "application/json", ...(options.headers || {}) },
      credentials: "same-origin",
      ...options,
    });
  } catch {
    throw new Error("Nao foi possivel conectar ao servidor. Rode python server.py e acesse http://127.0.0.1:8000.");
  }
  const data = await response.json().catch(() => ({}));
  if (!response.ok) {
    throw new Error(data.error || "Nao foi possivel concluir a acao. Verifique se o banco nao esta aberto no DB Browser.");
  }
  return data;
}

function toggleAuthMode(mode) {
  const isLogin = mode === "login";
  loginForm.classList.toggle("is-hidden", !isLogin);
  registerForm.classList.toggle("is-hidden", isLogin);
  showLogin.classList.toggle("is-active", isLogin);
  showRegister.classList.toggle("is-active", !isLogin);
  setAuthMessage("", "info");
}

function showApp(user) {
  authView.classList.add("is-hidden");
  appView.classList.remove("is-hidden");
  companyName.textContent = `${user.company} - ${user.name}`;
}

function showAuth() {
  authView.classList.remove("is-hidden");
  appView.classList.add("is-hidden");
  entries = [];
  render();
}

async function loadEntries() {
  const data = await api("/api/entries");
  entries = data.entries;
  render();
}

function getVisibleEntries() {
  return entries
    .filter((entry) => !monthFilter.value || entry.date.startsWith(monthFilter.value))
    .filter((entry) => typeFilter.value === "all" || entry.type === typeFilter.value)
    .filter((entry) => departmentFilter.value === "all" || entry.department === departmentFilter.value)
    .sort((a, b) => b.date.localeCompare(a.date));
}

function calculateTotals(list) {
  return list.reduce(
    (totals, entry) => {
      if (entry.type === "income") {
        totals.income += entry.amount;
      } else {
        totals.expense += entry.amount;
        totals.byCategory[entry.category] = (totals.byCategory[entry.category] || 0) + entry.amount;
        totals.byDepartment[entry.department] = (totals.byDepartment[entry.department] || 0) + entry.amount;
      }
      return totals;
    },
    { income: 0, expense: 0, byCategory: {}, byDepartment: {} }
  );
}

function renderSummary(list) {
  const totals = calculateTotals(list);
  const categories = Object.entries(totals.byCategory).sort((a, b) => b[1] - a[1]);
  const departments = Object.entries(totals.byDepartment).sort((a, b) => b[1] - a[1]);

  incomeTotal.textContent = money.format(totals.income);
  expenseTotal.textContent = money.format(totals.expense);
  balanceTotal.textContent = money.format(totals.income - totals.expense);
  topCategory.textContent = categories.length ? categories[0][0] : "-";
  topDepartment.textContent = departments.length ? departments[0][0] : "-";

  renderChart(categories, totals.expense);
  renderDepartmentChart(departments, totals.expense);
}

function renderChart(categories, totalExpense) {
  if (!categories.length) {
    chart.innerHTML = '<p class="empty-state">Nenhuma despesa encontrada para o filtro atual.</p>';
    return;
  }
  chart.innerHTML = categories
    .map(([category, amount]) => {
      const percent = totalExpense ? Math.round((amount / totalExpense) * 100) : 0;
      return `
        <div class="bar-row">
          <div class="bar-label">
            <strong>${escapeHtml(category)}</strong>
            <span>${money.format(amount)} (${percent}%)</span>
          </div>
          <div class="bar-track"><div class="bar-fill" style="width: ${percent}%"></div></div>
        </div>`;
    })
    .join("");
}

function renderDepartmentChart(departments, totalExpense) {
  const departmentChart = document.querySelector("#departmentChart");
  if (!departments.length) {
    departmentChart.innerHTML = '<p class="empty-state">Nenhuma despesa encontrada para o filtro atual.</p>';
    return;
  }
  departmentChart.innerHTML = departments
    .map(([department, amount]) => {
      const percent = totalExpense ? Math.round((amount / totalExpense) * 100) : 0;
      return `
        <div class="bar-row">
          <div class="bar-label">
            <strong>${escapeHtml(department)}</strong>
            <span>${money.format(amount)} (${percent}%)</span>
          </div>
          <div class="bar-track"><div class="bar-fill department-fill" style="width: ${percent}%"></div></div>
        </div>`;
    })
    .join("");
}

function renderTable(list) {
  if (!list.length) {
    table.innerHTML = `<tr><td colspan="7" class="empty-state">Nenhum lancamento encontrado.</td></tr>`;
    return;
  }
  table.innerHTML = list
    .map(
      (entry) => `
        <tr>
          <td>${new Date(`${entry.date}T00:00:00`).toLocaleDateString("pt-BR")}</td>
          <td>${escapeHtml(entry.description)}</td>
          <td>${escapeHtml(entry.category)}</td>
          <td>${escapeHtml(entry.department)}</td>
          <td><span class="badge ${entry.type}">${entry.type === "income" ? "Receita" : "Despesa"}</span></td>
          <td>${money.format(entry.amount)}</td>
          <td><button class="delete-btn" type="button" data-id="${entry.id}">Excluir</button></td>
        </tr>`
    )
    .join("");
}

function render() {
  renderDepartmentOptions();
  const visibleEntries = getVisibleEntries();
  renderSummary(visibleEntries);
  renderTable(visibleEntries);
}

function renderDepartmentOptions() {
  const currentValue = departmentFilter.value || "all";
  const departments = [...new Set(entries.map((entry) => entry.department).filter(Boolean))].sort();
  const options = ['<option value="all">Todos departamentos</option>']
    .concat(departments.map((d) => `<option value="${escapeHtml(d)}">${escapeHtml(d)}</option>`))
    .join("");
  departmentFilter.innerHTML = options;
  departmentFilter.value = departments.includes(currentValue) ? currentValue : "all";
}

showLogin.addEventListener("click", () => toggleAuthMode("login"));
showRegister.addEventListener("click", () => toggleAuthMode("register"));

loginForm.addEventListener("submit", async (event) => {
  event.preventDefault();
  const data = Object.fromEntries(new FormData(loginForm));
  try {
    const result = await api("/api/login", { method: "POST", body: JSON.stringify(data) });
    loginForm.reset();
    showApp(result.user);
    await loadEntries();
  } catch (error) {
    setAuthMessage(error.message);
  }
});

registerForm.addEventListener("submit", async (event) => {
  event.preventDefault();
  const data = Object.fromEntries(new FormData(registerForm));
  try {
    const result = await api("/api/register", { method: "POST", body: JSON.stringify(data) });
    registerForm.reset();
    showApp(result.user);
    await loadEntries();
  } catch (error) {
    setAuthMessage(error.message);
  }
});

logoutButton.addEventListener("click", async () => {
  await api("/api/logout", { method: "POST" });
  showAuth();
});

form.addEventListener("submit", async (event) => {
  event.preventDefault();
  const data = Object.fromEntries(new FormData(form));
  try {
    const result = await api("/api/entries", {
      method: "POST",
      body: JSON.stringify({
        description: data.description.trim(),
        amount: Number(data.amount),
        date: data.date,
        type: data.type,
        category: data.category,
        department: data.department,
      }),
    });
    entries.push(result.entry);
    form.reset();
    document.querySelector("#date").value = new Date().toISOString().slice(0, 10);
    render();
  } catch (error) {
    alert(error.message);
  }
});

table.addEventListener("click", async (event) => {
  const button = event.target.closest(".delete-btn");
  if (!button) return;
  try {
    await api(`/api/entries/${button.dataset.id}`, { method: "DELETE" });
    entries = entries.filter((entry) => String(entry.id) !== button.dataset.id);
    render();
  } catch (error) {
    alert(error.message);
  }
});

monthFilter.addEventListener("input", render);
typeFilter.addEventListener("change", render);
departmentFilter.addEventListener("change", render);

exportPdf.addEventListener("click", () => {
  const params = new URLSearchParams();
  if (monthFilter.value) params.set("month", monthFilter.value);
  if (typeFilter.value !== "all") params.set("type", typeFilter.value);
  if (departmentFilter.value !== "all") params.set("department", departmentFilter.value);
  window.open(`/report?${params.toString()}`, "_blank");
});

exportCsv.addEventListener("click", () => {
  const rows = [
    ["Data", "Descricao", "Categoria", "Departamento", "Tipo", "Valor"],
    ...getVisibleEntries().map((entry) => [
      entry.date,
      entry.description,
      entry.category,
      entry.department,
      entry.type === "income" ? "Receita" : "Despesa",
      entry.amount.toFixed(2).replace(".", ","),
    ]),
  ];
  const csv = rows.map((row) => row.map((cell) => `"${String(cell).replaceAll('"', '""')}"`).join(";")).join("\n");
  const blob = new Blob([csv], { type: "text/csv;charset=utf-8" });
  const link = document.createElement("a");
  link.href = URL.createObjectURL(blob);
  link.download = "lancamentos-financeiros.csv";
  link.click();
  URL.revokeObjectURL(link.href);
});

clearData.addEventListener("click", async () => {
  if (!confirm("Tem certeza que deseja apagar todos os lancamentos?")) return;
  try {
    await api("/api/entries", { method: "DELETE" });
    entries = [];
    render();
  } catch (error) {
    alert(error.message);
  }
});

async function init() {
  try {
    const result = await api("/api/me");
    showApp(result.user);
    await loadEntries();
  } catch {
    showAuth();
  }
}

render();
init();

// ── Importação de planilha ────────────────────────────────────────────────

const importBtn = document.querySelector("#importBtn");
const importModal = document.querySelector("#importModal");
const importFileInput = document.querySelector("#importFileInput");
const importPreviewWrap = document.querySelector("#importPreviewWrap");
const importPreviewTable = document.querySelector("#importPreviewTable");
const importConfirmBtn = document.querySelector("#importConfirmBtn");
const importResultMsg = document.querySelector("#importResultMsg");
const importHint = document.querySelector("#importHint");

function openImportModal() {
  importModal.classList.remove("is-hidden");
  importFileInput.value = "";
  importPreviewWrap.classList.add("is-hidden");
  importPreviewTable.innerHTML = "";
  importConfirmBtn.disabled = true;
  importResultMsg.textContent = "";
  importResultMsg.className = "import-result";
  importHint.classList.remove("is-hidden");
  const oldList = importModal.querySelector(".import-errors");
  if (oldList) oldList.remove();
}

function closeImportModal() {
  importModal.classList.add("is-hidden");
}

function buildPreviewTable(rows) {
  if (!rows.length) return;
  const headers = Object.keys(rows[0]);
  const thead = document.createElement("thead");
  thead.innerHTML = `<tr>${headers.map((h) => `<th>${escapeHtml(h)}</th>`).join("")}</tr>`;
  const tbody = document.createElement("tbody");
  tbody.innerHTML = rows.slice(0, 5)
    .map((row) => `<tr>${headers.map((h) => `<td>${escapeHtml(String(row[h] ?? ""))}</td>`).join("")}</tr>`)
    .join("");
  importPreviewTable.innerHTML = "";
  importPreviewTable.appendChild(thead);
  importPreviewTable.appendChild(tbody);
  importPreviewWrap.classList.remove("is-hidden");
}

function parseCsvPreview(text) {
  const lines = text.split(/\r?\n/).filter((l) => l.trim());
  if (!lines.length) return [];
  const sep = lines[0].includes(";") ? ";" : ",";
  function splitLine(line) {
    const result = [];
    let current = "", inQuotes = false;
    for (const ch of line) {
      if (ch === '"') { inQuotes = !inQuotes; }
      else if (ch === sep && !inQuotes) { result.push(current.trim()); current = ""; }
      else { current += ch; }
    }
    result.push(current.trim());
    return result;
  }
  const headers = splitLine(lines[0]);
  return lines.slice(1, 6).map((line) => {
    const values = splitLine(line);
    const row = {};
    headers.forEach((h, i) => { row[h] = values[i] ?? ""; });
    return row;
  });
}

importFileInput.addEventListener("change", () => {
  const file = importFileInput.files[0];
  if (!file) return;
  const ext = file.name.split(".").pop().toLowerCase();
  importResultMsg.textContent = "";
  importResultMsg.className = "import-result";
  const oldList = importModal.querySelector(".import-errors");
  if (oldList) oldList.remove();
  if (ext !== "xlsx" && ext !== "csv") {
    importResultMsg.textContent = "Formato não suportado. Use .xlsx ou .csv.";
    importResultMsg.className = "import-result error";
    importConfirmBtn.disabled = true;
    importPreviewWrap.classList.add("is-hidden");
    return;
  }
  importConfirmBtn.disabled = false;
  if (ext === "csv") {
    const reader = new FileReader();
    reader.onload = (e) => buildPreviewTable(parseCsvPreview(e.target.result));
    reader.readAsText(file, "UTF-8");
  } else {
    importPreviewWrap.classList.add("is-hidden");
    importHint.classList.remove("is-hidden");
  }
});

importConfirmBtn.addEventListener("click", async () => {
  const file = importFileInput.files[0];
  if (!file) return;
  importConfirmBtn.disabled = true;
  importConfirmBtn.textContent = "Importando...";
  importResultMsg.textContent = "";
  importResultMsg.className = "import-result";
  const oldList = importModal.querySelector(".import-errors");
  if (oldList) oldList.remove();
  try {
    const formData = new FormData();
    formData.append("file", file);
    let response;
    try {
      response = await fetch("/api/import", { method: "POST", credentials: "same-origin", body: formData });
    } catch {
      throw new Error("Nao foi possivel conectar ao servidor.");
    }
    const data = await response.json().catch(() => ({}));
    if (!response.ok) throw new Error(data.error || "Erro na importação.");
    const { inserted, errors } = data;
    if (inserted > 0) {
      importResultMsg.textContent = `${inserted} lançamento${inserted !== 1 ? "s" : ""} importado${inserted !== 1 ? "s" : ""} com sucesso.`;
      importResultMsg.className = "import-result success";
      await loadEntries();
    } else {
      importResultMsg.textContent = "Nenhum lançamento foi importado.";
      importResultMsg.className = "import-result error";
    }
    if (errors && errors.length) {
      const ul = document.createElement("ul");
      ul.className = "import-errors";
      errors.forEach(({ message }) => {
        const li = document.createElement("li");
        li.textContent = message;
        ul.appendChild(li);
      });
      importResultMsg.insertAdjacentElement("afterend", ul);
    }
  } catch (error) {
    importResultMsg.textContent = error.message;
    importResultMsg.className = "import-result error";
  } finally {
    importConfirmBtn.disabled = false;
    importConfirmBtn.textContent = "Importar";
  }
});

importBtn.addEventListener("click", openImportModal);
document.querySelector("#importCancelBtn").addEventListener("click", closeImportModal);
document.querySelector("#importCancelBtn2").addEventListener("click", closeImportModal);
importModal.addEventListener("click", (e) => { if (e.target === importModal) closeImportModal(); });
document.addEventListener("keydown", (e) => {
  if (e.key === "Escape" && !importModal.classList.contains("is-hidden")) closeImportModal();
});
