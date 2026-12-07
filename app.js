"use strict";

const STORAGE_KEY = "akts-defteri-v1";
const DEFAULT_HOURS_PER_ECTS = 30;

const workspace = document.querySelector("#workspace");
const teamList = document.querySelector("#team-list");
const notebookList = document.querySelector("#notebook-list");
const toast = document.querySelector("#toast");

let activeStorageKey = STORAGE_KEY;
let teamsContext = null;
let state = emptyState();
let activePage = "notebook";
let creatingNotebook = false;
let toastTimer;

function emptyState() {
  return { teams: [], notebooks: [], selectedTeamId: null, selectedNotebookId: null };
}

function loadState(key = activeStorageKey) {
  try {
    const saved = localStorage.getItem(key);
    if (!saved) return emptyState();

    const parsed = JSON.parse(saved);
    if (!parsed || !Array.isArray(parsed.teams) || !Array.isArray(parsed.notebooks)) {
      throw new Error("Kaydedilmiş defter verisi beklenen biçimde değil.");
    }

    return {
      teams: parsed.teams,
      notebooks: parsed.notebooks,
      selectedTeamId: parsed.selectedTeamId || parsed.teams[0]?.id || null,
      selectedNotebookId: parsed.selectedNotebookId || null
    };
  } catch (error) {
    console.error("AKTS Defteri verileri okunamadı.", error);
    window.setTimeout(() => showToast("Kayıtlı veriler okunamadı. Tarayıcı depolama alanını kontrol edin."), 0);
    return emptyState();
  }
}

function saveState() {
  try {
    localStorage.setItem(activeStorageKey, JSON.stringify(state));
    return true;
  } catch (error) {
    console.error("AKTS Defteri verileri kaydedilemedi.", error);
    showToast("Kaydedilemedi. Tarayıcı depolama alanını kontrol edin.");
    return false;
  }
}

function id() {
  return typeof crypto !== "undefined" && crypto.randomUUID
    ? crypto.randomUUID()
    : `${Date.now()}-${Math.random().toString(16).slice(2)}`;
}

function escapeHTML(value) {
  return String(value).replace(/[&<>"']/g, (character) => ({
    "&": "&amp;",
    "<": "&lt;",
    ">": "&gt;",
    '"': "&quot;",
    "'": "&#39;"
  })[character]);
}

function currentTeam() {
  return state.teams.find((team) => team.id === state.selectedTeamId) || null;
}

function currentNotebook() {
  return state.notebooks.find((notebook) => notebook.id === state.selectedNotebookId) || null;
}

function formatNumber(number, maximumFractionDigits = 2) {
  return new Intl.NumberFormat("tr-TR", { maximumFractionDigits }).format(number);
}

function showToast(message) {
  toast.textContent = message;
  toast.classList.add("is-visible");
  window.clearTimeout(toastTimer);
  toastTimer = window.setTimeout(() => toast.classList.remove("is-visible"), 2800);
}

async function initializeTeamsContext() {
  if (window.self === window.top) return;
  if (!window.microsoftTeams) {
    teamsContext = { error: "Teams SDK yüklenemedi. İnternet bağlantısını kontrol edin ve sekmeyi yeniden yükleyin." };
    return;
  }

  try {
    await window.microsoftTeams.app.initialize();
    const context = await window.microsoftTeams.app.getContext();
    if (context.page?.frameContext !== "content") return;

    const teamId = context.team?.groupId || context.team?.internalId;
    if (!teamId) {
      teamsContext = { error: "Teams ekip bilgisi alınamadı. Sekmeyi bir ekip kanalına yeniden ekleyin." };
      return;
    }

    const tenantId = context.user?.tenant?.id || "tenant";
    teamsContext = {
      teamId: String(teamId),
      teamName: String(context.team?.displayName || "Teams ekibi")
    };
    activeStorageKey = `${STORAGE_KEY}:${encodeURIComponent(tenantId)}:${encodeURIComponent(teamsContext.teamId)}`;
    state = loadState();
    state.teams = state.teams.filter((team) => team.id === teamsContext.teamId);
    state.notebooks = state.notebooks.filter((notebook) => notebook.teamId === teamsContext.teamId);
    if (!state.teams.length) {
      state.teams.push({ id: teamsContext.teamId, name: teamsContext.teamName });
    }
    state.selectedTeamId = teamsContext.teamId;
    if (!state.notebooks.some((notebook) => notebook.id === state.selectedNotebookId)) {
      state.selectedNotebookId = state.notebooks.find((notebook) => notebook.teamId === teamsContext.teamId)?.id || null;
    }
    saveState();
  } catch (error) {
    console.error("Teams sekme bağlamı alınamadı.", error);
    teamsContext = { error: "Teams bağlamı alınamadı. Sekmeyi yeniden yükleyin." };
  }
}

function renderSidebar() {
  document.querySelector("#create-team-form").hidden = Boolean(teamsContext);
  document.querySelector(".sidebar-note").textContent = teamsContext
    ? "Bu ekipteki defterler yalnızca bu tarayıcıda saklanır; diğer üyelerle paylaşılmaz."
    : "Defterler bu tarayıcıda saklanır.";
  document.querySelector(".save-indicator").lastChild.textContent = teamsContext
    ? ` Teams · ${teamsContext.teamName || "bağlam alınamadı"}`
    : " Yerel çalışma alanı";

  teamList.innerHTML = state.teams.length
    ? state.teams.map((team) => `
      <button class="team-item${team.id === state.selectedTeamId ? " is-selected" : ""}"
        type="button" data-team-id="${escapeHTML(team.id)}"
        aria-pressed="${team.id === state.selectedTeamId}">
        ${escapeHTML(team.name)}
      </button>
    `).join("")
    : '<p class="formula-note">Henüz ekip yok.</p>';

  const notebooks = state.notebooks.filter((notebook) => notebook.teamId === state.selectedTeamId);
  notebookList.innerHTML = notebooks.length
    ? notebooks.map((notebook) => `
      <button class="notebook-item${notebook.id === state.selectedNotebookId ? " is-selected" : ""}"
        type="button" data-notebook-id="${escapeHTML(notebook.id)}"
        aria-pressed="${notebook.id === state.selectedNotebookId}">
        ${escapeHTML(notebook.courseName)}
      </button>
    `).join("")
    : '<p class="formula-note">Bu ekipte henüz defter yok.</p>';
}

function render() {
  renderSidebar();
  document.querySelectorAll(".tab-button").forEach((button) => {
    const selected = button.dataset.page === activePage;
    button.classList.toggle("is-active", selected);
    button.setAttribute("aria-current", selected ? "page" : "false");
  });

  if (activePage === "practice") {
    document.querySelector("#page-title").textContent = "Hesaplama alıştırması";
    renderPractice();
  } else {
    document.querySelector("#page-title").textContent = currentNotebook()?.courseName || "AKTS Defteri";
    renderNotebookPage();
  }
}

function renderNotebookPage() {
  if (teamsContext?.error) {
    workspace.innerHTML = `
      <div class="empty-state">
        <div class="empty-icon" aria-hidden="true">!</div>
        <h2>Teams ekip bilgisi gerekli</h2>
        <p>${escapeHTML(teamsContext.error)}</p>
      </div>
    `;
    return;
  }

  if (!state.teams.length) {
    workspace.innerHTML = `
      <div class="empty-state">
        <div class="empty-icon" aria-hidden="true">+</div>
        <h2>Önce bir ekip oluşturun</h2>
        <p>Ekipler, ders defterlerini bir arada tutar. Sol menüden ekibinizi oluşturup ilk ders defterinizi ekleyin.</p>
      </div>
    `;
    return;
  }

  if (creatingNotebook || !currentNotebook()) {
    renderCreateNotebook();
    return;
  }

  renderWorkbook(currentNotebook());
}

function renderCreateNotebook() {
  const team = currentTeam();
  workspace.innerHTML = `
    <form id="create-notebook-form" class="card new-notebook-card">
      <div class="card-heading">
        <div>
          <h2>Yeni ders defteri</h2>
          <p>Bir dersi seçin; dönemlik iş yükünü daha sonra deftere ekleyebilirsiniz.</p>
        </div>
      </div>
      <div class="field-grid">
        <label class="field">Ders adı
          <input name="courseName" maxlength="100" placeholder="Örn. Eğitimde Ölçme ve Değerlendirme" required>
        </label>
        <label class="field">Ekip
          <select name="teamId" required>
            ${state.teams.map((item) => `
              <option value="${escapeHTML(item.id)}" ${item.id === team?.id ? "selected" : ""}>
                ${escapeHTML(item.name)}
              </option>
            `).join("")}
          </select>
        </label>
        <label class="field">Dersi yürüten öğretim elemanı
          <input name="instructor" maxlength="100" placeholder="Ad Soyad">
        </label>
        <label class="field">Dönem
          <input name="term" maxlength="60" placeholder="Örn. 2026–2027 Güz">
        </label>
      </div>
      <div class="form-footer">
        <button class="secondary-button" type="button" data-action="cancel-create">İptal</button>
        <button class="primary-button" type="submit">Defter oluştur</button>
      </div>
    </form>
  `;
}

function renderWorkbook(notebook) {
  const activities = notebook.activities || [];
  const activityRows = activities.map((activity) => activityRow(activity)).join("");
  const team = state.teams.find((item) => item.id === notebook.teamId);

  workspace.innerHTML = `
    <form id="workbook-form" data-notebook-id="${escapeHTML(notebook.id)}">
      <section class="card">
        <div class="card-heading">
          <div>
            <h2>Ders bilgileri</h2>
            <p>${escapeHTML(team?.name || "Ekip")}${notebook.term ? ` · ${escapeHTML(notebook.term)}` : ""}</p>
          </div>
        </div>
        <div class="field-grid">
          <label class="field">Ders adı
            <input name="courseName" maxlength="100" value="${escapeHTML(notebook.courseName)}" required>
          </label>
          <label class="field">Dersi yürüten öğretim elemanı
            <input name="instructor" maxlength="100" value="${escapeHTML(notebook.instructor || "")}" placeholder="Ad Soyad">
          </label>
          <label class="field">Dönem
            <input name="term" maxlength="60" value="${escapeHTML(notebook.term || "")}" placeholder="Örn. 2026–2027 Güz">
          </label>
        </div>
      </section>

      <section class="card">
        <div class="card-heading workload-header">
          <div>
            <h2>Dönemlik öğrenci iş yükü</h2>
            <p>Her etkinliğin saatini ve kaç hafta tekrarlandığını girin.</p>
          </div>
          <label class="rate-field">Saat / 1 AKTS
            <input name="hoursPerEcts" type="number" min="1" step="1"
              value="${escapeHTML(notebook.hoursPerEcts || DEFAULT_HOURS_PER_ECTS)}" aria-label="Bir AKTS için saat">
          </label>
        </div>
        <div class="table-wrap">
          <table class="workload-table">
            <thead>
              <tr><th>Öğrenme etkinliği</th><th>Saat / hafta</th><th>Hafta</th><th>Toplam saat</th><th></th></tr>
            </thead>
            <tbody id="activity-rows">${activityRows}</tbody>
          </table>
        </div>
        <div class="table-actions">
          <button class="plain-button" type="button" data-action="add-activity">+ Etkinlik ekle</button>
          <span id="activity-count" class="formula-note">${activities.length} etkinlik</span>
        </div>
        <div class="summary-grid">
          <div class="summary-box">
            <span class="summary-label">Toplam dönemlik iş yükü</span>
            <span id="total-hours" class="summary-value">0 saat</span>
          </div>
          <div class="summary-box highlight">
            <span class="summary-label">Tahmini AKTS</span>
            <span id="total-ects" class="summary-value">0</span>
          </div>
        </div>
        <p class="formula-note">Hesaplama: toplam dönemlik iş yükü saati ÷ saat/AKTS. Kurumunuzun kabul ettiği dönüşüm değerini kullanın.</p>
        <p class="disclaimer">Bu sonuç bir tahmindir; nihai AKTS değeri kurumunuzun ve programınızın onay süreçlerine göre belirlenmelidir.</p>
        <div class="form-footer">
          <button class="primary-button" type="submit">Defteri kaydet</button>
        </div>
      </section>
    </form>
  `;
  updateSummary();
}

function activityRow(activity = {}) {
  return `
    <tr>
      <td><input name="activityName" maxlength="120" value="${escapeHTML(activity.name || "")}" placeholder="Örn. Ders hazırlığı" aria-label="Etkinlik adı"></td>
      <td><input name="hours" type="number" min="0" step="0.5" value="${escapeHTML(activity.hours ?? "")}" placeholder="0" aria-label="Saat / hafta"></td>
      <td><input name="weeks" type="number" min="0" step="1" value="${escapeHTML(activity.weeks ?? "")}" placeholder="0" aria-label="Hafta sayısı"></td>
      <td class="row-total">0 saat</td>
      <td><button class="remove-row" type="button" data-action="remove-activity" aria-label="Etkinliği sil">×</button></td>
    </tr>
  `;
}

function readActivityInputs() {
  return [...document.querySelectorAll("#activity-rows tr")].map((row) => {
    const hours = Number(row.querySelector('[name="hours"]').value) || 0;
    const weeks = Number(row.querySelector('[name="weeks"]').value) || 0;
    return { row, name: row.querySelector('[name="activityName"]').value.trim(), hours, weeks };
  });
}

function updateSummary() {
  if (!document.querySelector("#workbook-form")) return;
  const activities = readActivityInputs();
  const totalHours = activities.reduce((sum, item) => sum + item.hours * item.weeks, 0);
  const hoursPerEcts = Number(document.querySelector('[name="hoursPerEcts"]').value);
  const estimatedEcts = hoursPerEcts > 0 ? totalHours / hoursPerEcts : 0;

  activities.forEach(({ row, hours, weeks }) => {
    row.querySelector(".row-total").textContent = `${formatNumber(hours * weeks)} saat`;
  });
  document.querySelector("#activity-count").textContent = `${activities.length} etkinlik`;
  document.querySelector("#total-hours").textContent = `${formatNumber(totalHours)} saat`;
  document.querySelector("#total-ects").textContent = hoursPerEcts > 0 ? formatNumber(estimatedEcts) : "—";
}

function renderPractice() {
  workspace.innerHTML = `
    <section class="card practice-card">
      <p class="practice-kicker">Alıştırma 1 · İş yükünden AKTS’ye</p>
      <div class="card-heading">
        <div>
          <h2>Bir dersin iş yükünü hesaplayın</h2>
          <p>Önce kendiniz hesaplayın; yanıtınızdan sonra çözüm adımlarını birlikte görelim.</p>
        </div>
      </div>
      <div class="practice-problem">
        Bir öğrencinin dönem boyunca bu ders için harcadığı toplam zaman <strong>120 saattir</strong>.
        Bu kurumda <strong>1 AKTS = 30 saat</strong> kabul ediliyor. Ders kaç AKTS olmalıdır?
      </div>
      <form id="practice-form">
        <div class="answer-row">
          <label class="field">Tahmini AKTS
            <input class="practice-answer" name="answer" type="number" min="0" step="0.01" placeholder="Yanıtınız" required>
          </label>
          <button class="primary-button" type="submit">Yanıtı kontrol et</button>
        </div>
      </form>
      <div id="answer-feedback" class="answer-feedback" role="status" aria-live="polite"></div>
      <p class="formula-note">Hatırlatma: AKTS, öğrencinin toplam iş yükünü esas alır; yalnızca ders saatlerini değil, hazırlık ve değerlendirme çalışmalarını da düşünün.</p>
    </section>
  `;
}

document.querySelector("#create-team-form").addEventListener("submit", (event) => {
  event.preventDefault();
  if (teamsContext) return;
  const input = event.currentTarget.elements.teamName;
  const name = input.value.trim();
  if (!name) return;

  const team = { id: id(), name };
  state.teams.push(team);
  state.selectedTeamId = team.id;
  state.selectedNotebookId = null;
  creatingNotebook = true;
  if (!saveState()) return;
  event.currentTarget.reset();
  render();
});

document.querySelector("#new-notebook-button").addEventListener("click", () => {
  if (!state.teams.length) {
    showToast("Önce bir ekip oluşturun.");
    return;
  }
  activePage = "notebook";
  creatingNotebook = true;
  render();
});

teamList.addEventListener("click", (event) => {
  const button = event.target.closest("[data-team-id]");
  if (!button) return;
  if (teamsContext && button.dataset.teamId !== teamsContext.teamId) return;
  state.selectedTeamId = button.dataset.teamId;
  state.selectedNotebookId = state.notebooks.find((notebook) => notebook.teamId === state.selectedTeamId)?.id || null;
  creatingNotebook = false;
  saveState();
  initializeTeamsContext().finally(render);
});

notebookList.addEventListener("click", (event) => {
  const button = event.target.closest("[data-notebook-id]");
  if (!button) return;
  state.selectedNotebookId = button.dataset.notebookId;
  creatingNotebook = false;
  saveState();
  render();
});

document.querySelector(".tabs").addEventListener("click", (event) => {
  const button = event.target.closest("[data-page]");
  if (!button) return;
  activePage = button.dataset.page;
  render();
});

workspace.addEventListener("submit", (event) => {
  event.preventDefault();
  if (event.target.id === "create-notebook-form") {
    const formData = new FormData(event.target);
    const courseName = String(formData.get("courseName")).trim();
    if (!courseName) return;
    const notebook = {
      id: id(),
      teamId: String(formData.get("teamId")),
      courseName,
      instructor: String(formData.get("instructor") || "").trim(),
      term: String(formData.get("term") || "").trim(),
      hoursPerEcts: DEFAULT_HOURS_PER_ECTS,
      activities: []
    };
    state.notebooks.push(notebook);
    state.selectedTeamId = notebook.teamId;
    state.selectedNotebookId = notebook.id;
    creatingNotebook = false;
    if (!saveState()) return;
    render();
    showToast("Ders defteri oluşturuldu.");
    return;
  }

  if (event.target.id === "workbook-form") {
    const form = event.target;
    const notebook = state.notebooks.find((item) => item.id === form.dataset.notebookId);
    if (!notebook) {
      showToast("Ders defteri bulunamadı.");
      return;
    }
    const formData = new FormData(form);
    const hoursPerEcts = Number(formData.get("hoursPerEcts"));
    if (!Number.isFinite(hoursPerEcts) || hoursPerEcts <= 0) {
      showToast("Saat/AKTS değeri sıfırdan büyük olmalıdır.");
      return;
    }
    notebook.courseName = String(formData.get("courseName")).trim();
    notebook.instructor = String(formData.get("instructor") || "").trim();
    notebook.term = String(formData.get("term") || "").trim();
    notebook.hoursPerEcts = hoursPerEcts;
    notebook.activities = readActivityInputs()
      .filter((activity) => activity.name || activity.hours > 0 || activity.weeks > 0)
      .map(({ name, hours, weeks }) => ({ name, hours, weeks }));
    if (!saveState()) return;
    render();
    showToast("Ders defteri kaydedildi.");
  }

  if (event.target.id === "practice-form") {
    const answer = Number(new FormData(event.target).get("answer"));
    const feedback = document.querySelector("#answer-feedback");
    const correct = Number.isFinite(answer) && Math.abs(answer - 4) < 0.01;
    feedback.className = `answer-feedback ${correct ? "is-correct" : "is-incorrect"}`;
    feedback.textContent = correct
      ? "Doğru! 120 saat ÷ 30 saat/AKTS = 4 AKTS. Toplam öğrenci iş yükünü, kurumun saat/AKTS dönüşüm değerine böldük."
      : "Henüz değil. Toplam iş yükünü saat/AKTS değerine bölün: 120 ÷ 30. Yeniden deneyin.";
  }
});

workspace.addEventListener("click", (event) => {
  const button = event.target.closest("[data-action]");
  if (!button) return;

  if (button.dataset.action === "cancel-create") {
    creatingNotebook = false;
    render();
  } else if (button.dataset.action === "add-activity") {
    document.querySelector("#activity-rows").insertAdjacentHTML("beforeend", activityRow());
    updateSummary();
  } else if (button.dataset.action === "remove-activity") {
    button.closest("tr").remove();
    updateSummary();
  }
});

workspace.addEventListener("input", (event) => {
  if (event.target.closest("#workbook-form")) updateSummary();
});

render();
