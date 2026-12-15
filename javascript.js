/* People Database - OneDrive Excel storage
 *
 * Excel workbook format:
 *   File: database.xlsx (in the signed-in user's OneDrive root)
 *   Sheet: People
 *   Columns: id | name | gender | phone number
 *
 * This implementation downloads the workbook, edits it in the browser with
 * SheetJS, then uploads the updated .xlsx file to OneDrive using Microsoft Graph.
 * It uses delegated Files.ReadWrite permission and works with personal or
 * work/school OneDrive accounts that permit this permission.
 */

(() => {
  "use strict";

  const cfg = window.APP_CONFIG;
  const $ = (id) => document.getElementById(id);
  const state = { msal: null, account: null, people: [], workbookBytes: null, saving: false };

  const ui = {
    signIn: $("signInBtn"), signOut: $("signOutBtn"), status: $("connectionStatus"),
    statusText: $("statusText"), fileStatus: $("fileStatus"), form: $("personForm"),
    recordId: $("recordId"), name: $("name"), gender: $("gender"), phone: $("phone"),
    formTitle: $("formTitle"), saveBtn: $("saveBtn"), cancel: $("cancelEditBtn"),
    table: $("peopleTable"), search: $("searchInput"), refresh: $("refreshBtn"),
    message: $("message"), total: $("totalCount"), tableCount: $("tableCount"),
    showing: $("showingText"), lastAction: $("lastAction"), lastTime: $("lastActionTime"),
    overlay: $("busyOverlay"), busyText: $("busyText")
  };

  function setBusy(on, text = "Working...") {
    ui.busyText.textContent = text;
    ui.overlay.classList.toggle("hidden", !on);
    [ui.signIn, ui.signOut, ui.saveBtn, ui.refresh].forEach(b => { if (b) b.disabled = on; });
  }

  function notify(text, type = "info") {
    ui.message.textContent = text;
    ui.message.className = `message ${type}`;
    ui.message.classList.remove("hidden");
  }

  function setConnected(connected) {
    ui.status.classList.toggle("status-online", connected);
    ui.status.classList.toggle("status-offline", !connected);
    ui.statusText.textContent = connected ? (state.account?.name || "Connected") : "Not connected";
    ui.signIn.classList.toggle("hidden", connected);
    ui.signOut.classList.toggle("hidden", !connected);
  }

  function actionDone(label) {
    ui.lastAction.textContent = label;
    ui.lastTime.textContent = new Date().toLocaleString();
  }

  function escapeHtml(value) {
    return String(value ?? "").replace(/[&<>"']/g, c => ({
      "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;"
    })[c]);
  }

  function normalizeHeader(value) {
    return String(value ?? "").trim().toLowerCase().replace(/\s+/g, " ");
  }

  function readPeopleFromWorkbook(arrayBuffer) {
    const workbook = XLSX.read(arrayBuffer, { type: "array" });
    let sheet = workbook.Sheets[cfg.worksheetName];
    if (!sheet) {
      sheet = XLSX.utils.aoa_to_sheet([["id", "name", "gender", "phone number"]]);
      workbook.Sheets[cfg.worksheetName] = sheet;
      if (!workbook.SheetNames.includes(cfg.worksheetName)) workbook.SheetNames.push(cfg.worksheetName);
    }

    const rows = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: "" });
    if (!rows.length || rows[0].length === 0) {
      rows[0] = ["id", "name", "gender", "phone number"];
    }

    const headers = rows[0].map(normalizeHeader);
    const indexes = {
      id: headers.indexOf("id"),
      name: headers.indexOf("name"),
      gender: headers.indexOf("gender"),
      phone: headers.indexOf("phone number")
    };
    if (Object.values(indexes).some(i => i < 0)) {
      throw new Error(`The "${cfg.worksheetName}" sheet must have these columns in row 1: id, name, gender, phone number.`);
    }

    const people = rows.slice(1).filter(row => row.some(v => String(v).trim() !== "")).map(row => ({
      id: String(row[indexes.id] ?? "").trim(),
      name: String(row[indexes.name] ?? "").trim(),
      gender: String(row[indexes.gender] ?? "").trim(),
      phone: String(row[indexes.phone] ?? "").trim()
    }));
    return { workbook, people };
  }

  function buildWorkbookBytes(people) {
    const workbook = XLSX.utils.book_new();
    const rows = [["id", "name", "gender", "phone number"],
      ...people.map(p => [p.id, p.name, p.gender, p.phone])];
    const sheet = XLSX.utils.aoa_to_sheet(rows);
    sheet["!cols"] = [{ wch: 14 }, { wch: 28 }, { wch: 20 }, { wch: 24 }];
    XLSX.utils.book_append_sheet(workbook, sheet, cfg.worksheetName);
    return XLSX.write(workbook, { bookType: "xlsx", type: "array" });
  }

  async function getAccessToken() {
    if (!state.account) throw new Error("Please sign in with Microsoft first.");
    const request = { scopes: cfg.scopes, account: state.account };
    try {
      const result = await state.msal.acquireTokenSilent(request);
      return result.accessToken;
    } catch (error) {
      if (error instanceof msal.InteractionRequiredAuthError) {
        const result = await state.msal.acquireTokenPopup(request);
        return result.accessToken;
      }
      throw error;
    }
  }

  async function graph(path, options = {}) {
    const token = await getAccessToken();
    const response = await fetch(`https://graph.microsoft.com/v1.0${path}`, {
      ...options,
      headers: {
        Authorization: `Bearer ${token}`,
        ...(options.body ? { "Content-Type": options.contentType || "application/octet-stream" } : {}),
        ...options.headers
      }
    });
    if (!response.ok) {
      let detail = "";
      try { detail = (await response.json()).error?.message || ""; } catch (_) {}
      const error = new Error(detail || `Microsoft Graph error (${response.status})`);
      error.status = response.status;
      throw error;
    }
    return response;
  }

  async function getWorkbookDownloadUrl() {
    const encodedName = encodeURIComponent(cfg.workbookName);
    const response = await graph(`/me/drive/root:/${encodedName}?$select=id,name,eTag,%40microsoft.graph.downloadUrl`);
    return response.json();
  }

  async function downloadWorkbook() {
    const item = await getWorkbookDownloadUrl();
    const downloadUrl = item["@microsoft.graph.downloadUrl"];
    if (!downloadUrl) throw new Error("Microsoft Graph did not return a workbook download URL.");
    const response = await fetch(downloadUrl);
    if (!response.ok) throw new Error(`Could not download workbook (${response.status}).`);
    return await response.arrayBuffer();
  }

  async function uploadWorkbook(bytes) {
    const encodedName = encodeURIComponent(cfg.workbookName);
    await graph(`/me/drive/root:/${encodedName}:/content`, {
      method: "PUT",
      body: bytes,
      contentType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    });
  }

  async function loadDatabase() {
    setBusy(true, "Loading OneDrive workbook...");
    try {
      let bytes;
      try {
        bytes = await downloadWorkbook();
      } catch (error) {
        if (error.status !== 404) throw error;
        // First run: create the workbook automatically in the OneDrive root.
        bytes = buildWorkbookBytes([]);
        await uploadWorkbook(bytes);
        notify(`${cfg.workbookName} was created in your OneDrive root.`, "success");
      }
      const parsed = readPeopleFromWorkbook(bytes);
      state.people = parsed.people;
      render();
      ui.fileStatus.textContent = `${cfg.workbookName} · synced`;
      actionDone("Loaded");
      if (!ui.message.textContent) notify("OneDrive database loaded successfully.", "success");
    } catch (error) {
      notify(error.message, "error");
      ui.fileStatus.textContent = `${cfg.workbookName} · error`;
    } finally {
      setBusy(false);
    }
  }

  async function persist() {
    if (state.saving) throw new Error("A save is already in progress.");
    state.saving = true;
    try {
      const bytes = buildWorkbookBytes(state.people);
      await uploadWorkbook(bytes);
      ui.fileStatus.textContent = `${cfg.workbookName} · saved`;
    } finally {
      state.saving = false;
    }
  }

  function render() {
    const query = ui.search.value.trim().toLowerCase();
    const visible = state.people.filter(p =>
      [p.id, p.name, p.gender, p.phone].some(v => String(v).toLowerCase().includes(query))
    );
    ui.total.textContent = state.people.length;
    ui.tableCount.textContent = state.people.length;
    ui.showing.textContent = `Showing ${visible.length} of ${state.people.length} records`;

    if (!visible.length) {
      ui.table.innerHTML = `<tr><td colspan="5" class="empty-state">${state.people.length ? "No matching records found." : "No records yet. Add your first person."}</td></tr>`;
      return;
    }

    ui.table.innerHTML = visible.map(p => `
      <tr>
        <td class="id-cell">${escapeHtml(p.id)}</td>
        <td class="name-cell">${escapeHtml(p.name)}</td>
        <td><span class="gender-tag">${escapeHtml(p.gender)}</span></td>
        <td>${escapeHtml(p.phone)}</td>
        <td><div class="row-actions">
          <button class="icon-button" data-edit="${escapeHtml(p.id)}" title="Edit record" aria-label="Edit record">✎</button>
          <button class="icon-button delete" data-delete="${escapeHtml(p.id)}" title="Delete record" aria-label="Delete record">×</button>
        </div></td>
      </tr>`).join("");
  }

  function resetForm() {
    ui.form.reset();
    ui.recordId.value = "";
    ui.formTitle.textContent = "Add a person";
    ui.saveBtn.textContent = "Save person";
    ui.cancel.classList.add("hidden");
  }

  function startEdit(id) {
    const person = state.people.find(p => p.id === id);
    if (!person) return;
    ui.recordId.value = person.id;
    ui.name.value = person.name;
    ui.gender.value = person.gender;
    ui.phone.value = person.phone;
    ui.formTitle.textContent = "Edit person";
    ui.saveBtn.textContent = "Update person";
    ui.cancel.classList.remove("hidden");
    ui.name.focus();
  }

  function newId() {
    const max = state.people.reduce((m, p) => Math.max(m, Number(p.id) || 0), 0);
    return String(max + 1);
  }

  async function savePerson(event) {
    event.preventDefault();
    if (!state.account) return notify("Sign in before saving records.", "error");

    const id = ui.recordId.value;
    const person = {
      id: id || newId(),
      name: ui.name.value.trim(),
      gender: ui.gender.value,
      phone: ui.phone.value.trim()
    };
    if (!person.name || !person.gender || !person.phone) {
      return notify("Please complete all fields.", "error");
    }

    const previous = state.people.slice();
    if (id) {
      const index = state.people.findIndex(p => p.id === id);
      if (index < 0) return notify("This record no longer exists. Refresh and try again.", "error");
      state.people[index] = person;
    } else {
      state.people.push(person);
    }

    setBusy(true, id ? "Updating record..." : "Adding record...");
    try {
      await persist();
      resetForm();
      render();
      actionDone(id ? "Updated" : "Added");
      notify(id ? "Record updated and saved to OneDrive." : "New person saved to OneDrive.", "success");
    } catch (error) {
      state.people = previous;
      render();
      notify(`Save failed: ${error.message}`, "error");
    } finally {
      setBusy(false);
    }
  }

  async function deletePerson(id) {
    const person = state.people.find(p => p.id === id);
    if (!person || !confirm(`Delete ${person.name}? This change will be saved to OneDrive.`)) return;
    const previous = state.people.slice();
    state.people = state.people.filter(p => p.id !== id);
    setBusy(true, "Deleting record...");
    try {
      await persist();
      if (ui.recordId.value === id) resetForm();
      render();
      actionDone("Deleted");
      notify("Record deleted from OneDrive.", "success");
    } catch (error) {
      state.people = previous;
      render();
      notify(`Delete failed: ${error.message}`, "error");
    } finally {
      setBusy(false);
    }
  }

  async function signIn() {
    setBusy(true, "Opening Microsoft sign-in...");
    try {
      const result = await state.msal.loginPopup({ scopes: cfg.scopes, prompt: "select_account" });
      state.account = result.account;
      state.msal.setActiveAccount(state.account);
      setConnected(true);
      await loadDatabase();
    } catch (error) {
      notify(error.message || "Microsoft sign-in failed.", "error");
    } finally {
      setBusy(false);
    }
  }

  async function signOut() {
    const account = state.account;
    state.account = null;
    state.people = [];
    render();
    setConnected(false);
    await state.msal.logoutPopup({ account });
    ui.fileStatus.textContent = `${cfg.workbookName} · not loaded`;
    notify("Signed out.", "info");
  }

  async function initialize() {
    if (!cfg || !cfg.clientId || cfg.clientId.includes("YOUR_")) {
      notify("Setup required: add your Microsoft Entra Application (client) ID in config.js.", "info");
      ui.signIn.disabled = true;
      return;
    }
    try {
      state.msal = new msal.PublicClientApplication({
        auth: {
          clientId: cfg.clientId,
          authority: cfg.authority,
          redirectUri: cfg.redirectUri
        },
        cache: { cacheLocation: "sessionStorage", storeAuthStateInCookie: false }
      });
      await state.msal.initialize();
      const result = await state.msal.handleRedirectPromise();
      state.account = result?.account || state.msal.getAllAccounts()[0] || null;
      if (state.account) {
        state.msal.setActiveAccount(state.account);
        setConnected(true);
        await loadDatabase();
      } else {
        setConnected(false);
      }
    } catch (error) {
      notify(`Initialization error: ${error.message}`, "error");
    }
  }

  ui.signIn.addEventListener("click", signIn);
  ui.signOut.addEventListener("click", signOut);
  ui.form.addEventListener("submit", savePerson);
  ui.cancel.addEventListener("click", resetForm);
  ui.refresh.addEventListener("click", loadDatabase);
  ui.search.addEventListener("input", render);
  ui.table.addEventListener("click", event => {
    const edit = event.target.closest("[data-edit]");
    const del = event.target.closest("[data-delete]");
    if (edit) startEdit(edit.dataset.edit);
    if (del) deletePerson(del.dataset.delete);
  });

  initialize();
})();
