/* ============================================================
   documents.js — Document Center (folder-based library)
   ============================================================
   Frontend simulation of an enterprise document-sharing module.

   ⚠ SECURITY (read before wiring the backend):
   Every visibility / delete check in this file happens in the
   browser so the demo can showcase role behavior. None of it is
   security. Production enforcement:
     TODO(PowerPages): folder access via Power Pages Web Roles +
                       page/table permissions.
     TODO(Dataverse):  table permissions on the document-metadata
                       table (user / business-unit scoped).
     TODO(SharePoint): the files themselves live in SharePoint
                       document libraries with their own permission
                       model, accessed via Microsoft Graph:
                         list     GET  /drives/{id}/root/children
                         download GET  driveItem @microsoft.graph.downloadUrl
                         preview  POST /drives/{id}/items/{id}/preview
                         upload   PUT  /drives/{id}/items/{parent}:/{name}:/content
                         delete   DELETE /drives/{id}/items/{id}
   ============================================================ */

"use strict";

/* ---- file-type groups (drive the filter + preview visuals) ---- */

const DOC_TYPES = {
  pdf:   { label: "PDF",        exts: ["pdf"] },
  word:  { label: "Word",       exts: ["docx", "doc"] },
  excel: { label: "Excel",      exts: ["xlsx", "xls", "csv"] },
  ppt:   { label: "PowerPoint", exts: ["pptx", "ppt"] },
  image: { label: "Image",      exts: ["png", "jpg", "jpeg", "gif"] }
};

function docTypeOf(ext) {
  ext = String(ext || "").toLowerCase();
  for (const key of Object.keys(DOC_TYPES)) {
    if (DOC_TYPES[key].exts.includes(ext)) return key;
  }
  return "other";
}

/* ---- access-level badges ---- */

const ACCESS_META = {
  all:     { label: "All employees", cls: "acc-all" },
  hr:      { label: "HR only",       cls: "role-hr" },
  manager: { label: "Managers",      cls: "role-manager" },
  payroll: { label: "Payroll",       cls: "role-payroll" },
  admin:   { label: "Admin only",    cls: "role-admin" },
  private: { label: "Private",       cls: "acc-private" }
};

function accessBadge(access) {
  const meta = ACCESS_META[access] || ACCESS_META.all;
  return '<span class="role-badge ' + meta.cls + '">' + esc(meta.label) + "</span>";
}

/* ============================================================
   View
   ============================================================ */

window.Views.documents = function (main) {
  const user = App.user;
  const canManage = user.role === "hr" || user.role === "admin";

  const state = {
    q: App.consumeDocQuery() || "",
    folder: "all",   // "all" | folderId (possibly a restricted one)
    type: "all",
    sort: "newest"
  };

  /* ---------------- data selectors ---------------- */

  function docsInScope() {
    let docs = visibleDocuments(user);
    if (state.folder !== "all") docs = docs.filter((d) => d.folderId === state.folder);
    return docs;
  }

  function filteredDocs() {
    const q = state.q.trim().toLowerCase();
    const docs = docsInScope().filter((d) =>
      (!q || d.name.toLowerCase().includes(q)) &&
      (state.type === "all" || docTypeOf(d.ext) === state.type)
    );
    if (state.sort === "name") {
      docs.sort((a, b) => a.name.localeCompare(b.name));
    } else {
      docs.sort((a, b) => state.sort === "oldest"
        ? new Date(a.modified) - new Date(b.modified)
        : new Date(b.modified) - new Date(a.modified));
    }
    return docs;
  }

  function folderCounts() {
    const counts = {};
    visibleDocuments(user).forEach((d) => { counts[d.folderId] = (counts[d.folderId] || 0) + 1; });
    return counts;
  }

  /* ---------------- rail (folders) ---------------- */

  function railHtml() {
    const counts = folderCounts();
    const total = visibleDocuments(user).length;

    const open = visibleFolders(user).map((f) =>
      '<button type="button" class="folder' + (state.folder === f.id ? " active" : "") + '" ' +
        'data-folder="' + f.id + '" aria-pressed="' + (state.folder === f.id) + '">' +
        icon(f.icon) + "<span>" + esc(f.name) + "</span>" +
        '<span class="folder-count">' + (counts[f.id] || 0) + "</span>" +
      "</button>"
    ).join("");

    /* Restricted folders stay visible (locked) so the demo can show
       the "no access" state. In production these simply would not be
       returned by the server at all. */
    const locked = restrictedFolders(user);
    const lockedHtml = locked.length
      ? '<p class="rail-label">No access</p>' +
        locked.map((f) =>
          '<button type="button" class="folder locked' + (state.folder === f.id ? " active" : "") + '" ' +
            'data-folder="' + f.id + '" aria-pressed="' + (state.folder === f.id) + '">' +
            icon("lock") + "<span>" + esc(f.name) + "</span>" +
          "</button>"
        ).join("")
      : "";

    return (
      '<button type="button" class="folder' + (state.folder === "all" ? " active" : "") + '" ' +
        'data-folder="all" aria-pressed="' + (state.folder === "all") + '">' +
        icon("folder") + "<span>All documents</span>" +
        '<span class="folder-count">' + total + "</span>" +
      "</button>" +
      '<p class="rail-label">Folders</p>' + open + lockedHtml
    );
  }

  /* ---------------- document rows ---------------- */

  function rowHtml(d) {
    const sub = d.access === "private"
      ? "Owner: " + esc(employeeName(d.ownerId))
      : (d.uploaded ? "Uploaded via portal" : "");
    const folder = folderById(d.folderId);
    return (
      "<tr>" +
        '<td><span class="cell-doc">' + UI.fileIcon(d.ext) +
          '<span class="cell-doc-name">' + esc(d.name) +
          (sub ? '<span class="cell-sub">' + sub + "</span>" : "") +
        "</span></span></td>" +
        "<td>" + esc(folder ? folder.name : "—") + "</td>" +
        "<td>" + esc(d.uploadedBy || "—") + "</td>" +
        '<td class="cell-date">' + UI.formatDate(d.modified) + "</td>" +
        '<td class="cell-size">' + esc(d.size) + "</td>" +
        "<td>" + accessBadge(d.access) + "</td>" +
        '<td class="cell-actions">' +
          '<button type="button" class="icon-btn" data-preview="' + d.id + '" title="Preview" aria-label="Preview ' + esc(d.name) + '">' + icon("eye") + "</button>" +
          '<button type="button" class="icon-btn" data-download="' + d.id + '" title="Download" aria-label="Download ' + esc(d.name) + '">' + icon("download") + "</button>" +
          (canDeleteDoc(user, d)
            ? '<button type="button" class="icon-btn danger" data-delete="' + d.id + '" title="Delete" aria-label="Delete ' + esc(d.name) + '">' + icon("trash") + "</button>"
            : "") +
        "</td>" +
      "</tr>"
    );
  }

  function listHtml() {
    const scoped = docsInScope();
    const docs = filteredDocs();

    if (!scoped.length) {
      return UI.empty("folder", "This folder is empty",
        "No documents have been shared here yet.",
        canUploadAnywhere()
          ? '<button type="button" class="btn btn-primary" data-open-upload>' + icon("upload") + " Upload a document</button>"
          : "");
    }
    if (!docs.length) {
      return UI.empty("search", "No documents match",
        "Nothing matches your current search and filters.",
        '<button type="button" class="btn btn-subtle" data-clear-filters>Clear search & filters</button>');
    }
    return (
      '<div class="table-wrap"><table class="table table-docs">' +
        "<thead><tr>" +
          '<th scope="col">Name</th><th scope="col">Folder</th><th scope="col">Uploaded by</th>' +
          '<th scope="col">Date</th><th scope="col">Size</th><th scope="col">Access</th>' +
          '<th scope="col" class="th-actions">Actions</th>' +
        "</tr></thead><tbody>" +
        docs.map(rowHtml).join("") +
      "</tbody></table></div>"
    );
  }

  /* ---------------- panel (right side) ---------------- */

  function panelHtml() {
    /* Restricted folder selected → permission state, no toolbar. */
    if (state.folder !== "all") {
      const folder = folderById(state.folder);
      if (folder && !folder.roles.includes(user.role)) {
        const who = folder.roles.map((r) => ROLE_META[r].label).join(", ");
        return (
          '<div class="no-access">' +
            UI.empty("lock", "You don't have access to this folder",
              "“" + folder.name + "” is restricted. Roles with access: " + who + ".",
              '<button type="button" class="btn btn-subtle" data-folder="all">' + icon("folder") + " Back to all documents</button>") +
            '<p class="no-access-note">' + icon("info") +
              "<span>Access shown here is <strong>simulated for demo purposes</strong>. In production this folder is protected by Power Pages Web Roles, Dataverse table permissions and SharePoint library permissions.</span></p>" +
          "</div>"
        );
      }
    }

    const folder = state.folder === "all" ? null : folderById(state.folder);
    return (
      '<div class="docs-head">' +
        "<div>" +
          '<h2 class="docs-title">' + esc(folder ? folder.name : "All documents") + "</h2>" +
          '<p class="docs-desc">' + esc(folder ? folder.desc : "Everything shared with your role, across all folders.") + "</p>" +
        "</div>" +
        '<span class="count-chip" id="docs-count"></span>' +
      "</div>" +
      '<div class="docs-toolbar">' +
        '<div class="inline-search">' +
          '<label class="visually-hidden" for="doc-search">Search documents by name</label>' +
          icon("search") +
          '<input id="doc-search" type="search" placeholder="Search by file name…" value="' + esc(state.q) + '">' +
        "</div>" +
        '<div class="toolbar-controls">' +
          '<label class="visually-hidden" for="doc-type">Filter by file type</label>' +
          '<select id="doc-type" class="select select-sm">' +
            '<option value="all">All types</option>' +
            Object.keys(DOC_TYPES).map((k) =>
              '<option value="' + k + '"' + (state.type === k ? " selected" : "") + ">" + DOC_TYPES[k].label + "</option>"
            ).join("") +
            '<option value="other"' + (state.type === "other" ? " selected" : "") + ">Other</option>" +
          "</select>" +
          '<label class="visually-hidden" for="doc-sort">Sort documents</label>' +
          '<select id="doc-sort" class="select select-sm">' +
            '<option value="newest"' + (state.sort === "newest" ? " selected" : "") + ">Newest first</option>" +
            '<option value="oldest"' + (state.sort === "oldest" ? " selected" : "") + ">Oldest first</option>" +
            '<option value="name"'   + (state.sort === "name"   ? " selected" : "") + ">Name A–Z</option>" +
          "</select>" +
        "</div>" +
      "</div>" +
      '<div id="docs-list"></div>'
    );
  }

  function canUploadAnywhere() {
    return writableFolders(user).length > 0;
  }

  /* ---------------- top-level render ---------------- */

  function render() {
    main.innerHTML =
      '<div class="page">' +
        UI.pageHeader("Document Center",
          "Folder-based document sharing for policies, HR, payroll and personal files.",
          canUploadAnywhere()
            ? '<button type="button" class="btn btn-primary" data-open-upload>' + icon("upload") + " Upload document</button>"
            : "") +
        '<div class="info-banner" role="note">' + icon("info") +
          "<span><strong>Demo notice:</strong> document access shown here is simulated in the browser for demo purposes. " +
          "Real security will be enforced by Power Pages Web Roles, Dataverse table permissions and SharePoint library permissions.</span>" +
        "</div>" +
        '<div class="docs-layout">' +
          '<nav class="folder-rail" id="folder-rail" aria-label="Document folders">' + railHtml() + "</nav>" +
          '<section class="docs-main" id="docs-panel" aria-label="Documents"></section>' +
        "</div>" +
      "</div>";
    refreshPanel();
    bindPage();
  }

  function refreshRail() {
    const rail = document.getElementById("folder-rail");
    rail.innerHTML = railHtml();
    bindRail(rail);
  }

  function refreshPanel() {
    const panel = document.getElementById("docs-panel");
    panel.innerHTML = panelHtml();
    bindPanel(panel);
    refreshList();
  }

  function refreshList() {
    const list = document.getElementById("docs-list");
    if (!list) return; // restricted-folder state has no list
    list.innerHTML = listHtml();
    const chip = document.getElementById("docs-count");
    if (chip) {
      const n = filteredDocs().length;
      chip.textContent = n + (n === 1 ? " document" : " documents");
    }
    bindList(list);
  }

  /* ---------------- event binding ---------------- */

  function bindPage() {
    bindRail(document.getElementById("folder-rail"));
    main.querySelectorAll("[data-open-upload]").forEach((btn) => {
      btn.addEventListener("click", openUploadModal);
    });
  }

  function bindRail(rail) {
    rail.querySelectorAll("[data-folder]").forEach((btn) => {
      btn.addEventListener("click", () => {
        state.folder = btn.dataset.folder;
        refreshRail();
        refreshPanel();
      });
    });
  }

  function bindPanel(panel) {
    const back = panel.querySelector(".no-access [data-folder]");
    if (back) {
      back.addEventListener("click", () => {
        state.folder = "all";
        refreshRail();
        refreshPanel();
      });
      return; // restricted state — nothing else to bind
    }

    panel.querySelector("#doc-search").addEventListener("input", (e) => {
      state.q = e.target.value;
      refreshList();
    });
    panel.querySelector("#doc-type").addEventListener("change", (e) => {
      state.type = e.target.value;
      refreshList();
    });
    panel.querySelector("#doc-sort").addEventListener("change", (e) => {
      state.sort = e.target.value;
      refreshList();
    });
  }

  function bindList(list) {
    list.querySelectorAll("[data-preview]").forEach((btn) => {
      btn.addEventListener("click", () => openPreview(btn.dataset.preview));
    });

    list.querySelectorAll("[data-download]").forEach((btn) => {
      btn.addEventListener("click", () => {
        const doc = allDocuments().find((d) => d.id === btn.dataset.download);
        if (!doc) return;
        /* TODO(SharePoint): window.open(driveItem["@microsoft.graph.downloadUrl"]) */
        UI.toast("Downloading “" + doc.name + "." + doc.ext + "” — simulated in this demo.", "info");
      });
    });

    list.querySelectorAll("[data-delete]").forEach((btn) => {
      btn.addEventListener("click", async () => {
        const doc = allDocuments().find((d) => d.id === btn.dataset.delete);
        if (!doc) return;
        const ok = await UI.confirm({
          title: "Delete document",
          message: "Delete “" + doc.name + "” from " + (folderById(doc.folderId) || {}).name + "? " +
            "This only affects your local demo data — “Reset demo data” restores seeded files.",
          confirmLabel: "Delete",
          danger: true
        });
        if (ok) {
          /* TODO(SharePoint): DELETE /drives/{drive-id}/items/{item-id} */
          Store.deleteDocument(doc.id);
          UI.toast("“" + doc.name + "” deleted.");
          refreshRail();
          refreshList();
        }
      });
    });

    const clear = list.querySelector("[data-clear-filters]");
    if (clear) {
      clear.addEventListener("click", () => {
        state.q = "";
        state.type = "all";
        refreshPanel();
      });
    }
    const up = list.querySelector("[data-open-upload]");
    if (up) up.addEventListener("click", openUploadModal);
  }

  /* ============================================================
     Preview modal — per-type mock visual states
     TODO(SharePoint): replace the mock stage with the real viewer:
       POST /drives/{id}/items/{id}/preview  → embed getUrl in an
       <iframe> (Office web viewer / PDF viewer handle rendering).
     ============================================================ */

  function previewStageHtml(doc) {
    const t = docTypeOf(doc.ext);
    const lines = (widths) => widths.map((w) => '<span class="pv-line" style="width:' + w + '%"></span>').join("");

    if (t === "image") {
      return '<div class="pv-canvas">' + icon("image") +
        "<span>" + esc(doc.name) + "." + esc(doc.ext) + "</span></div>";
    }
    if (t === "excel") {
      let cells = "";
      for (let i = 0; i < 24; i++) cells += '<span class="pv-cell' + (i < 4 ? " h" : "") + '"></span>';
      return '<div class="pv-page pv-sheet"><span class="pv-tag tag-xlsx">XLSX</span>' + cells + "</div>";
    }
    if (t === "pdf") {
      return '<div class="pv-page"><span class="pv-tag tag-pdf">PDF</span>' +
        '<span class="pv-band band-pdf"></span>' + lines([88, 96, 74, 92, 60, 85, 40]) + "</div>";
    }
    if (t === "word") {
      return '<div class="pv-page"><span class="pv-tag tag-docx">DOCX</span>' +
        '<span class="pv-band band-docx"></span>' + lines([95, 88, 92, 55, 90, 84, 68, 35]) + "</div>";
    }
    if (t === "ppt") {
      return '<div class="pv-page pv-slide"><span class="pv-tag tag-pptx">PPTX</span>' +
        '<span class="pv-band band-pptx"></span>' + lines([70, 55, 62]) + "</div>";
    }
    return '<div class="pv-page pv-generic">' + icon("file") +
      "<span>." + esc(doc.ext) + " file</span></div>";
  }

  function openPreview(id) {
    const doc = allDocuments().find((d) => d.id === id);
    if (!doc) return;
    const folder = folderById(doc.folderId);
    const typeLabel = DOC_TYPES[docTypeOf(doc.ext)]
      ? DOC_TYPES[docTypeOf(doc.ext)].label
      : doc.ext.toUpperCase();

    const modal = UI.openModal({
      title: doc.name,
      size: "lg",
      body:
        '<div class="preview-stage">' + previewStageHtml(doc) + "</div>" +
        '<dl class="detail-list">' +
          "<div><dt>Folder</dt><dd>" + esc(folder ? folder.name : "—") + "</dd></div>" +
          "<div><dt>File type</dt><dd>" + esc(typeLabel) + " (." + esc(doc.ext) + ")</dd></div>" +
          "<div><dt>Uploaded by</dt><dd>" + esc(doc.uploadedBy || "—") + "</dd></div>" +
          "<div><dt>Upload date</dt><dd>" + UI.formatDate(doc.modified) + "</dd></div>" +
          "<div><dt>Size</dt><dd>" + esc(doc.size) + "</dd></div>" +
          "<div><dt>Access</dt><dd>" + accessBadge(doc.access) +
            (doc.access === "private" ? ' <span class="cell-sub">Owner: ' + esc(employeeName(doc.ownerId)) + "</span>" : "") +
          "</dd></div>" +
        "</dl>" +
        '<p class="preview-note">' + icon("info") +
          "<span>Inline preview is simulated. The production build embeds the Office / PDF web viewer via the SharePoint preview API.</span></p>",
      footer:
        '<button type="button" class="btn btn-subtle" data-act="close">Close</button>' +
        '<button type="button" class="btn btn-primary" data-act="dl">' + icon("download") + " Download</button>"
    });
    modal.el.querySelector('[data-act="close"]').addEventListener("click", modal.close);
    modal.el.querySelector('[data-act="dl"]').addEventListener("click", () => {
      UI.toast("Downloading “" + doc.name + "." + doc.ext + "” — simulated in this demo.", "info");
    });
  }

  /* ============================================================
     Upload modal — drag & drop + simulated progress
     TODO(SharePoint): replace the simulation with a Graph upload
     session (createUploadSession → chunked PUTs); drive the progress
     bar from the real byte ranges instead of the timer below.
     ============================================================ */

  function openUploadModal() {
    const writable = writableFolders(user);
    if (!writable.length) return;
    let file = null;
    let timer = null;

    const folderOptions = writable.map((f) =>
      '<option value="' + f.id + '"' + (f.id === state.folder ? " selected" : "") + ">" + esc(f.name) + "</option>"
    ).join("");

    /* Access selector is an HR/Admin capability only; other roles
       inherit the folder's default access level. */
    const accessField = canManage
      ? '<div class="field">' +
          '<label for="up-access">Access level</label>' +
          '<select id="up-access" class="select">' +
            '<option value="">Folder default</option>' +
            '<option value="all">All employees</option>' +
            '<option value="hr">HR only</option>' +
            '<option value="manager">Managers</option>' +
            '<option value="payroll">Payroll</option>' +
            '<option value="admin">Admin only</option>' +
            '<option value="private">Private (only me)</option>' +
          "</select>" +
        "</div>"
      : "";

    const modal = UI.openModal({
      title: "Upload document",
      body:
        '<div class="dropzone" id="dropzone" role="button" tabindex="0" ' +
          'aria-label="Drag and drop a file here, or press Enter to browse">' +
          icon("upload") +
          '<p class="dz-title">Drag &amp; drop a file here</p>' +
          '<p class="dz-sub">or</p>' +
          '<button type="button" class="btn btn-outline btn-sm" id="dz-browse">Browse files</button>' +
          '<input type="file" id="dz-input" class="visually-hidden" tabindex="-1" aria-hidden="true">' +
        "</div>" +
        '<div id="up-chip" hidden></div>' +
        '<div class="form" style="margin-top:16px">' +
          '<div class="field">' +
            '<label for="up-folder">Destination folder</label>' +
            '<select id="up-folder" class="select">' + folderOptions + "</select>" +
          "</div>" + accessField +
        "</div>" +
        '<div id="up-progress" class="up-progress" hidden>' +
          '<div class="progress"><span class="progress-fill" id="up-fill"></span></div>' +
          '<p class="progress-label"><span id="up-status">Uploading…</span><span id="up-pct">0%</span></p>' +
        "</div>",
      footer:
        '<button type="button" class="btn btn-subtle" data-act="cancel">Cancel</button>' +
        '<button type="button" class="btn btn-primary" data-act="upload" disabled>' + icon("upload") + " Upload</button>",
      onClose: () => { if (timer) clearInterval(timer); }
    });

    const el = modal.el;
    const dz = el.querySelector("#dropzone");
    const input = el.querySelector("#dz-input");
    const chip = el.querySelector("#up-chip");
    const uploadBtn = el.querySelector('[data-act="upload"]');
    const cancelBtn = el.querySelector('[data-act="cancel"]');

    function setFile(f) {
      if (!f) return;
      file = f;
      chip.hidden = false;
      const dot = f.name.lastIndexOf(".");
      const ext = dot > 0 ? f.name.slice(dot + 1).toLowerCase() : "file";
      chip.innerHTML =
        '<div class="file-chip">' + UI.fileIcon(ext) +
          '<span class="file-chip-body"><span class="file-chip-name">' + esc(f.name) + "</span>" +
          '<span class="cell-sub">' + UI.fileSize(f.size) + " · ready to upload</span></span>" +
          '<button type="button" class="icon-btn danger" id="chip-remove" aria-label="Remove selected file">' + icon("x") + "</button>" +
        "</div>";
      chip.querySelector("#chip-remove").addEventListener("click", () => {
        file = null;
        chip.hidden = true;
        chip.innerHTML = "";
        uploadBtn.disabled = true;
      });
      uploadBtn.disabled = false;
    }

    /* browse */
    el.querySelector("#dz-browse").addEventListener("click", (e) => { e.stopPropagation(); input.click(); });
    dz.addEventListener("click", () => input.click());
    dz.addEventListener("keydown", (e) => {
      if (e.key === "Enter" || e.key === " ") { e.preventDefault(); input.click(); }
    });
    input.addEventListener("change", () => setFile(input.files[0]));

    /* drag & drop */
    ["dragenter", "dragover"].forEach((ev) =>
      dz.addEventListener(ev, (e) => { e.preventDefault(); dz.classList.add("drag"); }));
    ["dragleave", "drop"].forEach((ev) =>
      dz.addEventListener(ev, (e) => { e.preventDefault(); dz.classList.remove("drag"); }));
    dz.addEventListener("drop", (e) => {
      if (e.dataTransfer.files && e.dataTransfer.files.length) setFile(e.dataTransfer.files[0]);
    });

    cancelBtn.addEventListener("click", modal.close);

    /* simulated upload */
    uploadBtn.addEventListener("click", () => {
      if (!file) return;
      const folderId = el.querySelector("#up-folder").value;
      const folder = folderById(folderId);
      const accessSel = el.querySelector("#up-access");
      const access = (accessSel && accessSel.value) || folder.defaultAccess;

      uploadBtn.disabled = true;
      el.querySelector("#up-folder").disabled = true;
      if (accessSel) accessSel.disabled = true;
      const progress = el.querySelector("#up-progress");
      const fill = el.querySelector("#up-fill");
      const pctEl = el.querySelector("#up-pct");
      const statusEl = el.querySelector("#up-status");
      progress.hidden = false;
      statusEl.textContent = "Uploading “" + file.name + "”…";

      let pct = 0;
      timer = setInterval(() => {
        pct = Math.min(100, pct + 7 + Math.random() * 15);
        fill.style.width = pct + "%";
        pctEl.textContent = Math.round(pct) + "%";
        if (pct >= 100) {
          clearInterval(timer);
          timer = null;
          statusEl.textContent = "Finishing…";
          setTimeout(finish, 300);
        }
      }, 140);

      function finish() {
        const dot = file.name.lastIndexOf(".");
        /* Only file METADATA is stored — contents never leave the
           browser in this demo.
           TODO(SharePoint): PUT the bytes via an upload session and
           store the returned driveItem id instead of this record. */
        Store.addUpload({
          id: "up-" + Date.now(),
          name: dot > 0 ? file.name.slice(0, dot) : file.name,
          ext: dot > 0 ? file.name.slice(dot + 1).toLowerCase() : "file",
          folderId: folderId,
          uploadedBy: user.name,
          uploadedById: user.id,
          ownerId: user.id,
          size: UI.fileSize(file.size),
          modified: new Date().toISOString(),
          access: access,
          uploaded: true
        });
        modal.close();
        UI.toast("“" + file.name + "” uploaded to " + folder.name + ".");
        state.folder = folderId;
        refreshRail();
        refreshPanel();
      }
    });
  }

  render();

  /* Arrived via the dashboard's "Upload Document" quick action —
     open the upload dialog straight away. */
  if (App.consumeUploadIntent() && canUploadAnywhere()) openUploadModal();
};
