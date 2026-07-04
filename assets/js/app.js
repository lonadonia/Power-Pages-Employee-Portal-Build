/* ============================================================
   app.js — Application shell
   ============================================================
   Owns: sign-in preview, hash router, sidebar + top bar, role
   switching, notifications, global search, and the reusable UI
   component helpers (cards, tables, badges, modals, toasts,
   empty states) used by every view.

   Views register themselves on window.Views (see dashboard.js,
   documents.js, forms.js) and are invoked by App.route().
   ============================================================ */

"use strict";

window.Views = {};

/* ============================================================
   Escaping — all user-entered strings pass through esc()
   ============================================================ */

function esc(value) {
  return String(value == null ? "" : value).replace(/[&<>"']/g, (c) => ({
    "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;"
  }[c]));
}

/* ============================================================
   Icon set — inline SVG, Fluent-style 20px line icons
   ============================================================ */

const ICONS = {
  home:        '<path d="M3.5 9.2 10 3.5l6.5 5.7"/><path d="M5.5 8.5v7.3a.7.7 0 0 0 .7.7h7.6a.7.7 0 0 0 .7-.7V8.5"/>',
  folder:      '<path d="M2.75 5.25c0-.83.67-1.5 1.5-1.5h3.4c.4 0 .78.16 1.06.44l1.06 1.06h6.48c.83 0 1.5.67 1.5 1.5v7.5c0 .83-.67 1.5-1.5 1.5H4.25c-.83 0-1.5-.67-1.5-1.5v-9z"/>',
  calendar:    '<rect x="3" y="4.5" width="14" height="12" rx="1.5"/><path d="M3 8.5h14M7 2.75V6M13 2.75V6"/>',
  banknote:    '<rect x="2.25" y="5.75" width="15.5" height="8.75" rx="1.5"/><circle cx="10" cy="10.1" r="2.1"/><path d="M5 8.25v3.7M15 8.25v3.7"/>',
  clipboard:   '<rect x="4.75" y="4" width="10.5" height="13.25" rx="1.5"/><rect x="7.25" y="2.25" width="5.5" height="3.25" rx="1"/><path d="M7.5 9.75h5M7.5 12.75h3.5"/>',
  "check-circle": '<circle cx="10" cy="10" r="7.25"/><path d="m6.9 10.3 2.1 2.1 4.2-4.6"/>',
  shield:      '<path d="M10 2.6 15.9 4.8v4.6c0 3.6-2.4 6.2-5.9 7.6-3.5-1.4-5.9-4-5.9-7.6V4.8z"/><path d="m7.4 9.9 1.8 1.8 3.4-3.7"/>',
  bell:        '<path d="M10 2.9a4.6 4.6 0 0 0-4.6 4.6c0 3.1-1 4.1-1.9 4.9h13c-.9-.8-1.9-1.8-1.9-4.9A4.6 4.6 0 0 0 10 2.9z"/><path d="M8.4 15.2a1.7 1.7 0 0 0 3.2 0"/>',
  search:      '<circle cx="9" cy="9" r="5.75"/><path d="m13.25 13.25 3.5 3.5"/>',
  "chev-down": '<path d="m6 8 4 4 4-4"/>',
  "chev-right":'<path d="m8 6 4 4-4 4"/>',
  signout:     '<path d="M12.75 6.5v-2h-8.5v11h8.5v-2"/><path d="M8 10h9.25M14.75 7.5 17.25 10l-2.5 2.5"/>',
  plus:        '<path d="M10 4.25v11.5M4.25 10h11.5"/>',
  download:    '<path d="M10 3.25v8.5M6.75 8.75 10 12l3.25-3.25M4 16.25h12"/>',
  upload:      '<path d="M10 12.25v-8.5M6.75 7 10 3.75 13.25 7M4 16.25h12"/>',
  x:           '<path d="m5.25 5.25 9.5 9.5M14.75 5.25l-9.5 9.5"/>',
  menu:        '<path d="M3.25 5.75h13.5M3.25 10h13.5M3.25 14.25h13.5"/>',
  users:       '<circle cx="7.25" cy="7.5" r="2.75"/><path d="M2.75 16.25c.45-2.7 2.2-4.25 4.5-4.25s4.05 1.55 4.5 4.25"/><circle cx="14" cy="8.25" r="2.15"/><path d="M13.4 12.1c1.95.15 3.4 1.45 3.85 4.15"/>',
  file:        '<path d="M5.25 2.75h6.25L14.75 6v11.25H5.25z"/><path d="M11.25 2.75V6.25h3.5"/>',
  clock:       '<circle cx="10" cy="10" r="7.25"/><path d="M10 5.75v4.5l2.9 1.7"/>',
  briefcase:   '<rect x="2.75" y="6.25" width="14.5" height="10" rx="1.5"/><path d="M7.25 6.25V5a1.5 1.5 0 0 1 1.5-1.5h2.5A1.5 1.5 0 0 1 12.75 5v1.25M2.75 10.25h14.5"/>',
  check:       '<path d="m4.25 10.5 3.75 3.75 7.75-8.5"/>',
  info:        '<circle cx="10" cy="10" r="7.25"/><path d="M10 9.25v4M10 6.6h.01"/>',
  filter:      '<path d="M3.25 5.5h13.5M5.75 10h8.5M8.25 14.5h3.5"/>',
  receipt:     '<path d="M5.25 2.75h9.5v14.5l-1.6-1.1-1.55 1.1-1.6-1.1-1.55 1.1-1.6-1.1-1.6 1.1z"/><path d="M7.5 6.75h5M7.5 9.75h5M7.5 12.75h3"/>',
  eye:         '<path d="M2.75 10S5.5 5.25 10 5.25 17.25 10 17.25 10 14.5 14.75 10 14.75 2.75 10 2.75 10z"/><circle cx="10" cy="10" r="2.25"/>',
  "x-circle":  '<circle cx="10" cy="10" r="7.25"/><path d="m7.5 7.5 5 5M12.5 7.5l-5 5"/>',
  refresh:     '<path d="M16.25 10A6.25 6.25 0 1 1 14.1 5.3"/><path d="M14.5 2.5v3.1h3.1"/>',
  send:        '<path d="M3.25 10h13.5M12 5.25 16.75 10 12 14.75"/>',
  lock:        '<rect x="4.75" y="9" width="10.5" height="8" rx="1.5"/><path d="M7.25 9V6.75a2.75 2.75 0 0 1 5.5 0V9"/>',
  trash:       '<path d="M3.75 5.5h12.5M8 5.5V4a1 1 0 0 1 1-1h2a1 1 0 0 1 1 1v1.5M5.5 5.5l.7 10.2a1.5 1.5 0 0 0 1.5 1.4h4.6a1.5 1.5 0 0 0 1.5-1.4l.7-10.2M8.5 9v4.5M11.5 9v4.5"/>',
  image:       '<rect x="3" y="4" width="14" height="12" rx="1.5"/><circle cx="7.5" cy="8.5" r="1.4"/><path d="m3.5 14.5 4-4 3 3 2.5-2.5 3.5 3.5"/>'
};

function icon(name, cls) {
  return '<svg class="icon' + (cls ? " " + cls : "") + '" viewBox="0 0 20 20" fill="none" ' +
    'stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round" ' +
    'aria-hidden="true" focusable="false">' + (ICONS[name] || "") + "</svg>";
}

/* Brand mark (blue grid) and the official 4-color Microsoft logo. */
function brandMark(size) {
  return '<svg viewBox="0 0 20 20" width="' + size + '" height="' + size + '" aria-hidden="true">' +
    '<rect x="1" y="1" width="8.5" height="8.5" rx="1.5" fill="#0f6cbd"/>' +
    '<rect x="10.5" y="1" width="8.5" height="8.5" rx="1.5" fill="#4f9ed9"/>' +
    '<rect x="1" y="10.5" width="8.5" height="8.5" rx="1.5" fill="#2f86c8"/>' +
    '<rect x="10.5" y="10.5" width="8.5" height="8.5" rx="1.5" fill="#8ec2e7"/></svg>';
}

function msLogo() {
  return '<svg viewBox="0 0 21 21" width="18" height="18" aria-hidden="true">' +
    '<rect x="1" y="1" width="9" height="9" fill="#f25022"/>' +
    '<rect x="11" y="1" width="9" height="9" fill="#7fba00"/>' +
    '<rect x="1" y="11" width="9" height="9" fill="#00a4ef"/>' +
    '<rect x="11" y="11" width="9" height="9" fill="#ffb900"/></svg>';
}

/* ============================================================
   Domain metadata
   ============================================================ */

const ROLE_META = {
  employee: { label: "Employee", cls: "role-employee" },
  manager:  { label: "Manager",  cls: "role-manager" },
  hr:       { label: "HR",       cls: "role-hr" },
  payroll:  { label: "Payroll",  cls: "role-payroll" },
  admin:    { label: "Admin",    cls: "role-admin" }
};

const STATUS_META = {
  draft:       { label: "Draft",            cls: "st-draft" },
  pending:     { label: "Pending Approval", cls: "st-pending" },
  "in-review": { label: "In review",        cls: "st-review" },
  approved:    { label: "Approved",         cls: "st-approved" },
  rejected:    { label: "Rejected",         cls: "st-rejected" },
  cancelled:   { label: "Cancelled",        cls: "st-cancelled" }
};

const KIND_META = {
  leave:   { label: "Leave",   icon: "calendar" },
  payroll: { label: "Payroll", icon: "banknote" }
};

/* Route table — roles: "*" means every role. */
const ROUTES = {
  dashboard: { title: "Dashboard",      icon: "home",         roles: "*" },
  documents: { title: "Document Center", icon: "folder",      roles: "*" },
  leave:     { title: "Leave Request",  icon: "calendar",     roles: ["employee", "manager", "hr", "admin"] },
  payroll:   { title: "Payroll Forms",  icon: "banknote",     roles: ["employee", "manager", "payroll", "admin"] },
  requests:  { title: "My Requests",    icon: "clipboard",    roles: "*" },
  approvals: { title: "Approvals",      icon: "check-circle", roles: ["manager", "hr", "admin"] },
  admin:     { title: "HR & Admin",     icon: "shield",       roles: ["hr", "admin"] },
  permissions: { title: "Permissions",  icon: "lock",         roles: ["admin"] },
  help:      { title: "Admin Guide",    icon: "info",         roles: ["admin"] }
};

const NAV_SECTIONS = [
  { label: "Overview",       ids: ["dashboard"] },
  { label: "Self-service",   ids: ["documents", "leave", "payroll", "requests"] },
  { label: "Management",     ids: ["approvals", "admin"] },
  { label: "Administration", ids: ["permissions", "help"] }
];

function can(user, routeId) {
  const route = ROUTES[routeId];
  if (!route || !user) return false;
  return route.roles === "*" || route.roles.includes(user.role);
}

/* ============================================================
   UI — reusable rendering helpers
   ============================================================ */

const UI = {

  /* ---- formatting ---- */

  formatDate(iso) {
    if (!iso) return "—";
    return new Date(iso).toLocaleDateString("en-US", { month: "short", day: "numeric", year: "numeric" });
  },

  formatDateLong(date) {
    return date.toLocaleDateString("en-US", { weekday: "long", month: "long", day: "numeric", year: "numeric" });
  },

  timeAgo(iso) {
    const mins = Math.max(0, Math.round((Date.now() - new Date(iso)) / 60000));
    if (mins < 1) return "just now";
    if (mins < 60) return mins + "m ago";
    const hours = Math.round(mins / 60);
    if (hours < 24) return hours + "h ago";
    const days = Math.round(hours / 24);
    if (days < 7) return days + "d ago";
    return this.formatDate(iso);
  },

  /* Working days (Mon–Fri) between two dates, inclusive. */
  businessDays(from, to) {
    let count = 0;
    const cur = new Date(from);
    const end = new Date(to);
    cur.setHours(12, 0, 0, 0);
    end.setHours(12, 0, 0, 0);
    while (cur <= end) {
      const day = cur.getDay();
      if (day !== 0 && day !== 6) count++;
      cur.setDate(cur.getDate() + 1);
    }
    return count;
  },

  fileSize(bytes) {
    if (bytes < 1024) return bytes + " B";
    if (bytes < 1024 * 1024) return Math.round(bytes / 1024) + " KB";
    return (bytes / (1024 * 1024)).toFixed(1) + " MB";
  },

  /* ---- atoms ---- */

  avatar(name, size) {
    const colors = ["#0f6cbd", "#7a7574", "#c239b3", "#038387", "#ca5010", "#8764b8", "#498205", "#986f0b"];
    const initials = String(name).split(/\s+/).map((p) => p[0]).slice(0, 2).join("").toUpperCase();
    let hash = 0;
    for (const ch of String(name)) hash = (hash * 31 + ch.charCodeAt(0)) >>> 0;
    const color = colors[hash % colors.length];
    return '<span class="avatar avatar-' + (size || "md") + '" style="background:' + color + '" aria-hidden="true">' +
      esc(initials) + "</span>";
  },

  badge(status) {
    const meta = STATUS_META[status] || { label: status, cls: "st-cancelled" };
    return '<span class="badge ' + meta.cls + '"><span class="badge-dot"></span>' + esc(meta.label) + "</span>";
  },

  roleBadge(role) {
    const meta = ROLE_META[role] || { label: role, cls: "" };
    return '<span class="role-badge ' + meta.cls + '">' + esc(meta.label) + "</span>";
  },

  kindTag(kind) {
    const meta = KIND_META[kind] || { label: kind, icon: "file" };
    return '<span class="kind-tag">' + icon(meta.icon) + esc(meta.label) + "</span>";
  },

  fileIcon(ext) {
    const known = ["pdf", "docx", "xlsx", "pptx", "png", "jpg", "txt", "csv"];
    const cls = known.includes(ext) ? ext : "generic";
    const label = (ext || "file").slice(0, 4).toUpperCase();
    return '<span class="file-ico fi-' + cls + '" aria-hidden="true">' + esc(label) + "</span>";
  },

  /* ---- composites ---- */

  pageHeader(title, subtitle, actionsHtml) {
    return (
      '<header class="page-header">' +
        '<div class="page-header-text">' +
          '<h1 class="page-title" tabindex="-1">' + esc(title) + "</h1>" +
          (subtitle ? '<p class="page-sub">' + subtitle + "</p>" : "") +
        "</div>" +
        (actionsHtml ? '<div class="page-actions">' + actionsHtml + "</div>" : "") +
      "</header>"
    );
  },

  statCard(o) {
    return (
      '<article class="stat-card">' +
        '<span class="stat-icon accent-' + (o.accent || "blue") + '">' + icon(o.icon) + "</span>" +
        '<div class="stat-body">' +
          '<p class="stat-value">' + o.value + "</p>" +
          '<p class="stat-label">' + esc(o.label) + "</p>" +
          (o.hint ? '<p class="stat-hint">' + esc(o.hint) + "</p>" : "") +
        "</div>" +
      "</article>"
    );
  },

  table(headers, rowsHtml) {
    return (
      '<div class="table-wrap"><table class="table">' +
        "<thead><tr>" + headers.map((h) => '<th scope="col">' + h + "</th>").join("") + "</tr></thead>" +
        "<tbody>" + rowsHtml + "</tbody>" +
      "</table></div>"
    );
  },

  empty(iconName, title, message, actionHtml) {
    return (
      '<div class="empty">' +
        '<span class="empty-icon">' + icon(iconName) + "</span>" +
        '<p class="empty-title">' + esc(title) + "</p>" +
        '<p class="empty-msg">' + esc(message) + "</p>" +
        (actionHtml || "") +
      "</div>"
    );
  },

  /* ---- toast notifications ---- */

  toast(message, kind) {
    kind = kind || "success";
    const region = document.getElementById("toast-region");
    const el = document.createElement("div");
    el.className = "toast toast-" + kind;
    const icons = { success: "check-circle", error: "x-circle", info: "info" };
    el.innerHTML = icon(icons[kind] || "info") + "<span>" + esc(message) + "</span>";
    region.appendChild(el);
    requestAnimationFrame(() => el.classList.add("show"));
    setTimeout(() => {
      el.classList.remove("show");
      setTimeout(() => el.remove(), 300);
    }, 3800);
  },

  /* ---- modal dialog with focus management ---- */

  openModal(opts) {
    const previouslyFocused = document.activeElement;
    const scrim = document.createElement("div");
    scrim.className = "modal-scrim";
    scrim.innerHTML =
      '<div class="modal ' + (opts.size === "lg" ? "modal-lg" : "") + '" role="dialog" aria-modal="true" aria-labelledby="modal-title">' +
        '<div class="modal-head">' +
          '<h2 class="modal-title" id="modal-title">' + esc(opts.title) + "</h2>" +
          '<button type="button" class="icon-btn modal-x" aria-label="Close dialog">' + icon("x") + "</button>" +
        "</div>" +
        '<div class="modal-body"></div>' +
        (opts.footer ? '<div class="modal-foot">' + opts.footer + "</div>" : "") +
      "</div>";
    document.body.appendChild(scrim);
    document.body.classList.add("modal-open");

    const modal = scrim.querySelector(".modal");
    const body = scrim.querySelector(".modal-body");
    if (typeof opts.body === "string") body.innerHTML = opts.body;
    else if (opts.body) body.appendChild(opts.body);

    function close() {
      document.removeEventListener("keydown", onKey, true);
      scrim.remove();
      if (!document.querySelector(".modal-scrim")) document.body.classList.remove("modal-open");
      if (previouslyFocused && previouslyFocused.focus) previouslyFocused.focus();
      if (opts.onClose) opts.onClose();
    }

    function focusables() {
      return Array.from(modal.querySelectorAll(
        'button, [href], input, select, textarea, [tabindex]:not([tabindex="-1"])'
      )).filter((el) => !el.disabled && el.offsetParent !== null);
    }

    function onKey(e) {
      if (e.key === "Escape") { e.stopPropagation(); close(); }
      if (e.key === "Tab") {
        const items = focusables();
        if (!items.length) return;
        const first = items[0], last = items[items.length - 1];
        if (e.shiftKey && document.activeElement === first) { e.preventDefault(); last.focus(); }
        else if (!e.shiftKey && document.activeElement === last) { e.preventDefault(); first.focus(); }
      }
    }

    document.addEventListener("keydown", onKey, true);
    scrim.addEventListener("mousedown", (e) => { if (e.target === scrim) close(); });
    scrim.querySelector(".modal-x").addEventListener("click", close);

    const first = focusables()[0];
    if (first) first.focus();

    return { el: modal, close };
  },

  /* Promise-based confirm dialog. */
  confirm(opts) {
    return new Promise((resolve) => {
      let settled = false;
      const modal = UI.openModal({
        title: opts.title,
        body: '<p class="confirm-msg">' + esc(opts.message) + "</p>",
        footer:
          '<button type="button" class="btn btn-subtle" data-act="cancel">Cancel</button>' +
          '<button type="button" class="btn ' + (opts.danger ? "btn-danger" : "btn-primary") + '" data-act="ok">' +
            esc(opts.confirmLabel || "Confirm") + "</button>",
        onClose: () => { if (!settled) { settled = true; resolve(false); } }
      });
      modal.el.querySelector('[data-act="ok"]').addEventListener("click", () => {
        settled = true; modal.close(); resolve(true);
      });
      modal.el.querySelector('[data-act="cancel"]').addEventListener("click", () => {
        settled = true; modal.close(); resolve(false);
      });
    });
  }
};

/* ============================================================
   App — session, shell, router
   ============================================================ */

const App = {

  user: null,
  docQuery: null, // one-shot preset for the Documents view (set by global search)

  /* ---------------------------------------------------------
     Boot
     --------------------------------------------------------- */
  boot() {
    this.user = Store.getSession();
    window.addEventListener("hashchange", () => this.route());
    if (this.user) {
      this.renderShell();
      this.route();
    } else {
      this.renderLogin();
    }
  },

  /* ---------------------------------------------------------
     Auth (simulated)
     ---------------------------------------------------------
     TODO(EntraID): replace this whole section with MSAL.js:

       const msal = new PublicClientApplication({
         auth: {
           clientId:  "<app-registration-client-id>",
           authority: "https://login.microsoftonline.com/<tenant-id>",
           redirectUri: window.location.origin
         }
       });
       await msal.loginPopup({ scopes: ["User.Read"] });

     The demo "account picker" below stands in for the Microsoft
     account chooser, and the selected user's `role` stands in for
     Entra ID app roles / security-group claims.
     --------------------------------------------------------- */

  renderLogin(step) {
    document.title = "Sign in · Contoso Employee Portal";
    const app = document.getElementById("app");

    const accountsHtml = DATA.users.map((u) =>
      '<li><button type="button" class="account-row" data-user="' + u.id + '">' +
        UI.avatar(u.name, "md") +
        '<span class="account-info">' +
          '<span class="account-name">' + esc(u.name) + "</span>" +
          '<span class="account-title">' + esc(u.title) + " · " + esc(u.dept) + "</span>" +
        "</span>" +
        UI.roleBadge(u.role) +
        icon("chev-right", "account-chev") +
      "</button></li>"
    ).join("");

    const stepSignIn =
      '<div class="login-card" role="region" aria-label="Sign in">' +
        '<div class="login-card-brand">' + brandMark(36) + "</div>" +
        "<h1>Sign in</h1>" +
        '<p class="login-lede">Use your Contoso work account to access the employee portal.</p>' +
        '<button type="button" class="btn-ms" id="ms-signin">' + msLogo() + "<span>Sign in with Microsoft</span></button>" +
        '<div class="login-divider" role="presentation"><span>Demo preview</span></div>' +
        '<p class="login-note">This is a frontend-only preview — no real authentication happens. ' +
        "Selecting an account signs you in as a demo user with that role.</p>" +
      "</div>";

    const stepAccounts =
      '<div class="login-card" role="region" aria-label="Pick an account">' +
        '<div class="login-card-brand">' + msLogo() + "</div>" +
        "<h1>Pick an account</h1>" +
        '<p class="login-lede">Choose a demo identity to continue to Contoso Employee Portal.</p>' +
        '<ul class="account-list">' + accountsHtml + "</ul>" +
        '<button type="button" class="btn-link" id="login-back">' + icon("chev-right", "flip") + " Back</button>" +
      "</div>";

    app.innerHTML =
      '<div class="login-page">' +
        '<section class="login-brandpane" aria-label="About the portal">' +
          '<div class="login-brand-top">' + brandMark(30) +
            '<span class="login-brand-name">Contoso <strong>Employee Portal</strong></span>' +
          "</div>" +
          '<div class="login-brand-body">' +
            "<h2>Everything HR,<br>in one place.</h2>" +
            '<ul class="login-points">' +
              "<li>" + icon("check-circle") + "<span>Request leave and track approvals in real time</span></li>" +
              "<li>" + icon("check-circle") + "<span>Access payslips, policies and HR documents securely</span></li>" +
              "<li>" + icon("check-circle") + "<span>Submit payroll forms without email back-and-forth</span></li>" +
            "</ul>" +
          "</div>" +
          '<p class="login-brand-foot">Built on the Microsoft Power Platform design language · MVP preview</p>' +
        "</section>" +
        '<section class="login-formpane">' + (step === "accounts" ? stepAccounts : stepSignIn) + "</section>" +
      "</div>";

    if (step === "accounts") {
      app.querySelectorAll(".account-row").forEach((btn) => {
        btn.addEventListener("click", () => {
          btn.classList.add("busy");
          btn.insertAdjacentHTML("beforeend", '<span class="spinner" aria-hidden="true"></span>');
          // Small delay to simulate the Entra ID redirect round-trip.
          setTimeout(() => this.signInAs(btn.dataset.user), 450);
        });
      });
      document.getElementById("login-back").addEventListener("click", () => this.renderLogin());
    } else {
      document.getElementById("ms-signin").addEventListener("click", () => this.renderLogin("accounts"));
    }
  },

  signInAs(userId) {
    Store.setSession(userId);
    this.user = Store.getSession();
    this.renderShell();
    const target = "#/dashboard";
    if (location.hash === target) this.route();
    else location.hash = target;
    UI.toast("Signed in as " + this.user.name + " (" + ROLE_META[this.user.role].label + ")");
  },

  signOut() {
    Store.clearSession();
    this.user = null;
    location.hash = "";
    this.renderLogin();
  },

  /* Demo-only role switcher: swaps the session to the demo user
     that carries the chosen role. */
  switchRole(role) {
    const target = DATA.users.find((u) => u.role === role);
    if (!target) return;
    Store.setSession(target.id);
    this.user = Store.getSession();
    this.renderShell();
    const current = (location.hash.replace(/^#\//, "") || "dashboard").split("?")[0];
    if (!can(this.user, current)) location.hash = "#/dashboard";
    this.route();
    UI.toast("Now viewing as " + target.name + " — " + ROLE_META[role].label, "info");
  },

  /* ---------------------------------------------------------
     Shell (sidebar + top bar)
     --------------------------------------------------------- */

  renderShell() {
    const user = this.user;
    const app = document.getElementById("app");

    const navHtml = NAV_SECTIONS.map((section) => {
      const items = section.ids.filter((id) => can(user, id));
      if (!items.length) return "";
      return (
        '<div class="nav-section">' +
          '<p class="nav-section-label">' + esc(section.label) + "</p>" +
          items.map((id) =>
            '<a class="nav-item" data-route="' + id + '" href="#/' + id + '">' +
              icon(ROUTES[id].icon) +
              "<span>" + esc(ROUTES[id].title) + "</span>" +
              (id === "approvals" ? '<span class="nav-badge" data-nav-badge hidden></span>' : "") +
            "</a>"
          ).join("") +
        "</div>"
      );
    }).join("");

    const roleOptions = Object.keys(ROLE_META).map((r) =>
      '<option value="' + r + '"' + (r === user.role ? " selected" : "") + ">" +
        ROLE_META[r].label + "</option>"
    ).join("");

    app.innerHTML =
      '<div class="shell">' +
        '<aside class="sidebar" id="sidebar" aria-label="Primary">' +
          '<div class="sidebar-brand">' + brandMark(26) +
            '<span class="sidebar-brand-name">Contoso<strong>Portal</strong></span>' +
            '<button type="button" class="icon-btn sidebar-close" aria-label="Close menu">' + icon("x") + "</button>" +
          "</div>" +
          '<nav class="sidebar-nav" aria-label="Main navigation">' + navHtml + "</nav>" +
          '<div class="sidebar-foot">' +
            UI.avatar(user.name, "sm") +
            '<div class="sidebar-foot-text">' +
              '<span class="sidebar-foot-name">' + esc(user.name) + "</span>" +
              '<span class="sidebar-foot-sub">' + esc(user.title) + "</span>" +
            "</div>" +
          "</div>" +
        "</aside>" +
        '<div class="scrim" id="nav-scrim" hidden></div>' +
        '<div class="shell-main">' +
          '<header class="topbar">' +
            '<button type="button" class="icon-btn hamburger" id="nav-open" aria-label="Open menu" aria-controls="sidebar" aria-expanded="false">' + icon("menu") + "</button>" +
            '<div class="search" id="global-search">' +
              '<label class="visually-hidden" for="search-input">Search pages and documents</label>' +
              icon("search", "search-glyph") +
              '<input id="search-input" class="search-input" type="search" placeholder="Search pages, documents…" ' +
                'autocomplete="off" role="combobox" aria-expanded="false" aria-controls="search-panel" aria-autocomplete="list">' +
              '<div class="search-panel" id="search-panel" role="listbox" hidden></div>' +
            "</div>" +
            '<div class="topbar-right">' +
              '<div class="role-switch" title="Demo only — switches the signed-in demo user">' +
                '<span class="demo-tag" aria-hidden="true">DEMO</span>' +
                '<label class="visually-hidden" for="role-select">Switch demo role</label>' +
                '<select id="role-select" class="role-select">' + roleOptions + "</select>" +
              "</div>" +
              '<button type="button" class="icon-btn" id="notif-btn" aria-label="Notifications" aria-haspopup="true" aria-expanded="false">' +
                icon("bell") + '<span class="notif-count" id="notif-count" hidden></span>' +
              "</button>" +
              '<button type="button" class="avatar-btn" id="user-btn" aria-label="Account menu for ' + esc(user.name) + '" aria-haspopup="true" aria-expanded="false">' +
                UI.avatar(user.name, "sm") +
              "</button>" +
              '<div class="dropdown-panel notif-panel" id="notif-panel" hidden></div>' +
              '<div class="dropdown-panel user-panel" id="user-panel" hidden></div>' +
            "</div>" +
          "</header>" +
          '<main class="main" id="main" tabindex="-1"></main>' +
        "</div>" +
      "</div>";

    this.bindShell();
    this.refreshNavBadge();
    this.refreshNotifCount();
  },

  bindShell() {
    const user = this.user;

    /* Mobile sidebar */
    const sidebar = document.getElementById("sidebar");
    const scrim = document.getElementById("nav-scrim");
    const openBtn = document.getElementById("nav-open");
    const setNav = (open) => {
      document.body.classList.toggle("nav-open", open);
      scrim.hidden = !open;
      openBtn.setAttribute("aria-expanded", String(open));
      if (open) sidebar.querySelector(".nav-item").focus();
    };
    openBtn.addEventListener("click", () => setNav(true));
    scrim.addEventListener("click", () => setNav(false));
    sidebar.querySelector(".sidebar-close").addEventListener("click", () => setNav(false));
    sidebar.addEventListener("click", (e) => {
      if (e.target.closest(".nav-item")) setNav(false);
    });
    document.addEventListener("keydown", (e) => {
      if (e.key === "Escape" && document.body.classList.contains("nav-open")) setNav(false);
    });

    /* Role switcher (demo) */
    document.getElementById("role-select").addEventListener("change", (e) => {
      this.switchRole(e.target.value);
    });

    /* Dropdown plumbing shared by the bell + avatar menus */
    const dropdowns = [];
    const closeAll = (except) => dropdowns.forEach((d) => {
      if (d.panel !== except) { d.panel.hidden = true; d.btn.setAttribute("aria-expanded", "false"); }
    });
    function wireDropdown(btnId, panelId, onOpen) {
      const btn = document.getElementById(btnId);
      const panel = document.getElementById(panelId);
      dropdowns.push({ btn, panel });
      btn.addEventListener("click", () => {
        const willOpen = panel.hidden;
        closeAll();
        if (willOpen) {
          if (onOpen) onOpen(panel);
          panel.hidden = false;
          btn.setAttribute("aria-expanded", "true");
        }
      });
    }
    document.addEventListener("click", (e) => {
      if (!e.target.closest(".dropdown-panel") && !e.target.closest("#notif-btn") && !e.target.closest("#user-btn")) {
        closeAll();
      }
    });
    document.addEventListener("keydown", (e) => {
      if (e.key === "Escape") closeAll();
    });

    /* Notifications panel */
    wireDropdown("notif-btn", "notif-panel", (panel) => this.renderNotifPanel(panel));

    /* User menu */
    wireDropdown("user-btn", "user-panel", (panel) => {
      panel.innerHTML =
        '<div class="user-panel-head">' +
          UI.avatar(user.name, "lg") +
          '<div><p class="user-panel-name">' + esc(user.name) + "</p>" +
          '<p class="user-panel-mail">' + esc(user.email) + "</p>" +
          UI.roleBadge(user.role) + "</div>" +
        "</div>" +
        '<div class="user-panel-actions">' +
          '<button type="button" class="menu-item" id="reset-demo">' + icon("refresh") + " Reset demo data</button>" +
          '<button type="button" class="menu-item" id="sign-out">' + icon("signout") + " Sign out</button>" +
        "</div>";
      panel.querySelector("#sign-out").addEventListener("click", () => this.signOut());
      panel.querySelector("#reset-demo").addEventListener("click", async () => {
        closeAll();
        const ok = await UI.confirm({
          title: "Reset demo data",
          message: "This clears all demo requests, uploads and read notifications stored in this browser, then reloads the page.",
          confirmLabel: "Reset",
          danger: true
        });
        if (ok) { Store.resetDemo(); location.reload(); }
      });
    });

    /* Global search */
    this.bindSearch(closeAll);
  },

  /* ---------------------------------------------------------
     Notifications
     --------------------------------------------------------- */

  myNotifications() {
    const role = this.user.role;
    return DATA.notifications.filter((n) => n.roles.includes("all") || n.roles.includes(role));
  },

  refreshNotifCount() {
    const badge = document.getElementById("notif-count");
    if (!badge) return;
    const read = new Set(Store.getReadNotifIds());
    const unread = this.myNotifications().filter((n) => !read.has(n.id)).length;
    badge.hidden = unread === 0;
    badge.textContent = unread > 9 ? "9+" : String(unread);
  },

  renderNotifPanel(panel) {
    const read = new Set(Store.getReadNotifIds());
    const items = this.myNotifications()
      .slice()
      .sort((a, b) => new Date(b.time) - new Date(a.time));

    panel.innerHTML =
      '<div class="panel-head"><span>Notifications</span>' +
        (items.some((n) => !read.has(n.id))
          ? '<button type="button" class="btn-link" id="mark-read">Mark all as read</button>' : "") +
      "</div>" +
      (items.length
        ? '<ul class="notif-list">' + items.map((n) =>
            '<li class="notif-item' + (read.has(n.id) ? "" : " unread") + '">' +
              '<span class="notif-ico">' + icon(n.kind) + "</span>" +
              '<div class="notif-text"><p>' + esc(n.text) + "</p>" +
              '<span class="notif-time">' + UI.timeAgo(n.time) + "</span></div>" +
              (read.has(n.id) ? "" : '<span class="unread-dot" aria-label="Unread"></span>') +
            "</li>"
          ).join("") + "</ul>"
        : UI.empty("bell", "All caught up", "No notifications for this role right now."));

    const markBtn = panel.querySelector("#mark-read");
    if (markBtn) {
      markBtn.addEventListener("click", () => {
        Store.markNotifsRead(items.map((n) => n.id));
        this.refreshNotifCount();
        this.renderNotifPanel(panel);
      });
    }
  },

  /* ---------------------------------------------------------
     Global search (pages + documents)
     --------------------------------------------------------- */

  bindSearch(closeOtherDropdowns) {
    const input = document.getElementById("search-input");
    const panel = document.getElementById("search-panel");
    let results = [];
    let active = -1;

    const close = () => {
      panel.hidden = true;
      input.setAttribute("aria-expanded", "false");
      active = -1;
    };

    const go = (item) => {
      close();
      input.value = "";
      if (item.type === "page") {
        location.hash = "#/" + item.id;
      } else {
        this.docQuery = item.name;
        if ((location.hash.replace(/^#\//, "") || "") === "documents") this.route();
        else location.hash = "#/documents";
      }
    };

    const render = (q) => {
      const query = q.trim().toLowerCase();
      if (!query) { close(); return; }
      closeOtherDropdowns();

      const pages = Object.keys(ROUTES)
        .filter((id) => can(this.user, id) && ROUTES[id].title.toLowerCase().includes(query))
        .map((id) => ({ type: "page", id, name: ROUTES[id].title }));
      const docs = visibleDocuments(this.user)
        .filter((d) => d.name.toLowerCase().includes(query))
        .slice(0, 5)
        .map((d) => ({ type: "doc", name: d.name, ext: d.ext }));
      results = pages.concat(docs).slice(0, 8);
      active = -1;

      if (!results.length) {
        panel.innerHTML = '<p class="search-none">No matches for “' + esc(q.trim()) + "”</p>";
      } else {
        panel.innerHTML = results.map((r, i) =>
          '<button type="button" class="search-item" role="option" data-i="' + i + '">' +
            (r.type === "page" ? icon(ROUTES[r.id].icon) : UI.fileIcon(r.ext)) +
            "<span>" + esc(r.name) + "</span>" +
            '<span class="search-kind">' + (r.type === "page" ? "Page" : "Document") + "</span>" +
          "</button>"
        ).join("");
        panel.querySelectorAll(".search-item").forEach((btn) => {
          btn.addEventListener("click", () => go(results[btn.dataset.i]));
        });
      }
      panel.hidden = false;
      input.setAttribute("aria-expanded", "true");
    };

    input.addEventListener("input", () => render(input.value));
    input.addEventListener("focus", () => { if (input.value.trim()) render(input.value); });
    input.addEventListener("keydown", (e) => {
      if (panel.hidden && e.key !== "Enter") return;
      const items = panel.querySelectorAll(".search-item");
      if (e.key === "ArrowDown" || e.key === "ArrowUp") {
        e.preventDefault();
        if (!items.length) return;
        active = e.key === "ArrowDown"
          ? (active + 1) % items.length
          : (active - 1 + items.length) % items.length;
        items.forEach((el, i) => el.classList.toggle("active", i === active));
        items[active].scrollIntoView({ block: "nearest" });
      } else if (e.key === "Enter") {
        e.preventDefault();
        if (active >= 0 && results[active]) go(results[active]);
        else if (input.value.trim()) {
          // No selection — jump to Documents pre-filtered by the query.
          this.docQuery = input.value.trim();
          close();
          input.value = "";
          if ((location.hash.replace(/^#\//, "") || "") === "documents") this.route();
          else location.hash = "#/documents";
        }
      } else if (e.key === "Escape") {
        close();
      }
    });
    document.addEventListener("click", (e) => {
      if (!e.target.closest("#global-search")) close();
    });
  },

  /* One-shot getter used by the Documents view. */
  consumeDocQuery() {
    const q = this.docQuery;
    this.docQuery = null;
    return q;
  },

  /* One-shot flag set by the dashboard's "Upload Document" quick
     action so the Documents view opens its upload dialog on arrival. */
  uploadIntent: false,
  consumeUploadIntent() {
    const flag = this.uploadIntent;
    this.uploadIntent = false;
    return flag;
  },

  /* ---------------------------------------------------------
     Router
     --------------------------------------------------------- */

  route() {
    if (!this.user) { this.renderLogin(); return; }

    let id = (location.hash.replace(/^#\//, "") || "dashboard").split("?")[0];
    if (!ROUTES[id]) id = "dashboard";
    if (!can(this.user, id)) {
      UI.toast("Your current role doesn't have access to " + ROUTES[id].title + ".", "error");
      id = "dashboard";
      location.hash = "#/dashboard";
    }

    document.title = ROUTES[id].title + " · Contoso Employee Portal";

    /* Highlight active nav item */
    document.querySelectorAll(".nav-item").forEach((a) => {
      const isActive = a.dataset.route === id;
      a.classList.toggle("active", isActive);
      if (isActive) a.setAttribute("aria-current", "page");
      else a.removeAttribute("aria-current");
    });

    const main = document.getElementById("main");
    const view = window.Views[id];
    if (view) view(main);
    else main.innerHTML = UI.pageHeader(ROUTES[id].title) + UI.empty("info", "Not available", "This view has not been registered.");

    this.refreshNavBadge();
    this.refreshNotifCount();

    /* Move focus to the page heading for keyboard/screen-reader users. */
    const heading = main.querySelector(".page-title");
    if (heading) heading.focus({ preventScroll: true });
    main.scrollTop = 0;
    window.scrollTo(0, 0);
  },

  /* Pending-approvals count chip on the sidebar. */
  refreshNavBadge() {
    const badge = document.querySelector("[data-nav-badge]");
    if (!badge || !this.user) return;
    const count = can(this.user, "approvals") ? approvalsFor(this.user).length : 0;
    badge.hidden = count === 0;
    badge.textContent = String(count);
  }
};

document.addEventListener("DOMContentLoaded", () => App.boot());
