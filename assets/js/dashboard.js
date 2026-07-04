/* ============================================================
   dashboard.js — Dashboards, Approvals, HR & Admin, Permissions,
   Admin Guide
   ============================================================
   TODO(Dataverse): every count/aggregate on these pages becomes a
   Dataverse Web API query with $filter/$apply aggregation (or a
   Power BI embed for the HR dashboard) instead of reducing over
   the local mock arrays.
   ============================================================ */

"use strict";

/* ------------------------------------------------------------
   Shared row renderer for compact request tables
   ------------------------------------------------------------ */

function requestRowsHTML(requests, opts) {
  opts = opts || {};
  return requests.map((r) =>
    "<tr>" +
      (opts.showEmployee
        ? '<td><span class="cell-person">' + UI.avatar(r.employee, "xs") +
          "<span>" + esc(r.employee) + "</span></span></td>"
        : "") +
      '<td><button type="button" class="link-quiet" data-details="' + esc(r.id) + '">' + esc(r.title) + "</button>" +
        '<span class="cell-sub">' + esc(r.id) + "</span></td>" +
      "<td>" + UI.kindTag(r.kind) + "</td>" +
      '<td class="cell-date">' + UI.formatDate(r.submitted) + "</td>" +
      "<td>" + UI.badge(r.status) + "</td>" +
    "</tr>"
  ).join("");
}

function bindDetailsButtons(root) {
  root.querySelectorAll("[data-details]").forEach((btn) => {
    btn.addEventListener("click", () => Req.openDetails(btn.dataset.details));
  });
}

/* ------------------------------------------------------------
   Reusable dashboard widgets
   ------------------------------------------------------------ */

function announcementsCard() {
  const items = DATA.announcements.map((a) =>
    '<li class="announce-item">' +
      '<div class="announce-head"><span class="announce-tag">' + esc(a.tag) + "</span>" +
      '<span class="announce-date">' + UI.formatDate(a.date) + "</span></div>" +
      '<p class="announce-title">' + esc(a.title) + "</p>" +
      '<p class="announce-body">' + esc(a.body) + "</p>" +
    "</li>"
  ).join("");
  return (
    '<section class="card" aria-label="Announcements">' +
      '<div class="card-head"><h2 class="card-title">Announcements</h2></div>' +
      '<ul class="announce-list">' + items + "</ul>" +
    "</section>"
  );
}

function holidaysCard() {
  const today = new Date(); today.setHours(0, 0, 0, 0);
  const items = DATA.holidays
    .filter((h) => new Date(h.date + "T23:59:59") >= today)
    .slice(0, 4)
    .map((h) => {
      const d = new Date(h.date + "T12:00:00");
      return '<li class="holiday-item">' +
        '<span class="holiday-date"><strong>' + d.toLocaleDateString("en-US", { day: "numeric" }) + "</strong>" +
        d.toLocaleDateString("en-US", { month: "short" }) + "</span>" +
        '<span class="holiday-name">' + esc(h.name) + "</span></li>";
    }).join("");
  return (
    '<section class="card" aria-label="Upcoming holidays">' +
      '<div class="card-head"><h2 class="card-title">Upcoming holidays</h2></div>' +
      '<ul class="holiday-list">' + items + "</ul>" +
    "</section>"
  );
}

/* Recent documents / document activity list.
   TODO(SharePoint): becomes a Graph query ordered by lastModifiedDateTime. */
function docListCard(title, user) {
  const docs = visibleDocuments(user)
    .slice()
    .sort((a, b) => new Date(b.modified) - new Date(a.modified))
    .slice(0, 5);
  const items = docs.map((d) =>
    '<li class="feed-item">' + UI.fileIcon(d.ext) +
      '<div class="feed-body"><p>' + esc(d.name) + "</p>" +
      '<span class="feed-time">' + esc(d.uploadedBy || "—") + " · " + UI.timeAgo(d.modified) + "</span></div>" +
    "</li>"
  ).join("");
  return (
    '<section class="card" aria-label="' + esc(title) + '">' +
      '<div class="card-head"><h2 class="card-title">' + esc(title) + "</h2>" +
        '<a class="btn-link" href="#/documents">Open ' + icon("chev-right") + "</a></div>" +
      (docs.length
        ? '<ul class="feed">' + items + "</ul>"
        : UI.empty("folder", "No documents", "Nothing has been shared with you yet.")) +
    "</section>"
  );
}

/* Recent activity across a set of requests (manager team feed). */
function activityFeedCard(title, requests) {
  const items = requests.slice(0, 5).map((r) =>
    '<li class="feed-item">' + UI.avatar(r.employee, "xs") +
      '<div class="feed-body"><p><strong>' + esc(r.employee) + "</strong> — " + esc(r.title) + "</p>" +
      '<span class="feed-time">' + UI.timeAgo(r.submitted) + "</span></div>" +
      UI.badge(r.status) +
    "</li>"
  ).join("");
  return (
    '<section class="card" aria-label="' + esc(title) + '">' +
      '<div class="card-head"><h2 class="card-title">' + esc(title) + "</h2></div>" +
      (requests.length
        ? '<ul class="feed">' + items + "</ul>"
        : UI.empty("users", "No activity", "No recent requests from your team.")) +
    "</section>"
  );
}

/* Small approval-timeline widget: latest active (or latest) own request. */
function timelineWidgetCard(user) {
  const mine = Store.getMyRequests(user);
  const active = mine.find((r) => r.status === "pending" || r.status === "in-review") || mine[0];
  return (
    '<section class="card" aria-label="Approval timeline">' +
      '<div class="card-head"><h2 class="card-title">Approval timeline</h2>' +
        (active ? '<button type="button" class="btn-link" data-details="' + esc(active.id) + '">Details ' + icon("chev-right") + "</button>" : "") +
      "</div>" +
      (active
        ? '<p class="tl-context">' + esc(active.title) + " " + UI.badge(active.status) + "</p>" +
          '<ol class="timeline timeline-sm">' + Req.timelineItemsHtml(active) + "</ol>"
        : UI.empty("clock", "Nothing in flight", "Submit a request to see its approval progress here.")) +
    "</section>"
  );
}

/* Status-breakdown card (e.g. HR leave overview). */
function statusBreakdownCard(title, requests) {
  const counts = {};
  requests.forEach((r) => { counts[r.status] = (counts[r.status] || 0) + 1; });
  const rows = Object.keys(STATUS_META)
    .filter((s) => counts[s])
    .map((s) =>
      '<div class="status-chip-row">' + UI.badge(s) +
      '<span class="status-chip-count">' + counts[s] + "</span></div>"
    ).join("");
  return (
    '<section class="card" aria-label="' + esc(title) + '">' +
      '<div class="card-head"><h2 class="card-title">' + esc(title) + "</h2>" +
        '<span class="count-chip">' + requests.length + "</span></div>" +
      '<div class="status-chips">' + (rows || '<p class="empty-msg">No requests yet.</p>') + "</div>" +
    "</section>"
  );
}

/* Admin rail: headcount per role, linking to the Permissions screen. */
function rolesOverviewCard() {
  const counts = {};
  DATA.employees.forEach((e) => {
    const role = employeeRole(e);
    counts[role] = (counts[role] || 0) + 1;
  });
  const rows = Object.keys(ROLE_META)
    .filter((r) => counts[r])
    .map((r) =>
      '<div class="status-chip-row">' + UI.roleBadge(r) +
      '<span class="status-chip-count">' + counts[r] + "</span></div>"
    ).join("");
  return (
    '<section class="card" aria-label="User roles">' +
      '<div class="card-head"><h2 class="card-title">User roles</h2>' +
        '<a class="btn-link" href="#/permissions">Manage ' + icon("chev-right") + "</a></div>" +
      '<div class="status-chips">' + rows + "</div>" +
    "</section>"
  );
}

/* Admin: portal configuration cards — every integration is a stub. */
function configCardsSection() {
  const cards = [
    { icon: "shield",   name: "Authentication", desc: "Microsoft Entra ID sign-in via MSAL.js.",          status: "Simulated", tag: "TODO(EntraID)" },
    { icon: "clipboard", name: "Data",          desc: "Requests, balances and history in Dataverse tables.", status: "Mock data", tag: "TODO(Dataverse)" },
    { icon: "folder",   name: "Documents",      desc: "SharePoint document libraries via Microsoft Graph.", status: "Mock data", tag: "TODO(SharePoint)" },
    { icon: "send",     name: "Approvals",      desc: "Power Automate flows with email/Teams notifications.", status: "Simulated", tag: "TODO(PowerAutomate)" }
  ].map((c) =>
    '<article class="config-card">' +
      '<span class="qa-icon">' + icon(c.icon) + "</span>" +
      '<div class="config-body">' +
        "<h3>" + esc(c.name) + '<span class="config-pill">' + esc(c.status) + "</span></h3>" +
        "<p>" + esc(c.desc) + "</p>" +
        '<code class="todo-tag">' + esc(c.tag) + "</code>" +
      "</div>" +
    "</article>"
  ).join("");
  return (
    '<section aria-label="Portal configuration">' +
      '<h2 class="section-title">Portal configuration</h2>' +
      '<div class="config-grid">' + cards + "</div>" +
    "</section>"
  );
}

/* ------------------------------------------------------------
   Dashboard (home)
   ------------------------------------------------------------ */

function dashSkeletonHtml() {
  return (
    '<div class="page" aria-busy="true" aria-label="Loading dashboard">' +
      '<div class="skeleton sk-title"></div>' +
      '<div class="stat-grid">' + '<div class="skeleton sk-stat"></div>'.repeat(4) + "</div>" +
      '<div class="qa-grid">' + '<div class="skeleton sk-qa"></div>'.repeat(4) + "</div>" +
      '<div class="grid-2">' +
        '<div class="skeleton sk-block"></div>' +
        '<div class="rail"><div class="skeleton sk-card"></div><div class="skeleton sk-card"></div></div>' +
      "</div>" +
    "</div>"
  );
}

window.Views.dashboard = function (main) {
  /* Loading simulation on the first visit per session only.
     TODO(Dataverse): in production the skeleton shows while the
     Web API aggregate queries are in flight. */
  let seen = "1";
  try {
    seen = sessionStorage.getItem("epportal.dash.seen");
    if (!seen) sessionStorage.setItem("epportal.dash.seen", "1");
  } catch (e) { /* storage blocked — skip the simulation */ }

  if (!seen) {
    main.innerHTML = dashSkeletonHtml();
    setTimeout(() => {
      const route = (location.hash.replace(/^#\//, "") || "dashboard").split("?")[0];
      if (App.user && route === "dashboard") renderDashboard(main);
    }, 500);
    return;
  }
  renderDashboard(main);
};

function renderDashboard(main) {
  const user = App.user;
  const role = user.role;
  const now = new Date();
  const hour = now.getHours();
  const greeting = hour < 12 ? "Good morning" : hour < 18 ? "Good afternoon" : "Good evening";
  const firstName = user.name.split(" ")[0];

  const allRequests = Store.getAllRequests();
  const myRequests = Store.getMyRequests(user);
  const myOpen = myRequests.filter((r) => r.status === "pending" || r.status === "in-review");
  const approvals = can(user, "approvals") ? approvalsFor(user) : [];
  const leave = onLeaveToday();
  const holiday = nextHoliday();
  const docsCount = visibleDocuments(user).length;

  /* ---- role-specific stat cards ---- */
  let stats;
  if (role === "employee") {
    stats = [
      { icon: "clock", accent: "amber",        label: "Pending requests", value: String(myOpen.length), hint: "Awaiting a decision" },
      { icon: "check-circle", accent: "teal",  label: "Approved requests", value: String(myRequests.filter((r) => r.status === "approved").length), hint: "All time" },
      { icon: "x-circle", accent: "blue",      label: "Rejected requests", value: String(myRequests.filter((r) => r.status === "rejected").length), hint: "All time" },
      { icon: "folder", accent: "purple",      label: "Documents available", value: String(docsCount), hint: "Policies, payslips & personal files" }
    ];
  } else if (role === "manager") {
    const teamMonth = allRequests.filter((r) => r.dept === user.dept && r.status !== "draft" &&
      new Date(r.submitted).getMonth() === now.getMonth() &&
      new Date(r.submitted).getFullYear() === now.getFullYear()).length;
    stats = [
      { icon: "check-circle", accent: "amber", label: "Awaiting your approval", value: String(approvals.length), hint: "Across your team" },
      { icon: "calendar", accent: "blue",      label: "Leave awaiting approval", value: String(approvals.filter((r) => r.kind === "leave").length), hint: user.dept + " department" },
      { icon: "users", accent: "teal",         label: "Team on leave today", value: String(leave.filter((r) => r.dept === user.dept).length), hint: "Approved absences" },
      { icon: "clipboard", accent: "purple",   label: "Team requests this month", value: String(teamMonth), hint: now.toLocaleDateString("en-US", { month: "long" }) }
    ];
  } else if (role === "hr") {
    const pendingLeave = allRequests.filter((r) => r.kind === "leave" && (r.status === "pending" || r.status === "in-review"));
    stats = [
      { icon: "calendar", accent: "amber", label: "Open leave requests", value: String(pendingLeave.length), hint: "Org-wide, awaiting decision" },
      { icon: "users", accent: "blue",     label: "Employees", value: String(DATA.employees.length), hint: "Active in directory" },
      { icon: "clock", accent: "teal",     label: "On leave today", value: String(leave.length), hint: "Approved absences" },
      { icon: "folder", accent: "purple",  label: "HR documents", value: String(docsCount), hint: "Published to the portal" }
    ];
  } else if (role === "payroll") {
    const processed = allRequests.filter((r) => r.kind === "payroll" && r.status === "approved").length;
    stats = [
      { icon: "banknote", accent: "amber",    label: "Forms to process", value: String(approvals.length), hint: "In the payroll queue" },
      { icon: "check-circle", accent: "teal", label: "Processed", value: String(processed), hint: "Approved payroll forms" },
      { icon: "clock", accent: "blue",        label: "Payroll cut-off", value: "Jul 25", hint: "Submissions after this wait a cycle" },
      { icon: "calendar", accent: "purple",   label: "Next pay date", value: "Jul 31", hint: "Last business day of the month" }
    ];
  } else { // admin
    const pendingAll = allRequests.filter((r) => r.status === "pending" || r.status === "in-review");
    const depts = new Set(DATA.employees.map((e) => e.dept));
    stats = [
      { icon: "users", accent: "blue",         label: "Employees", value: String(DATA.employees.length), hint: depts.size + " departments" },
      { icon: "check-circle", accent: "amber", label: "Pending approvals", value: String(pendingAll.length), hint: "Org-wide" },
      { icon: "folder", accent: "teal",        label: "Documents", value: String(allDocuments().length), hint: "Across all folders" },
      { icon: "clock", accent: "purple",       label: "Next holiday", value: UI.formatDate(holiday.date), hint: holiday.name }
    ];
  }

  /* ---- role-specific quick actions ---- */
  const actionsByRole = {
    employee: [
      { label: "Submit Leave Request", icon: "calendar", hash: "#/leave" },
      { label: "Submit Payroll Request", icon: "banknote", hash: "#/payroll" },
      { label: "Upload Document", icon: "upload", hash: "#/documents", upload: true },
      { label: "View My Requests", icon: "clipboard", hash: "#/requests" }
    ],
    manager: [
      { label: "Review approvals", icon: "check-circle", hash: "#/approvals" },
      { label: "Submit Leave Request", icon: "calendar", hash: "#/leave" },
      { label: "Team Documents", icon: "folder", hash: "#/documents" },
      { label: "View My Requests", icon: "clipboard", hash: "#/requests" }
    ],
    hr: [
      { label: "Review leave requests", icon: "check-circle", hash: "#/approvals" },
      { label: "HR dashboard", icon: "shield", hash: "#/admin" },
      { label: "Upload Document", icon: "upload", hash: "#/documents", upload: true },
      { label: "Submit Leave Request", icon: "calendar", hash: "#/leave" }
    ],
    payroll: [
      { label: "Process payroll forms", icon: "banknote", hash: "#/payroll" },
      { label: "Payroll documents", icon: "folder", hash: "#/documents" },
      { label: "View My Requests", icon: "clipboard", hash: "#/requests" }
    ],
    admin: [
      { label: "Admin dashboard", icon: "shield", hash: "#/admin" },
      { label: "Review approvals", icon: "check-circle", hash: "#/approvals" },
      { label: "Permissions", icon: "lock", hash: "#/permissions" },
      { label: "Admin Guide", icon: "info", hash: "#/help" }
    ]
  };
  const quickActions = actionsByRole[role].map((a) =>
    '<a class="qa" href="' + a.hash + '"' + (a.upload ? ' data-upload-intent' : "") + ">" +
      '<span class="qa-icon">' + icon(a.icon) + "</span><span>" + esc(a.label) + "</span></a>"
  ).join("");

  /* ---- role-specific main table ---- */
  let tableTitle, tableRows, tableHeaders, tableLink, showEmployee;
  if (role === "employee") {
    tableTitle = "My recent requests";
    tableLink = { label: "View all", hash: "#/requests" };
    showEmployee = false;
    tableRows = myRequests.slice(0, 5);
    tableHeaders = ["Request", "Type", "Submitted", "Status"];
  } else if (role === "manager" || role === "hr") {
    tableTitle = role === "manager" ? "Team pending approvals" : "Leave requests awaiting decision";
    tableLink = { label: "Go to approvals", hash: "#/approvals" };
    showEmployee = true;
    tableRows = approvals.slice(0, 5);
    tableHeaders = ["Employee", "Request", "Type", "Submitted", "Status"];
  } else if (role === "payroll") {
    tableTitle = "Payroll requests awaiting review";
    tableLink = { label: "Open queue", hash: "#/payroll" };
    showEmployee = true;
    tableRows = approvals.slice(0, 5);
    tableHeaders = ["Employee", "Request", "Type", "Submitted", "Status"];
  } else {
    tableTitle = "Latest requests across the company";
    tableLink = { label: "Open admin dashboard", hash: "#/admin" };
    showEmployee = true;
    tableRows = allRequests.filter((r) => r.status !== "draft").slice(0, 5);
    tableHeaders = ["Employee", "Request", "Type", "Submitted", "Status"];
  }
  const tableHtml = tableRows.length
    ? UI.table(tableHeaders, requestRowsHTML(tableRows, { showEmployee }))
    : UI.empty("check-circle", "Nothing here", "There are no requests to show right now.");

  /* ---- role-specific right rail ---- */
  let rail;
  if (role === "employee") {
    rail = docListCard("Recent documents", user) + timelineWidgetCard(user) + announcementsCard();
  } else if (role === "manager") {
    const teamActivity = allRequests.filter((r) => r.dept === user.dept && r.status !== "draft");
    rail = activityFeedCard("Team activity", teamActivity) + announcementsCard() + holidaysCard();
  } else if (role === "hr") {
    rail = docListCard("Employee document activity", user) +
      statusBreakdownCard("Leave requests overview", allRequests.filter((r) => r.kind === "leave" && r.status !== "draft")) +
      announcementsCard();
  } else if (role === "payroll") {
    rail = docListCard("Payroll document activity", user) + announcementsCard();
  } else {
    rail = rolesOverviewCard() + announcementsCard();
  }

  /* ---- payroll-only sensitive-requests notice ---- */
  let sensitiveNote = "";
  if (role === "payroll" || role === "admin") {
    const pendingBank = allRequests.filter((r) =>
      r.kind === "payroll" &&
      (r.status === "pending" || r.status === "in-review") &&
      r.details && r.details["Form"] === "Bank Details Update").length;
    if (role === "payroll") {
      sensitiveNote =
        '<div class="info-banner warn" role="note">' + icon("lock") +
          "<span><strong>Sensitive requests:</strong> " +
          (pendingBank
            ? pendingBank + " pending bank-detail change" + (pendingBank === 1 ? "" : "s") +
              " in the queue — verify the employee's identity before processing."
            : "no bank-detail changes pending. Always verify identity before processing account changes.") +
          "</span></div>";
    }
  }

  main.innerHTML =
    '<div class="page">' +
      UI.pageHeader(
        greeting + ", " + firstName,
        esc(UI.formatDateLong(now)) + " · Signed in as " + esc(user.title) + " " + UI.roleBadge(role)
      ) +
      '<section class="stat-grid" aria-label="Key figures">' +
        stats.map((s) => UI.statCard(s)).join("") +
      "</section>" +
      sensitiveNote +
      '<section aria-label="Quick actions">' +
        '<h2 class="section-title">Quick actions</h2>' +
        '<div class="qa-grid">' + quickActions + "</div>" +
      "</section>" +
      '<div class="grid-2">' +
        '<section class="card" aria-label="' + esc(tableTitle) + '">' +
          '<div class="card-head"><h2 class="card-title">' + esc(tableTitle) + "</h2>" +
            '<a class="btn-link" href="' + tableLink.hash + '">' + esc(tableLink.label) + " " + icon("chev-right") + "</a>" +
          "</div>" + tableHtml +
        "</section>" +
        '<div class="rail">' + rail + "</div>" +
      "</div>" +
      (role === "admin" ? configCardsSection() : "") +
    "</div>";

  bindDetailsButtons(main);
  main.querySelectorAll("[data-upload-intent]").forEach((a) => {
    a.addEventListener("click", () => { App.uploadIntent = true; });
  });
}

/* ------------------------------------------------------------
   Approvals — team approval overview
   (manager: own department · HR: all leave · admin: everything)
   ------------------------------------------------------------ */

window.Views.approvals = function (main) {
  const user = App.user;

  const scopeText = {
    manager: "Pending requests from the " + user.dept + " team.",
    hr: "Pending leave requests across the whole company.",
    admin: "All pending requests across the company."
  }[user.role] || "";

  function render() {
    const items = approvalsFor(user);

    const rows = items.map((r) =>
      "<tr>" +
        '<td><span class="cell-person">' + UI.avatar(r.employee, "xs") +
          "<span>" + esc(r.employee) + '<span class="cell-sub">' + esc(r.dept) + "</span></span></span></td>" +
        '<td><button type="button" class="link-quiet" data-details="' + esc(r.id) + '">' + esc(r.title) + "</button>" +
          '<span class="cell-sub">' + esc(r.id) + "</span></td>" +
        "<td>" + UI.kindTag(r.kind) + "</td>" +
        '<td class="cell-date">' + UI.formatDate(r.submitted) + "</td>" +
        "<td>" + UI.badge(r.status) + "</td>" +
        '<td class="cell-actions">' +
          '<button type="button" class="btn btn-sm btn-primary" data-approve="' + esc(r.id) + '">Approve</button>' +
          '<button type="button" class="btn btn-sm btn-outline-danger" data-reject="' + esc(r.id) + '">Reject</button>' +
        "</td>" +
      "</tr>"
    ).join("");

    main.innerHTML =
      '<div class="page">' +
        UI.pageHeader("Approvals", esc(scopeText)) +
        (items.length
          ? '<section class="card">' +
              '<div class="card-head"><h2 class="card-title">Waiting for a decision</h2>' +
                '<span class="count-chip">' + items.length + "</span></div>" +
              UI.table(["Employee", "Request", "Type", "Submitted", "Status", "Actions"], rows) +
            "</section>"
          : UI.empty("check-circle", "All caught up",
              "There are no requests waiting for your approval right now.")) +
      "</div>";

    bindDetailsButtons(main);
    main.querySelectorAll("[data-approve]").forEach((btn) => {
      btn.addEventListener("click", () => Req.decide(btn.dataset.approve, "approved", render));
    });
    main.querySelectorAll("[data-reject]").forEach((btn) => {
      btn.addEventListener("click", () => Req.decide(btn.dataset.reject, "rejected", render));
    });
  }

  render();
};

/* ------------------------------------------------------------
   HR & Admin dashboard
   ------------------------------------------------------------ */

window.Views.admin = function (main) {
  const all = Store.getAllRequests().filter((r) => r.status !== "draft");
  const leave = onLeaveToday();

  /* Headcount by department */
  const deptCounts = {};
  DATA.employees.forEach((e) => { deptCounts[e.dept] = (deptCounts[e.dept] || 0) + 1; });
  const maxDept = Math.max.apply(null, Object.values(deptCounts));
  const deptBars = Object.keys(deptCounts).sort((a, b) => deptCounts[b] - deptCounts[a]).map((dept) =>
    '<div class="bar-row">' +
      '<span class="bar-label">' + esc(dept) + "</span>" +
      '<span class="bar-track"><span class="bar-fill" style="width:' +
        Math.round((deptCounts[dept] / maxDept) * 100) + '%"></span></span>' +
      '<span class="bar-value">' + deptCounts[dept] + "</span>" +
    "</div>"
  ).join("");

  /* Requests by status */
  const statusCounts = {};
  all.forEach((r) => { statusCounts[r.status] = (statusCounts[r.status] || 0) + 1; });
  const statusChips = Object.keys(STATUS_META)
    .filter((s) => statusCounts[s])
    .map((s) =>
      '<div class="status-chip-row">' + UI.badge(s) +
      '<span class="status-chip-count">' + statusCounts[s] + "</span></div>"
    ).join("");

  const pendingCount = all.filter((r) => r.status === "pending" || r.status === "in-review").length;

  const recentRows = requestRowsHTML(all.slice(0, 8), { showEmployee: true });

  const directoryRows = DATA.employees.map((e) =>
    "<tr>" +
      '<td><span class="cell-person">' + UI.avatar(e.name, "xs") +
        "<span>" + esc(e.name) + '<span class="cell-sub">' + esc(e.email) + "</span></span></span></td>" +
      "<td>" + esc(e.title) + "</td>" +
      "<td>" + esc(e.dept) + "</td>" +
      "<td>" + esc(e.location) + "</td>" +
    "</tr>"
  ).join("");

  main.innerHTML =
    '<div class="page">' +
      UI.pageHeader("HR & Admin Dashboard",
        "Company-wide overview of people, requests and documents.",
        '<a class="btn btn-primary" href="#/approvals">' + icon("check-circle") + " Review approvals</a>") +
      '<section class="stat-grid" aria-label="Company figures">' +
        UI.statCard({ icon: "users", accent: "blue", label: "Employees", value: String(DATA.employees.length), hint: Object.keys(deptCounts).length + " departments" }) +
        UI.statCard({ icon: "clipboard", accent: "amber", label: "Pending requests", value: String(pendingCount), hint: "Awaiting a decision" }) +
        UI.statCard({ icon: "clock", accent: "teal", label: "On leave today", value: String(leave.length), hint: leave.map((r) => r.employee.split(" ")[0]).join(", ") || "Everyone is in" }) +
        UI.statCard({ icon: "folder", accent: "purple", label: "Documents", value: String(allDocuments().length), hint: "Across all folders" }) +
      "</section>" +
      '<div class="grid-2">' +
        '<section class="card" aria-label="Headcount by department">' +
          '<div class="card-head"><h2 class="card-title">Headcount by department</h2></div>' +
          '<div class="bar-chart">' + deptBars + "</div>" +
        "</section>" +
        '<section class="card" aria-label="Requests by status">' +
          '<div class="card-head"><h2 class="card-title">Requests by status</h2></div>' +
          '<div class="status-chips">' + statusChips + "</div>" +
        "</section>" +
      "</div>" +
      '<section class="card" aria-label="Latest requests">' +
        '<div class="card-head"><h2 class="card-title">Latest requests</h2>' +
          '<a class="btn-link" href="#/approvals">Go to approvals ' + icon("chev-right") + "</a></div>" +
        UI.table(["Employee", "Request", "Type", "Submitted", "Status"], recentRows) +
      "</section>" +
      '<section class="card" aria-label="Employee directory">' +
        '<div class="card-head"><h2 class="card-title">Employee directory</h2>' +
          '<span class="count-chip">' + DATA.employees.length + "</span></div>" +
        UI.table(["Employee", "Title", "Department", "Location"], directoryRows) +
      "</section>" +
    "</div>";

  bindDetailsButtons(main);
};

/* ------------------------------------------------------------
   Permissions — admin-only role & access demo screen
   ------------------------------------------------------------
   ⚠ Frontend simulation ONLY. Editing a role here updates a
   localStorage override so the demo feels real, but grants nothing.
   Production stack for this screen:
     TODO(EntraID):    role = Entra ID security-group membership
     TODO(PowerPages): groups map to Power Pages Web Roles
     TODO(Dataverse):  Web Roles gate Table Permissions
     TODO(SharePoint): folder access = SharePoint permissions
   ------------------------------------------------------------ */

window.Views.permissions = function (main) {

  function render() {
    const rows = DATA.employees.map((e) => {
      const role = employeeRole(e);
      const folders = visibleFolders({ role });
      return "<tr>" +
        '<td><span class="cell-person">' + UI.avatar(e.name, "xs") +
          "<span>" + esc(e.name) + '<span class="cell-sub">' + esc(e.email) + "</span></span></span></td>" +
        "<td>" + UI.roleBadge(role) + "</td>" +
        "<td>" + esc(e.dept) + "</td>" +
        '<td><div class="perm-chips">' +
          folders.map((f) => '<span class="perm-chip">' + esc(f.name) + "</span>").join("") +
        "</div></td>" +
        '<td class="cell-actions">' +
          '<button type="button" class="btn btn-sm btn-outline" data-edit-role="' + esc(e.id) + '">Edit role</button>' +
        "</td>" +
      "</tr>";
    }).join("");

    main.innerHTML =
      '<div class="page">' +
        UI.pageHeader("Permissions",
          "Who can access what — roles drive navigation, folders and approvals.") +
        '<div class="info-banner" role="note">' + icon("info") +
          "<span><strong>Demo simulation:</strong> in production, this would be managed through " +
          "<strong>Microsoft Entra ID groups</strong>, <strong>Power Pages Web Roles</strong>, " +
          "<strong>Table Permissions</strong>, and <strong>SharePoint permissions</strong> — " +
          "never edited from a browser screen like this one.</span>" +
        "</div>" +
        '<section class="card">' +
          '<div class="card-head"><h2 class="card-title">Users &amp; roles</h2>' +
            '<span class="count-chip">' + DATA.employees.length + " users</span></div>" +
          UI.table(["User", "Role", "Department", "Allowed folders", "Actions"], rows) +
        "</section>" +
        '<p class="preview-note">' + icon("info") +
          "<span>Role edits here persist to localStorage so the demo feels real, but they only update this table — " +
          "the five demo sign-in accounts keep their fixed roles.</span></p>" +
      "</div>";

    main.querySelectorAll("[data-edit-role]").forEach((btn) => {
      btn.addEventListener("click", () => openRoleModal(btn.dataset.editRole));
    });
  }

  function openRoleModal(empId) {
    const emp = DATA.employees.find((e) => e.id === empId);
    if (!emp) return;
    const current = employeeRole(emp);

    const options = Object.keys(ROLE_META).map((r) =>
      '<option value="' + r + '"' + (r === current ? " selected" : "") + ">" +
        ROLE_META[r].label + "</option>"
    ).join("");

    const modal = UI.openModal({
      title: "Edit role — " + emp.name,
      body:
        '<div class="detail-meta">' + UI.avatar(emp.name, "sm") +
          "<span>" + esc(emp.title) + " · " + esc(emp.dept) + "</span>" + UI.roleBadge(current) +
        "</div>" +
        '<div class="field">' +
          '<label for="perm-role">Portal role</label>' +
          '<select id="perm-role" class="select">' + options + "</select>" +
        "</div>" +
        '<p class="preview-note">' + icon("info") +
          "<span>Simulation only. In production this action adds/removes the user from an " +
          "<strong>Entra ID security group</strong>; Power Pages Web Roles, Dataverse Table Permissions " +
          "and SharePoint pick the change up automatically.</span></p>",
      footer:
        '<button type="button" class="btn btn-subtle" data-act="cancel">Cancel</button>' +
        '<button type="button" class="btn btn-primary" data-act="save">Save role</button>'
    });

    modal.el.querySelector('[data-act="cancel"]').addEventListener("click", modal.close);
    modal.el.querySelector('[data-act="save"]').addEventListener("click", () => {
      const role = modal.el.querySelector("#perm-role").value;
      /* TODO(EntraID): POST /groups/{group-id}/members/$ref via Graph. */
      Store.setEmployeeRole(emp.id, role);
      modal.close();
      UI.toast("Role for " + emp.name + " set to " + ROLE_META[role].label + " (simulated).");
      setTimeout(() => {
        UI.toast("In production this updates Entra ID group membership and Web Roles.", "info");
      }, 700);
      render();
    });
  }

  render();
};

/* ------------------------------------------------------------
   Admin Guide — handoff & help page (admin only)
   ------------------------------------------------------------ */

window.Views.help = function (main) {

  function guideCard(num, title, bodyHtml) {
    return (
      '<section class="card guide-card">' +
        '<div class="card-head"><h2 class="card-title"><span class="guide-num">' + num + "</span>" +
          esc(title) + "</h2></div>" + bodyHtml +
      "</section>"
    );
  }

  main.innerHTML =
    '<div class="page page-narrow">' +
      UI.pageHeader("Admin Guide",
        "How this MVP is wired today, and how each piece connects to the Power Platform later.") +
      '<div class="info-banner" role="note">' + icon("info") +
        "<span>Every integration point in the code is marked with a searchable tag: " +
        '<code class="todo-tag">TODO(EntraID)</code> <code class="todo-tag">TODO(Dataverse)</code> ' +
        '<code class="todo-tag">TODO(PowerAutomate)</code> <code class="todo-tag">TODO(SharePoint)</code> ' +
        '<code class="todo-tag">TODO(PowerPages)</code></span>' +
      "</div>" +

      guideCard(1, "Add a new form",
        '<ol class="guide-steps">' +
          "<li>Open <code>assets/js/data.js</code> and add an entry to <code>DATA.payrollForms</code> — " +
            "give it an <code>id</code>, <code>name</code>, <code>icon</code>, <code>desc</code> and a <code>fields</code> array.</li>" +
          "<li>Supported field types: <code>text</code>, <code>number</code>, <code>date</code>, <code>month</code>, " +
            "<code>select</code>, <code>textarea</code>, <code>checkbox</code>, <code>file</code> — plus flags like " +
            "<code>required</code>, <code>minLen</code>, <code>min</code>/<code>max</code> and <code>noFuture</code>.</li>" +
          "<li>The Payroll Forms page renders the card, the modal form and all validation automatically — no other code changes.</li>" +
          "<li>Later: create the matching Dataverse table and approval flow (sections 2–3), then point the submit handler at them.</li>" +
        "</ol>") +

      guideCard(2, "Map form data to Dataverse",
        '<ol class="guide-steps">' +
          "<li>Each request kind maps to a table: leave → <code>cr_leaverequest</code>, each payroll form → its own table " +
            "(e.g. <code>cr_bankdetailsupdate</code>). Form fields map 1:1 to columns.</li>" +
          "<li>Status maps to <code>statuscode</code> (Draft / Pending Approval / Approved / Rejected / Cancelled) — the same " +
            "states this demo keeps in localStorage.</li>" +
          "<li>The approval timeline maps to a child table (<code>cr_requesthistory</code>) written by the flow.</li>" +
          "<li>Replace the <code>Store.addRequest / updateRequest</code> calls (search <code>TODO(Dataverse)</code> in " +
            "<code>forms.js</code> and <code>data.js</code>) with Dataverse Web API calls.</li>" +
        "</ol>") +

      guideCard(3, "Connect Power Automate approval flows",
        '<ol class="guide-steps">' +
          "<li>One flow per request kind, triggered on Dataverse row creation (or an HTTP trigger during transition).</li>" +
          "<li>The flow runs <em>Start and wait for an approval</em>, assigning the manager for leave and the payroll team for payroll forms.</li>" +
          "<li>On response, the flow updates <code>statuscode</code>, appends a history row, and sends the email/Teams " +
            "notification that this demo simulates with toasts.</li>" +
          "<li>All simulated hand-off points are marked <code>TODO(PowerAutomate)</code> in <code>forms.js</code>.</li>" +
        "</ol>") +

      guideCard(4, "Manage document permissions",
        '<ol class="guide-steps">' +
          "<li>Each Document Center folder maps to a SharePoint document library (or folder) — see <code>DATA.folders</code>.</li>" +
          "<li>Access is enforced by SharePoint permissions + Power Pages Web Roles / Table Permissions, <strong>not</strong> by the " +
            "client-side filter this demo uses (search <code>TODO(SharePoint)</code> in <code>documents.js</code>).</li>" +
          "<li>Uploads become Graph upload sessions; downloads/previews use the driveItem download and preview APIs.</li>" +
          "<li>Employee Personal Files use per-user folders with item-level permissions.</li>" +
        "</ol>") +

      guideCard(5, "Change user roles",
        '<ol class="guide-steps">' +
          "<li>Create one Entra ID security group per role (Employee, Manager, HR, Payroll, Admin).</li>" +
          "<li>Map each group to a Power Pages Web Role; Table Permissions and page access follow from there.</li>" +
          "<li>To change someone's access, change their group membership in Entra ID — nothing in the portal code changes.</li>" +
          "<li>The Permissions screen in this demo shows the intended model; in production it becomes read-only or links to Entra ID.</li>" +
        "</ol>") +

      '<section class="card guide-card">' +
        '<div class="card-head"><h2 class="card-title"><span class="guide-num">' + icon("eye") + "</span>" +
          "Handoff Video Checklist</h2></div>" +
        '<p class="guide-lede">Suggested walkthrough to record for the client — 5–8 minutes total:</p>' +
        '<ul class="check-list">' +
          "<li>Sign-in screen and the simulated Microsoft account picker.</li>" +
          "<li>Switch through all five demo roles and show how navigation and data change.</li>" +
          "<li>Submit a leave request as Employee (validation, draft, attachment), then approve it as Manager.</li>" +
          "<li>Open a request's details and walk through the approval timeline and simulated notifications.</li>" +
          "<li>Submit a Bank Details Update and show the confirmation checkbox + payroll queue warning.</li>" +
          "<li>Tour the Document Center: folders per role, restricted-folder state, drag-and-drop upload, preview and delete.</li>" +
          "<li>Show the Permissions screen and explain the Entra ID / Web Roles model.</li>" +
          "<li>Finish with this Admin Guide and where the TODO tags live in the code.</li>" +
        "</ul>" +
      "</section>" +
    "</div>";
};
