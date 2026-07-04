/* ============================================================
   forms.js — Leave Request, Payroll Forms, My Requests
   + shared request helpers (details modal, timeline, decisions)
   ============================================================
   Frontend simulation of the interactive forms module.

   TODO(Dataverse): every submit below becomes a row insert into a
   Dataverse table (cr_leaverequest, cr_payslip_request, …) via the
   Web API; drafts map to rows with statecode = Draft.

   TODO(PowerAutomate): every submit/approve/reject becomes a call
   to an HTTP-triggered cloud flow, e.g.

     POST https://prod-xx.westus.logic.azure.com/workflows/{id}/triggers/manual/paths/invoke
     body: { requestType, employeeId, payload }

   The flow writes to Dataverse, starts an Approvals process and
   notifies the approver by email/Teams. The localStorage writes in
   Store.* and the toasts below are the demo stand-in for that
   round trip — no data leaves the browser.
   ============================================================ */

"use strict";

/* When "Edit" is clicked on a leave draft in My Requests, the draft
   id is parked here and consumed by the Leave view on next render. */
let _resumeDraftId = null;

/* ------------------------------------------------------------
   Small form helpers
   ------------------------------------------------------------ */

function fieldError(input, message) {
  const field = input.closest(".field");
  field.classList.add("has-error");
  input.setAttribute("aria-invalid", "true");
  let err = field.querySelector(".field-error");
  if (!err) {
    err = document.createElement("p");
    err.className = "field-error";
    field.appendChild(err);
  }
  err.textContent = message;
}

function clearErrors(root) {
  root.querySelectorAll(".field.has-error").forEach((f) => f.classList.remove("has-error"));
  root.querySelectorAll("[aria-invalid]").forEach((i) => i.removeAttribute("aria-invalid"));
  root.querySelectorAll(".field-error").forEach((e) => e.remove());
}

function toISODate(d) {
  // Local date, not UTC — avoids an off-by-one day west of Greenwich.
  return d.getFullYear() + "-" +
    String(d.getMonth() + 1).padStart(2, "0") + "-" +
    String(d.getDate()).padStart(2, "0");
}

/* "Jul 4, 2026, 9:15 AM" — used on timeline entries. */
function fmtDT(iso) {
  if (!iso) return "—";
  const d = new Date(iso);
  return UI.formatDate(iso) + ", " +
    d.toLocaleTimeString("en-US", { hour: "numeric", minute: "2-digit" });
}

/* "2026-06" (input[type=month]) → "June 2026". */
function fmtMonth(value) {
  if (!/^\d{4}-\d{2}$/.test(value)) return value;
  return new Date(value + "-01T12:00:00")
    .toLocaleDateString("en-US", { month: "long", year: "numeric" });
}

/* Delayed info toast simulating the Power Automate hand-off. */
function simulateFlowToast() {
  setTimeout(() => {
    UI.toast("In production, this will trigger a Power Automate approval flow and email notification.", "info");
  }, 700);
}

/* ------------------------------------------------------------
   Attachment control (optional file upload UI)
   Only file METADATA is kept — contents never leave the browser.
   TODO(Dataverse):  becomes a file column on the request row.
   TODO(SharePoint): or an upload to a request-attachments library.
   ------------------------------------------------------------ */

function attachmentFieldHtml(id, label, hint) {
  return (
    '<div class="field">' +
      '<span class="field-label" id="' + id + '-label">' + esc(label) + ' <span class="optional">(optional)</span></span>' +
      '<div class="attach-box">' +
        '<button type="button" class="btn btn-subtle btn-sm" id="' + id + '-btn" aria-describedby="' + id + '-label">' +
          icon("upload") + " Attach file</button>" +
        '<span class="attach-hint">' + esc(hint || "PDF, image or document") + "</span>" +
      "</div>" +
      '<input type="file" id="' + id + '-input" class="visually-hidden" tabindex="-1" aria-hidden="true">' +
      '<div id="' + id + '-chip" hidden></div>' +
    "</div>"
  );
}

function bindAttachment(root, id) {
  const input = root.querySelector("#" + id + "-input");
  const chip = root.querySelector("#" + id + "-chip");
  let file = null;
  root.querySelector("#" + id + "-btn").addEventListener("click", () => input.click());
  input.addEventListener("change", () => {
    const f = input.files[0];
    if (!f) return;
    file = f;
    const dot = f.name.lastIndexOf(".");
    const ext = dot > 0 ? f.name.slice(dot + 1).toLowerCase() : "file";
    chip.hidden = false;
    chip.innerHTML =
      '<div class="file-chip">' + UI.fileIcon(ext) +
        '<span class="file-chip-body"><span class="file-chip-name">' + esc(f.name) + "</span>" +
        '<span class="cell-sub">' + UI.fileSize(f.size) + "</span></span>" +
        '<button type="button" class="icon-btn danger" aria-label="Remove attachment">' + icon("x") + "</button>" +
      "</div>";
    chip.querySelector("button").addEventListener("click", () => {
      file = null;
      input.value = "";
      chip.hidden = true;
      chip.innerHTML = "";
    });
  });
  return { label: () => (file ? file.name + " (" + UI.fileSize(file.size) + ")" : null) };
}

/* ------------------------------------------------------------
   Req — shared request actions used across views
   ------------------------------------------------------------ */

const Req = {

  /* Approval timeline for a request. New requests store their
     timeline; seeded records get one synthesized from their fields
     so every request in the demo has a believable history.
     TODO(Dataverse): reads from a cr_request_history table.
     TODO(PowerAutomate): entries are written by the approval flow. */
  timelineFor(req) {
    if (req.timeline && req.timeline.length) return req.timeline;
    if (req.status === "draft") {
      return [{ time: req.submitted, title: "Draft created", state: "info",
        desc: "Saved by " + req.employee + " — not submitted yet" }];
    }
    const t = [
      { time: req.submitted, title: "Submitted", state: "ok",
        desc: "Request created by " + req.employee },
      { time: req.submitted, title: "Awaiting approval", state: "info",
        desc: "Approval flow notified the assigned approver (simulated)" }
    ];
    if (req.status === "in-review") {
      t.push({ time: req.submitted, title: "In review", state: "info",
        desc: "Being reviewed by the assigned approver" });
    } else if (req.status === "approved") {
      t.push({ time: req.decidedOn || req.submitted, title: "Approved", state: "ok",
        desc: "Approved by " + (req.approver || "approver") + " · email notification sent (simulated)" });
    } else if (req.status === "rejected") {
      t.push({ time: req.decidedOn || req.submitted, title: "Rejected", state: "bad",
        desc: "Rejected by " + (req.approver || "approver") +
          (req.note ? " — “" + req.note + "”" : "") + " · email notification sent (simulated)" });
    } else if (req.status === "cancelled") {
      t.push({ time: req.decidedOn || req.submitted, title: "Cancelled", state: "bad",
        desc: "Cancelled by " + req.employee });
    }
    return t;
  },

  /* Just the <li> items — reused by the dashboard timeline widget. */
  timelineItemsHtml(req) {
    return this.timelineFor(req).map((t) =>
      '<li class="tl-item ' + esc(t.state || "info") + '">' +
        '<span class="tl-dot" aria-hidden="true"></span>' +
        '<p class="tl-title">' + esc(t.title) +
          '<span class="tl-time">' + fmtDT(t.time) + "</span></p>" +
        (t.desc ? '<p class="tl-desc">' + esc(t.desc) + "</p>" : "") +
      "</li>"
    ).join("");
  },

  timelineHtml(req) {
    return (
      '<h3 class="modal-subhead">Approval timeline</h3>' +
      '<ol class="timeline">' + this.timelineItemsHtml(req) + "</ol>"
    );
  },

  /* Details modal for any request id. Shows all fields, the approval
     timeline and — for authorized roles — Approve/Reject actions. */
  openDetails(id) {
    const req = Store.getAllRequests().find((r) => r.id === id);
    if (!req) return;
    const user = App.user;
    const actionable = canDecideRequest(user, req);

    const detailRows = Object.keys(req.details || {}).map((label) =>
      "<div><dt>" + esc(label) + "</dt><dd>" + esc(req.details[label]) + "</dd></div>"
    ).join("");

    const flowNote = (req.status === "pending" || req.status === "in-review")
      ? '<p class="preview-note">' + icon("info") +
        "<span>In production, this request is tracked by a <strong>Power Automate approval flow</strong> " +
        "with email/Teams notifications. Approvals here are simulated in the browser.</span></p>"
      : "";

    const modal = UI.openModal({
      title: req.title,
      size: "lg",
      body:
        '<div class="detail-meta">' +
          '<span class="cell-person">' + UI.avatar(req.employee, "xs") + "<span>" + esc(req.employee) + "</span></span>" +
          UI.kindTag(req.kind) + UI.badge(req.status) +
        "</div>" +
        '<dl class="detail-list">' +
          "<div><dt>Request ID</dt><dd>" + esc(req.id) + "</dd></div>" +
          "<div><dt>" + (req.status === "draft" ? "Created" : "Submitted") + "</dt><dd>" + fmtDT(req.submitted) + "</dd></div>" +
          (req.range
            ? "<div><dt>Dates</dt><dd>" + UI.formatDate(req.range.from) + " – " + UI.formatDate(req.range.to) + "</dd></div>"
            : "") +
          detailRows +
        "</dl>" +
        this.timelineHtml(req) + flowNote,
      footer:
        '<button type="button" class="btn btn-subtle" data-act="close">Close</button>' +
        (actionable
          ? '<button type="button" class="btn btn-outline-danger" data-act="reject">Reject</button>' +
            '<button type="button" class="btn btn-primary" data-act="approve">' + icon("check") + " Approve</button>"
          : "")
    });

    modal.el.querySelector('[data-act="close"]').addEventListener("click", modal.close);
    if (actionable) {
      modal.el.querySelector('[data-act="approve"]').addEventListener("click", () => {
        modal.close();
        Req.decide(req.id, "approved", () => App.route());
      });
      modal.el.querySelector('[data-act="reject"]').addEventListener("click", () => {
        modal.close();
        Req.decide(req.id, "rejected", () => App.route());
      });
    }
  },

  /* Approve / reject with confirmation, timeline entry and a
     simulated email notification.
     TODO(PowerAutomate): becomes a "Respond to an approval" action;
     the rejection note maps to the approval response comments. */
  decide(id, status, onDone) {
    const req = Store.getAllRequests().find((r) => r.id === id);
    if (!req) return;

    const finalize = (note) => {
      const now = new Date().toISOString();
      const entry = status === "approved"
        ? { time: now, title: "Approved", state: "ok",
            desc: "Approved by " + App.user.name + " · email notification sent (simulated)" }
        : { time: now, title: "Rejected", state: "bad",
            desc: "Rejected by " + App.user.name +
              (note ? " — “" + note + "”" : "") + " · email notification sent (simulated)" };
      Store.updateRequest(id, {
        status,
        approver: App.user.name,
        decidedOn: now,
        note: note || undefined,
        timeline: Req.timelineFor(req).concat([entry])
      });
      UI.toast(req.id + (status === "approved" ? " approved." : " rejected."),
        status === "approved" ? "success" : "info");
      setTimeout(() => {
        UI.toast("Email notification sent to " + req.employee + " (simulated).", "info");
      }, 700);
      App.refreshNavBadge();
      if (onDone) onDone();
    };

    if (status === "approved") {
      UI.confirm({
        title: "Approve request",
        message: "Approve " + req.id + " — “" + req.title + "” from " + req.employee + "?",
        confirmLabel: "Approve"
      }).then((ok) => { if (ok) finalize(); });
      return;
    }

    /* Reject — custom modal with an optional note for the employee. */
    const modal = UI.openModal({
      title: "Reject request",
      body:
        '<p class="confirm-msg">Reject ' + esc(req.id) + " — “" + esc(req.title) + "” from " + esc(req.employee) + "?</p>" +
        '<div class="field">' +
          '<label for="reject-note">Note to employee <span class="optional">(optional)</span></label>' +
          '<textarea id="reject-note" class="textarea" rows="3" placeholder="Explain why this request was rejected…"></textarea>' +
        "</div>",
      footer:
        '<button type="button" class="btn btn-subtle" data-act="cancel">Cancel</button>' +
        '<button type="button" class="btn btn-danger" data-act="reject">Reject request</button>'
    });
    modal.el.querySelector('[data-act="cancel"]').addEventListener("click", modal.close);
    modal.el.querySelector('[data-act="reject"]').addEventListener("click", () => {
      const note = modal.el.querySelector("#reject-note").value.trim();
      modal.close();
      finalize(note);
    });
  }
};

/* ------------------------------------------------------------
   Leave Request view
   ------------------------------------------------------------ */

window.Views.leave = function (main) {
  const user = App.user;

  /* Resuming a saved draft? (set by My Requests → Edit) */
  const draftId = _resumeDraftId;
  _resumeDraftId = null;
  const draft = draftId
    ? Store.getAllRequests().find((r) =>
        r.id === draftId && r.status === "draft" && r.employeeId === user.id)
    : null;
  const saved = (draft && draft.form) || {};

  const LEAVE_TYPES = ["Annual Leave", "Sick Leave", "Unpaid Leave", "Emergency Leave", "Maternity/Paternity Leave"];
  const REASON_MIN = 15;

  const balances = DATA.leaveBalances[user.id] ||
    { annual: { total: 25, used: 0 }, sick: { total: 10, used: 0 }, emergency: { total: 3, used: 0 } };

  const balanceCards = [
    { key: "annual",    label: "Annual leave",    accent: "blue" },
    { key: "sick",      label: "Sick leave",      accent: "teal" },
    { key: "emergency", label: "Emergency leave", accent: "purple" }
  ].map((b) => {
    const bal = balances[b.key];
    const left = bal.total - bal.used;
    const pct = Math.round((bal.used / bal.total) * 100);
    return (
      '<article class="balance-card">' +
        '<div class="balance-top"><span>' + esc(b.label) + "</span>" +
          "<strong>" + left + ' <small>of ' + bal.total + " days left</small></strong></div>" +
        '<div class="meter" role="img" aria-label="' + esc(b.label) + ": " + bal.used + " of " + bal.total + ' days used">' +
          '<span class="meter-fill accent-' + b.accent + '" style="width:' + pct + '%"></span>' +
        "</div>" +
      "</article>"
    );
  }).join("");

  const todayISO = toISODate(new Date());

  /* Requester block is auto-filled and read-only.
     TODO(EntraID):  name/email/department come from the signed-in
                     Entra ID account claims (Graph /me).
     TODO(Dataverse): the approver comes from the manager lookup on
                     the employee row (Graph /me/manager). */
  const requesterHtml =
    '<div class="form-grid">' +
      '<div class="field"><label for="lv-name">Employee name</label>' +
        '<input id="lv-name" class="input" type="text" readonly value="' + esc(user.name) + '"></div>' +
      '<div class="field"><label for="lv-email">Email</label>' +
        '<input id="lv-email" class="input" type="email" readonly value="' + esc(user.email) + '"></div>' +
      '<div class="field"><label for="lv-dept">Department</label>' +
        '<input id="lv-dept" class="input" type="text" readonly value="' + esc(user.dept) + '"></div>' +
      '<div class="field"><label for="lv-approver">Approver</label>' +
        '<input id="lv-approver" class="input" type="text" readonly value="' + esc(user.manager) + '"></div>' +
    "</div>";

  main.innerHTML =
    '<div class="page page-narrow">' +
      UI.pageHeader("Leave Request",
        draft
          ? "Resuming draft " + esc(draft.id) + " — finish it and submit for approval."
          : "Check your balance and submit a new request for approval.") +
      '<section class="balance-grid" aria-label="Leave balances">' + balanceCards + "</section>" +
      '<section class="card">' +
        '<div class="card-head"><h2 class="card-title">' +
          (draft ? "Resume draft" : "New leave request") + "</h2>" +
          (draft ? UI.badge("draft") : "") +
        "</div>" +
        '<form id="leave-form" class="form" novalidate>' +
          '<h3 class="form-section-title">Requester</h3>' + requesterHtml +
          '<h3 class="form-section-title">Leave details</h3>' +
          '<div class="form-grid">' +
            '<div class="field">' +
              '<label for="lv-type">Leave type</label>' +
              '<select id="lv-type" class="select" required>' +
                '<option value="">Select a type…</option>' +
                LEAVE_TYPES.map((t) => "<option>" + t + "</option>").join("") +
              "</select>" +
            "</div>" +
            '<div class="field">' +
              '<label for="lv-from">Start date</label>' +
              '<input id="lv-from" class="input" type="date" min="' + todayISO + '" required>' +
            "</div>" +
            '<div class="field">' +
              '<label for="lv-to">End date</label>' +
              '<input id="lv-to" class="input" type="date" min="' + todayISO + '" required>' +
            "</div>" +
            '<div class="field field-static">' +
              '<span class="field-static-label">Working days</span>' +
              '<span class="field-static-value" id="lv-days" aria-live="polite">—</span>' +
            "</div>" +
          "</div>" +
          '<div class="field">' +
            '<label for="lv-reason">Reason</label>' +
            '<textarea id="lv-reason" class="textarea" rows="3" required ' +
              'placeholder="Briefly describe the reason (at least ' + REASON_MIN + ' characters) — your approver sees this."></textarea>' +
          "</div>" +
          attachmentFieldHtml("lv-attach", "Attachment", "Medical note or supporting document — metadata only in this demo") +
          '<div class="form-foot">' +
            '<p class="form-hint">' + icon("info") +
              " Submitting simulates a <strong>Power Automate approval flow</strong> to <strong>" + esc(user.manager) + "</strong>.</p>" +
            '<div class="form-foot-actions">' +
              '<button type="button" class="btn btn-subtle" id="lv-reset">Reset</button>' +
              '<button type="button" class="btn btn-outline" id="lv-draft">Save as draft</button>' +
              '<button type="submit" class="btn btn-primary">' + icon("send") + " Submit request</button>" +
            "</div>" +
          "</div>" +
        "</form>" +
      "</section>" +
    "</div>";

  const form = document.getElementById("leave-form");
  const typeEl = document.getElementById("lv-type");
  const fromEl = document.getElementById("lv-from");
  const toEl = document.getElementById("lv-to");
  const daysEl = document.getElementById("lv-days");
  const reasonEl = document.getElementById("lv-reason");
  const attach = bindAttachment(main, "lv-attach");

  function currentDays() {
    if (fromEl.value && toEl.value && fromEl.value <= toEl.value) {
      return UI.businessDays(fromEl.value + "T12:00:00", toEl.value + "T12:00:00");
    }
    return 0;
  }
  function updateDays() {
    const days = currentDays();
    daysEl.textContent = days > 0 ? days + (days === 1 ? " day" : " days") : "—";
  }
  fromEl.addEventListener("change", () => {
    if (fromEl.value && (!toEl.value || toEl.value < fromEl.value)) toEl.value = fromEl.value;
    toEl.min = fromEl.value || todayISO;
    updateDays();
  });
  toEl.addEventListener("change", updateDays);

  /* Prefill from a resumed draft (attachments can't be restored —
     File objects don't survive localStorage). */
  if (draft) {
    typeEl.value = saved.type || "";
    if (saved.from) { fromEl.value = saved.from; toEl.min = saved.from; }
    if (saved.to) toEl.value = saved.to;
    reasonEl.value = saved.reason || "";
    updateDays();
  }

  /* Reset / cancel — back to a blank form (drops draft-edit mode). */
  document.getElementById("lv-reset").addEventListener("click", () => {
    window.Views.leave(main);
  });

  /* Save as draft — minimal validation, keeps raw values for resume.
     TODO(Dataverse): draft rows use statecode = Draft. */
  document.getElementById("lv-draft").addEventListener("click", () => {
    clearErrors(form);
    if (!typeEl.value) {
      fieldError(typeEl, "Choose a leave type before saving a draft.");
      typeEl.focus();
      return;
    }
    const now = new Date().toISOString();
    const days = currentDays();
    const details = { "Leave type": typeEl.value, "Approver": user.manager };
    if (fromEl.value) details["From"] = UI.formatDate(fromEl.value + "T12:00:00");
    if (toEl.value) details["To"] = UI.formatDate(toEl.value + "T12:00:00");
    if (days > 0) details["Working days"] = String(days);
    if (reasonEl.value.trim()) details["Reason"] = reasonEl.value.trim();

    const payload = {
      kind: "leave",
      title: typeEl.value + " · draft",
      employee: user.name, employeeId: user.id, dept: user.dept,
      submitted: now, status: "draft",
      form: { type: typeEl.value, from: fromEl.value, to: toEl.value, reason: reasonEl.value },
      details,
      timeline: [{ time: now, title: "Draft created", state: "info",
        desc: "Saved by " + user.name + " — not submitted yet" }]
    };

    if (draft) Store.updateRequest(draft.id, payload);
    else Store.addRequest(Object.assign({ id: Store.nextRequestId() }, payload));
    UI.toast("Draft saved — resume it any time from My Requests.");
    location.hash = "#/requests";
  });

  /* Submit — full validation, then simulate the approval flow. */
  form.addEventListener("submit", (e) => {
    e.preventDefault();
    clearErrors(form);

    let firstInvalid = null;
    const fail = (input, msg) => { fieldError(input, msg); if (!firstInvalid) firstInvalid = input; };

    if (!typeEl.value) fail(typeEl, "Choose a leave type.");
    if (!fromEl.value) fail(fromEl, "Pick the start date.");
    if (!toEl.value) fail(toEl, "Pick the end date.");
    if (fromEl.value && toEl.value && toEl.value < fromEl.value) fail(toEl, "End date can't be before the start date.");
    if (fromEl.value && fromEl.value < todayISO) fail(fromEl, "Leave can't start in the past.");
    if (reasonEl.value.trim().length < REASON_MIN) {
      fail(reasonEl, "Please provide a reason of at least " + REASON_MIN + " characters.");
    }
    if (firstInvalid) { firstInvalid.focus(); return; }

    const days = currentDays();
    if (days === 0) {
      fail(fromEl, "Leave days must be greater than zero — the range has no working days (Mon–Fri).");
      fromEl.focus();
      return;
    }

    const now = new Date().toISOString();
    const details = {
      "Leave type": typeEl.value,
      "From": UI.formatDate(fromEl.value + "T12:00:00"),
      "To": UI.formatDate(toEl.value + "T12:00:00"),
      "Working days": String(days),
      "Reason": reasonEl.value.trim(),
      "Approver": user.manager
    };
    const attachLabel = attach.label();
    if (attachLabel) details["Attachment"] = attachLabel;

    const payload = {
      kind: "leave",
      title: typeEl.value + " · " + days + " working day" + (days === 1 ? "" : "s"),
      employee: user.name, employeeId: user.id, dept: user.dept,
      submitted: now, status: "pending",
      range: { from: fromEl.value + "T00:00:00", to: toEl.value + "T00:00:00" },
      form: null,
      details,
      timeline: [
        { time: now, title: "Submitted", state: "ok", desc: "Request created by " + user.name },
        { time: now, title: "Awaiting approval", state: "info",
          desc: "Assigned to " + user.manager + " — approval flow notified (simulated)" }
      ]
    };

    /* TODO(Dataverse): POST /api/data/v9.2/cr_leaverequests
       TODO(PowerAutomate): then trigger the leave-approval flow with
       this payload; the flow emails/Teams-notifies the approver. */
    let reqId;
    if (draft) {
      Store.updateRequest(draft.id, payload);
      reqId = draft.id;
    } else {
      reqId = Store.addRequest(Object.assign({ id: Store.nextRequestId() }, payload)).id;
    }
    UI.toast("Leave request " + reqId + " submitted — status: Pending Approval.");
    simulateFlowToast();
    location.hash = "#/requests";
  });
};

/* ------------------------------------------------------------
   Payroll Forms view — dynamic per-type forms
   ------------------------------------------------------------ */

window.Views.payroll = function (main) {
  const user = App.user;
  const isProcessor = user.role === "payroll" || user.role === "admin";

  const catalogHtml = DATA.payrollForms.map((f) =>
    '<article class="form-card">' +
      '<span class="form-card-icon">' + icon(f.icon) + "</span>" +
      '<h3 class="form-card-name">' + esc(f.name) + "</h3>" +
      '<p class="form-card-desc">' + esc(f.desc) + "</p>" +
      '<button type="button" class="btn btn-outline" data-form="' + esc(f.id) + '">Start form ' + icon("chev-right") + "</button>" +
    "</article>"
  ).join("");

  function queueSection() {
    if (!isProcessor) return "";
    const queue = Store.getAllRequests().filter((r) =>
      r.kind === "payroll" &&
      (r.status === "pending" || r.status === "in-review") &&
      r.employeeId !== user.id
    );
    const rows = queue.map((r) =>
      "<tr>" +
        '<td><span class="cell-person">' + UI.avatar(r.employee, "xs") +
          "<span>" + esc(r.employee) + '<span class="cell-sub">' + esc(r.dept) + "</span></span></span></td>" +
        '<td><button type="button" class="link-quiet" data-details="' + esc(r.id) + '">' + esc(r.title) + "</button>" +
          '<span class="cell-sub">' + esc(r.id) + "</span></td>" +
        '<td class="cell-date">' + UI.formatDate(r.submitted) + "</td>" +
        "<td>" + UI.badge(r.status) + "</td>" +
        '<td class="cell-actions">' +
          '<button type="button" class="btn btn-sm btn-primary" data-approve="' + esc(r.id) + '">Process</button>' +
          '<button type="button" class="btn btn-sm btn-outline-danger" data-reject="' + esc(r.id) + '">Reject</button>' +
        "</td>" +
      "</tr>"
    ).join("");

    return (
      '<section class="card" aria-label="Payroll processing queue" id="payroll-queue">' +
        '<div class="card-head"><h2 class="card-title">Processing queue</h2>' +
          '<span class="count-chip">' + queue.length + "</span></div>" +
        (queue.length
          ? UI.table(["Employee", "Form", "Submitted", "Status", "Actions"], rows)
          : UI.empty("check-circle", "Queue is clear", "No payroll forms are waiting to be processed.")) +
      "</section>"
    );
  }

  function render() {
    main.innerHTML =
      '<div class="page">' +
        UI.pageHeader("Payroll Forms",
          isProcessor
            ? "Submit a form for yourself, or process the incoming queue below."
            : "Submit payroll and compensation requests — they go straight to the payroll team.") +
        '<section aria-label="Available forms"><div class="form-grid-cards">' + catalogHtml + "</div></section>" +
        queueSection() +
      "</div>";

    main.querySelectorAll("[data-form]").forEach((btn) => {
      btn.addEventListener("click", () => openFormModal(btn.dataset.form));
    });
    bindDetailsButtons(main);
    main.querySelectorAll("[data-approve]").forEach((btn) => {
      btn.addEventListener("click", () => Req.decide(btn.dataset.approve, "approved", render));
    });
    main.querySelectorAll("[data-reject]").forEach((btn) => {
      btn.addEventListener("click", () => Req.decide(btn.dataset.reject, "rejected", render));
    });
  }

  /* ---- dynamic field rendering ---- */

  function renderField(f) {
    const idAttr = "pf-" + f.name;
    const reqMark = f.required ? "" : ' <span class="optional">(optional)</span>';
    if (f.type === "checkbox") {
      return (
        '<div class="field field-check">' +
          '<label class="check" for="' + idAttr + '">' +
            '<input type="checkbox" id="' + idAttr + '">' +
            "<span>" + esc(f.label) + "</span>" +
          "</label>" +
        "</div>"
      );
    }
    if (f.type === "file") {
      return attachmentFieldHtml(idAttr, f.label, f.hint);
    }
    let control;
    if (f.type === "select") {
      control = '<select id="' + idAttr + '" class="select">' +
        '<option value="">Select…</option>' +
        f.options.map((o) => "<option>" + esc(o) + "</option>").join("") +
        "</select>";
    } else if (f.type === "textarea") {
      control = '<textarea id="' + idAttr + '" class="textarea" rows="3"' +
        (f.placeholder ? ' placeholder="' + esc(f.placeholder) + '"' : "") + "></textarea>";
    } else {
      control = '<input id="' + idAttr + '" class="input" type="' + f.type + '"' +
        (f.placeholder ? ' placeholder="' + esc(f.placeholder) + '"' : "") +
        (f.min != null ? ' min="' + f.min + '"' : "") +
        (f.max != null ? ' max="' + f.max + '"' : "") +
        (f.step ? ' step="' + f.step + '"' : "") + ">";
    }
    return '<div class="field"><label for="' + idAttr + '">' + esc(f.label) + reqMark + "</label>" + control + "</div>";
  }

  /* ---- validation + value collection ---- */

  function collect(formEl, def, attachments) {
    clearErrors(formEl);
    let firstInvalid = null;
    const fail = (input, msg) => { fieldError(input, msg); if (!firstInvalid) firstInvalid = input; };
    const details = { "Form": def.name };
    const todayISO = toISODate(new Date());

    def.fields.forEach((f) => {
      if (f.type === "file") {
        const label = attachments[f.name] && attachments[f.name].label();
        if (label) details[f.label] = label;
        return;
      }
      const input = formEl.querySelector("#pf-" + f.name);
      if (f.type === "checkbox") {
        if (f.required && !input.checked) {
          fail(input, f.errorMsg || "This confirmation is required.");
        } else if (input.checked) {
          details[f.short || f.label] = "Confirmed";
        }
        return;
      }
      const value = input.value.trim();
      if (f.required && !value) { fail(input, "This field is required."); return; }
      if (!value) return;
      if (f.type === "number") {
        const n = Number(value);
        if (!isFinite(n)) { fail(input, "Enter a valid amount."); return; }
        if (f.min != null && n < f.min) { fail(input, "Amount must be at least " + f.min + "."); return; }
        if (f.max != null && n > f.max) { fail(input, "Amount can't exceed " + f.max + "."); return; }
        details[f.label] = f.label.includes("$") ? "$" + n.toFixed(2) : String(n);
        return;
      }
      if (f.type === "date") {
        if (f.noFuture && value > todayISO) { fail(input, "Date can't be in the future."); return; }
        details[f.label] = UI.formatDate(value + "T12:00:00");
        return;
      }
      if (f.type === "month") {
        details[f.label] = fmtMonth(value);
        return;
      }
      if (f.minLen && value.length < f.minLen) {
        fail(input, "Please provide at least " + f.minLen + " characters.");
        return;
      }
      details[f.label] = value;
    });

    return { details, firstInvalid };
  }

  /* ---- form modal ---- */

  function openFormModal(formId) {
    const def = DATA.payrollForms.find((f) => f.id === formId);
    if (!def) return;

    const modal = UI.openModal({
      title: def.name,
      body:
        '<p class="modal-lede">' + esc(def.desc) + "</p>" +
        '<form id="payroll-form" class="form" novalidate>' +
          def.fields.map(renderField).join("") +
        "</form>" +
        '<p class="preview-note">' + icon("info") +
          "<span>Submitting simulates a <strong>Power Automate approval flow</strong> to the payroll team — no real data is sent.</span></p>",
      footer:
        '<button type="button" class="btn btn-subtle" data-act="cancel">Cancel</button>' +
        '<button type="submit" form="payroll-form" class="btn btn-primary">' + icon("send") + " Submit</button>"
    });

    /* Wire up any file fields. */
    const attachments = {};
    def.fields.filter((f) => f.type === "file").forEach((f) => {
      attachments[f.name] = bindAttachment(modal.el, "pf-" + f.name);
    });

    modal.el.querySelector('[data-act="cancel"]').addEventListener("click", modal.close);
    modal.el.querySelector("#payroll-form").addEventListener("submit", (e) => {
      e.preventDefault();
      const { details, firstInvalid } = collect(e.target, def, attachments);
      if (firstInvalid) { firstInvalid.focus(); return; }

      /* Human-friendly title suffix. */
      let suffix = details["Amount ($)"] || details["Expected amount ($)"] || "";
      if (!suffix && details["Month"] && details["Year"]) suffix = details["Month"] + " " + details["Year"];
      if (!suffix && details["Tax year"]) suffix = details["Tax year"];

      const now = new Date().toISOString();
      const req = {
        id: Store.nextRequestId(),
        kind: "payroll",
        title: def.name + (suffix ? " · " + suffix : ""),
        employee: user.name, employeeId: user.id, dept: user.dept,
        submitted: now, status: "pending",
        details,
        timeline: [
          { time: now, title: "Submitted", state: "ok", desc: "Request created by " + user.name },
          { time: now, title: "Awaiting approval", state: "info",
            desc: "Assigned to the payroll team — approval flow notified (simulated)" }
        ]
      };

      /* TODO(Dataverse): row insert into the table mapped to def.id.
         TODO(PowerAutomate): trigger the payroll intake flow, which
         notifies the payroll team channel and starts an approval. */
      Store.addRequest(req);
      modal.close();
      UI.toast(def.name + " submitted — tracked as " + req.id + " (Pending Approval).");
      simulateFlowToast();
      render();
    });
  }

  render();
};

/* ------------------------------------------------------------
   My Requests view
   ------------------------------------------------------------ */

window.Views.requests = function (main) {
  const user = App.user;

  const state = { q: "", type: "all", status: "all", sort: "newest" };

  const STATUS_OPTIONS = [
    { value: "all",       label: "All statuses" },
    { value: "draft",     label: "Draft" },
    { value: "pending",   label: "Pending Approval" },
    { value: "in-review", label: "In review" },
    { value: "approved",  label: "Approved" },
    { value: "rejected",  label: "Rejected" },
    { value: "cancelled", label: "Cancelled" }
  ];

  function filtered() {
    const q = state.q.trim().toLowerCase();
    const list = Store.getMyRequests(user).filter((r) =>
      (state.type === "all" || r.kind === state.type) &&
      (state.status === "all" || r.status === state.status) &&
      (!q || r.title.toLowerCase().includes(q) || r.id.toLowerCase().includes(q))
    );
    list.sort((a, b) => state.sort === "oldest"
      ? new Date(a.submitted) - new Date(b.submitted)
      : new Date(b.submitted) - new Date(a.submitted));
    return list;
  }

  /* Who the request is (or was) with. Pending requests show the
     assigned approver; decided ones show who decided. */
  function approverOf(r) {
    if (r.approver) return r.approver;
    if (r.status === "pending" || r.status === "in-review") {
      return (r.details && r.details["Approver"]) || (r.kind === "payroll" ? "Payroll team" : "—");
    }
    return "—";
  }

  function rowsHtml(items) {
    return items.map((r) => {
      const cancellable = r.status === "pending" || r.status === "in-review";
      const isDraft = r.status === "draft";
      return "<tr>" +
        '<td><button type="button" class="link-quiet" data-details="' + esc(r.id) + '">' + esc(r.title) + "</button>" +
          '<span class="cell-sub">' + esc(r.id) + "</span></td>" +
        "<td>" + UI.kindTag(r.kind) + "</td>" +
        '<td class="cell-date">' + UI.formatDate(r.submitted) + "</td>" +
        "<td>" + UI.badge(r.status) + "</td>" +
        "<td>" + esc(approverOf(r)) + "</td>" +
        '<td class="cell-date">' + UI.timeAgo(r.decidedOn || r.submitted) + "</td>" +
        '<td class="cell-actions">' +
          '<button type="button" class="btn btn-sm btn-subtle" data-details="' + esc(r.id) + '">' + icon("eye") + " View</button>" +
          (isDraft && r.kind === "leave"
            ? '<button type="button" class="btn btn-sm btn-outline" data-edit-draft="' + esc(r.id) + '">Edit</button>'
            : "") +
          (isDraft
            ? '<button type="button" class="btn btn-sm btn-outline-danger" data-delete-draft="' + esc(r.id) + '">Delete</button>'
            : "") +
          (cancellable
            ? '<button type="button" class="btn btn-sm btn-outline-danger" data-cancel="' + esc(r.id) + '">Cancel</button>'
            : "") +
        "</td>" +
      "</tr>";
    }).join("");
  }

  function render() {
    main.innerHTML =
      '<div class="page">' +
        UI.pageHeader("My Requests",
          "Everything you've submitted, with live status and approval history.",
          '<a class="btn btn-primary" href="' + (can(user, "leave") ? "#/leave" : "#/payroll") + '">' +
            icon("plus") + " New request</a>") +
        '<section class="card">' +
          '<div class="docs-toolbar">' +
            '<div class="inline-search">' +
              '<label class="visually-hidden" for="req-search">Search requests</label>' +
              icon("search") +
              '<input id="req-search" type="search" placeholder="Search by title or ID…">' +
            "</div>" +
            '<div class="toolbar-controls">' +
              '<label class="visually-hidden" for="req-type">Filter by request type</label>' +
              '<select id="req-type" class="select select-sm">' +
                '<option value="all">All types</option>' +
                '<option value="leave">Leave</option>' +
                '<option value="payroll">Payroll</option>' +
              "</select>" +
              '<label class="visually-hidden" for="req-status">Filter by status</label>' +
              '<select id="req-status" class="select select-sm">' +
                STATUS_OPTIONS.map((o) => '<option value="' + o.value + '">' + o.label + "</option>").join("") +
              "</select>" +
              '<label class="visually-hidden" for="req-sort">Sort by date</label>' +
              '<select id="req-sort" class="select select-sm">' +
                '<option value="newest">Newest first</option>' +
                '<option value="oldest">Oldest first</option>' +
              "</select>" +
              '<span class="docs-count" id="req-count" aria-live="polite"></span>' +
            "</div>" +
          "</div>" +
          '<div id="req-list"></div>' +
        "</section>" +
      "</div>";

    document.getElementById("req-search").addEventListener("input", (e) => {
      state.q = e.target.value;
      refreshList();
    });
    document.getElementById("req-type").addEventListener("change", (e) => {
      state.type = e.target.value;
      refreshList();
    });
    document.getElementById("req-status").addEventListener("change", (e) => {
      state.status = e.target.value;
      refreshList();
    });
    document.getElementById("req-sort").addEventListener("change", (e) => {
      state.sort = e.target.value;
      refreshList();
    });

    refreshList();
  }

  /* Re-render only the list so the search input keeps focus. */
  function refreshList() {
    const items = filtered();
    const list = document.getElementById("req-list");
    const total = Store.getMyRequests(user).length;

    if (!total) {
      list.innerHTML = UI.empty("clipboard", "No requests",
        "You haven't submitted any requests yet.",
        can(user, "leave")
          ? '<a class="btn btn-primary" href="#/leave">' + icon("plus") + " Request leave</a>"
          : '<a class="btn btn-primary" href="#/payroll">' + icon("plus") + " Submit a payroll form</a>");
    } else if (!items.length) {
      list.innerHTML = UI.empty("search", "No matching requests",
        "Nothing matches your current search and filters.",
        '<button type="button" class="btn btn-subtle" data-clear-filters>Clear search &amp; filters</button>');
    } else {
      list.innerHTML = UI.table(
        ["Request", "Type", "Submitted", "Status", "Approver", "Updated", "Actions"],
        rowsHtml(items));
    }
    document.getElementById("req-count").textContent =
      items.length + (items.length === 1 ? " request" : " requests");

    const clear = list.querySelector("[data-clear-filters]");
    if (clear) {
      clear.addEventListener("click", () => {
        state.q = ""; state.type = "all"; state.status = "all"; state.sort = "newest";
        render();
      });
    }
    bindDetailsButtons(list);
    bindRowActions(list);
  }

  function bindRowActions(main) {

    /* Resume a leave draft in the form. */
    main.querySelectorAll("[data-edit-draft]").forEach((btn) => {
      btn.addEventListener("click", () => {
        _resumeDraftId = btn.dataset.editDraft;
        location.hash = "#/leave";
      });
    });

    /* Delete a draft outright. */
    main.querySelectorAll("[data-delete-draft]").forEach((btn) => {
      btn.addEventListener("click", async () => {
        const req = Store.getMyRequests(user).find((r) => r.id === btn.dataset.deleteDraft);
        const ok = await UI.confirm({
          title: "Delete draft",
          message: "Delete draft " + (req ? req.id + " — “" + req.title + "”" : "") + "? This can't be undone.",
          confirmLabel: "Delete",
          danger: true
        });
        if (ok) {
          Store.deleteRequest(btn.dataset.deleteDraft);
          UI.toast("Draft deleted.", "info");
          refreshList();
        }
      });
    });

    /* Cancel a pending request (adds a timeline entry). */
    main.querySelectorAll("[data-cancel]").forEach((btn) => {
      btn.addEventListener("click", async () => {
        const req = Store.getMyRequests(user).find((r) => r.id === btn.dataset.cancel);
        if (!req) return;
        const ok = await UI.confirm({
          title: "Cancel request",
          message: "Cancel " + req.id + " — “" + req.title + "”? This can't be undone.",
          confirmLabel: "Cancel request",
          danger: true
        });
        if (ok) {
          const now = new Date().toISOString();
          /* TODO(PowerAutomate): cancel the running approval instance. */
          Store.updateRequest(req.id, {
            status: "cancelled",
            decidedOn: now,
            timeline: Req.timelineFor(req).concat([{
              time: now, title: "Cancelled", state: "bad",
              desc: "Cancelled by " + user.name
            }])
          });
          UI.toast("Request cancelled.", "info");
          App.refreshNavBadge();
          refreshList();
        }
      });
    });
  }

  render();
};
