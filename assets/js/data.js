/* ============================================================
   data.js — Mock data layer + client-side storage (demo only)
   ============================================================
   Every record in this file is DEMO data so the portal can be
   opened directly from index.html with zero infrastructure.

   In the production build this file becomes the data-access
   layer and each block below is swapped for a real service:

   TODO(Dataverse):     DATA.requests, DATA.employees and
                        DATA.leaveBalances map to Dataverse tables
                        (e.g. cr_leaverequest, cr_payrollform) read
                        through the Dataverse Web API:
                        GET {org}.crm.dynamics.com/api/data/v9.2/cr_leaverequests
   TODO(SharePoint):    DATA.documents maps to SharePoint document
                        libraries queried via Microsoft Graph:
                        GET /sites/{site-id}/drives/{drive-id}/root/children
   TODO(PowerAutomate): Store.addRequest / Store.updateRequest are
                        replaced by HTTP-triggered approval flows.
   TODO(EntraID):       DATA.users + Store session handling are
                        replaced by MSAL.js accounts (see app.js).
   ============================================================ */

"use strict";

/* ---------- small date helpers so demo data always looks fresh ---------- */

function daysAgo(n, hour = 9, minute = 15) {
  const d = new Date();
  d.setDate(d.getDate() - n);
  d.setHours(hour, minute, 0, 0);
  return d.toISOString();
}

function daysFromNow(n) {
  const d = new Date();
  d.setDate(d.getDate() + n);
  d.setHours(0, 0, 0, 0);
  return d.toISOString();
}

function hoursAgo(n) {
  const d = new Date(Date.now() - n * 3600 * 1000);
  return d.toISOString();
}

/* ---------- master demo dataset ---------- */

const DATA = {

  /* Demo accounts — one per role. TODO(EntraID): replace with the
     signed-in MSAL account + app roles from the ID token claims. */
  users: [
    { id: "u-employee", name: "Sara Mitchell", role: "employee", title: "Marketing Specialist",  dept: "Marketing",       email: "sara.mitchell@contoso.com", manager: "David Chen" },
    { id: "u-manager",  name: "David Chen",    role: "manager",  title: "Marketing Manager",     dept: "Marketing",       email: "david.chen@contoso.com",    manager: "COO Office" },
    { id: "u-hr",       name: "Amira Hassan",  role: "hr",       title: "HR Business Partner",   dept: "Human Resources", email: "amira.hassan@contoso.com",  manager: "HR Director" },
    { id: "u-payroll",  name: "James Okafor",  role: "payroll",  title: "Payroll Administrator", dept: "Finance",         email: "james.okafor@contoso.com",  manager: "Finance Director" },
    { id: "u-admin",    name: "Priya Sharma",  role: "admin",    title: "Portal Administrator",  dept: "IT",              email: "priya.sharma@contoso.com",  manager: "CIO Office" }
  ],

  /* Company directory — TODO(Dataverse): systemuser / cr_employee table.
     `role` drives the admin Permissions screen. In production this is
     derived from Entra ID group membership, never stored client-side. */
  employees: [
    { id: "u-employee", name: "Sara Mitchell", title: "Marketing Specialist",  dept: "Marketing",       location: "Chicago",  email: "sara.mitchell@contoso.com", role: "employee" },
    { id: "u-manager",  name: "David Chen",    title: "Marketing Manager",     dept: "Marketing",       location: "Chicago",  email: "david.chen@contoso.com",    role: "manager" },
    { id: "u-hr",       name: "Amira Hassan",  title: "HR Business Partner",   dept: "Human Resources", location: "New York", email: "amira.hassan@contoso.com",  role: "hr" },
    { id: "u-payroll",  name: "James Okafor",  title: "Payroll Administrator", dept: "Finance",         location: "New York", email: "james.okafor@contoso.com",  role: "payroll" },
    { id: "u-admin",    name: "Priya Sharma",  title: "Portal Administrator",  dept: "IT",              location: "Remote",   email: "priya.sharma@contoso.com",  role: "admin" },
    { id: "e-tom",      name: "Tom Becker",    title: "Content Designer",      dept: "Marketing",       location: "Chicago",  email: "tom.becker@contoso.com",    role: "employee" },
    { id: "e-lena",     name: "Lena Fischer",  title: "SEO Analyst",           dept: "Marketing",       location: "Remote",   email: "lena.fischer@contoso.com",  role: "employee" },
    { id: "e-marcus",   name: "Marcus Reed",   title: "Financial Analyst",     dept: "Finance",         location: "New York", email: "marcus.reed@contoso.com",   role: "employee" },
    { id: "e-aisha",    name: "Aisha Bello",   title: "Recruiter",             dept: "Human Resources", location: "New York", email: "aisha.bello@contoso.com",   role: "hr" },
    { id: "e-daniel",   name: "Daniel Kim",    title: "Support Engineer",      dept: "IT",              location: "Remote",   email: "daniel.kim@contoso.com",    role: "employee" }
  ],

  /* Leave balances per demo user — TODO(Dataverse): cr_leavebalance. */
  leaveBalances: {
    "u-employee": { annual: { total: 25, used: 9 },  sick: { total: 10, used: 2 }, emergency: { total: 3, used: 1 } },
    "u-manager":  { annual: { total: 28, used: 12 }, sick: { total: 10, used: 0 }, emergency: { total: 3, used: 0 } },
    "u-hr":       { annual: { total: 25, used: 7 },  sick: { total: 10, used: 1 }, emergency: { total: 3, used: 2 } },
    "u-payroll":  { annual: { total: 25, used: 14 }, sick: { total: 10, used: 3 }, emergency: { total: 3, used: 0 } },
    "u-admin":    { annual: { total: 25, used: 5 },  sick: { total: 10, used: 0 }, emergency: { total: 3, used: 1 } }
  },

  /* Seeded requests (leave + payroll) across the org.
     Statuses: pending | in-review | approved | rejected | cancelled
     TODO(Dataverse): replace with a filtered Web API query. */
  requests: [
    {
      id: "REQ-1038", kind: "leave", title: "Annual leave · 5 working days",
      employee: "Sara Mitchell", employeeId: "u-employee", dept: "Marketing",
      submitted: daysAgo(2), status: "pending",
      range: { from: daysFromNow(17), to: daysFromNow(21) },
      details: { "Leave type": "Annual Leave", "Working days": "5", "Reason": "Family vacation booked earlier this year." }
    },
    {
      id: "REQ-1039", kind: "leave", title: "Sick leave · 1 working day",
      employee: "Tom Becker", employeeId: "e-tom", dept: "Marketing",
      submitted: daysAgo(1), status: "pending",
      range: { from: daysFromNow(1), to: daysFromNow(1) },
      details: { "Leave type": "Sick Leave", "Working days": "1", "Reason": "Dental surgery follow-up appointment." }
    },
    {
      id: "REQ-1041", kind: "payroll", title: "Payslip request · May 2026",
      employee: "Tom Becker", employeeId: "e-tom", dept: "Marketing",
      submitted: hoursAgo(3), status: "pending",
      details: { "Form": "Payslip Request", "Month": "May", "Year": "2026", "Reason": "Needed for apartment rental application." }
    },
    {
      id: "REQ-1040", kind: "leave", title: "Annual leave · 3 working days",
      employee: "Lena Fischer", employeeId: "e-lena", dept: "Marketing",
      submitted: daysAgo(6), status: "approved",
      approver: "David Chen", decidedOn: daysAgo(5),
      range: { from: daysAgo(1), to: daysFromNow(3) },
      details: { "Leave type": "Annual Leave", "Working days": "3", "Reason": "Long weekend trip." }
    },
    {
      id: "REQ-1036", kind: "payroll", title: "Bank details update",
      employee: "Sara Mitchell", employeeId: "u-employee", dept: "Marketing",
      submitted: daysAgo(6), status: "in-review",
      details: { "Form": "Bank Details Update", "Bank name": "First National Bank", "Account holder name": "Sara Mitchell", "Effective date": "Aug 1, 2026", "Confirmation": "Confirmed by employee" }
    },
    {
      id: "REQ-1035", kind: "payroll", title: "Payroll correction · $210.00",
      employee: "Marcus Reed", employeeId: "e-marcus", dept: "Finance",
      submitted: daysAgo(4), status: "pending",
      details: { "Form": "Payroll Correction Request", "Pay period": "June 2026", "Issue type": "Missing overtime", "Expected amount ($)": "$210.00", "Description": "Six overtime hours from the quarter-end close were not included in the June pay run." }
    },
    {
      id: "REQ-1034", kind: "leave", title: "Emergency leave · 1 working day",
      employee: "Aisha Bello", employeeId: "e-aisha", dept: "Human Resources",
      submitted: daysAgo(9), status: "rejected",
      approver: "Amira Hassan", decidedOn: daysAgo(7),
      note: "Team is at capacity that week — please pick another date.",
      range: { from: daysFromNow(7), to: daysFromNow(7) },
      details: { "Leave type": "Emergency Leave", "Working days": "1", "Reason": "Urgent family appointment." }
    },
    {
      id: "REQ-1033", kind: "leave", title: "Annual leave · 4 working days",
      employee: "Amira Hassan", employeeId: "u-hr", dept: "Human Resources",
      submitted: daysAgo(2), status: "pending",
      range: { from: daysFromNow(24), to: daysFromNow(29) },
      details: { "Leave type": "Annual Leave", "Working days": "4", "Reason": "Attending a family wedding abroad." }
    },
    {
      id: "REQ-1037", kind: "payroll", title: "Tax document request · 2025",
      employee: "James Okafor", employeeId: "u-payroll", dept: "Finance",
      submitted: daysAgo(3), status: "in-review",
      details: { "Form": "Tax Document Request", "Document type": "W-2 (Wage & Tax Statement)", "Tax year": "2025", "Reason": "Needed for mortgage refinancing." }
    },
    {
      id: "REQ-1032", kind: "payroll", title: "Expense query · $59.00",
      employee: "Priya Sharma", employeeId: "u-admin", dept: "IT",
      submitted: daysAgo(14), status: "approved",
      approver: "James Okafor", decidedOn: daysAgo(12),
      details: { "Form": "Expense / Reimbursement Query", "Category": "Software", "Amount ($)": "$59.00", "Description": "Annual password manager license." }
    },
    {
      id: "REQ-1031", kind: "leave", title: "Annual leave · 2 working days",
      employee: "Sara Mitchell", employeeId: "u-employee", dept: "Marketing",
      submitted: daysAgo(32), status: "approved",
      approver: "David Chen", decidedOn: daysAgo(30),
      range: { from: daysAgo(25), to: daysAgo(24) },
      details: { "Leave type": "Annual Leave", "Working days": "2", "Reason": "Moving apartments." }
    },
    {
      id: "REQ-1030", kind: "leave", title: "Annual leave · 5 working days",
      employee: "David Chen", employeeId: "u-manager", dept: "Marketing",
      submitted: daysAgo(22), status: "approved",
      approver: "Amira Hassan", decidedOn: daysAgo(20),
      range: { from: daysAgo(15), to: daysAgo(11) },
      details: { "Leave type": "Annual Leave", "Working days": "5", "Reason": "Summer break." }
    },
    {
      id: "REQ-1027", kind: "payroll", title: "Expense query · $182.50",
      employee: "Sara Mitchell", employeeId: "u-employee", dept: "Marketing",
      submitted: daysAgo(37), status: "approved",
      approver: "James Okafor", decidedOn: daysAgo(35),
      details: { "Form": "Expense / Reimbursement Query", "Category": "Travel", "Amount ($)": "$182.50", "Description": "Client visit — train tickets and taxi." }
    }
  ],

  /* ---- Document Center ------------------------------------------
     Folder-based document library.

     ⚠ SECURITY NOTE (demo only): the role lists below are evaluated
     in the browser purely so the demo can show different folders per
     role. This is NOT security. In production, enforcement MUST be
     server-side:
       TODO(PowerPages): map each folder to a Power Pages Web Role
                         (page + table permissions per role).
       TODO(Dataverse):  table permissions on the document-metadata
                         table, scoped to the user / business unit.
       TODO(SharePoint): library/folder permissions in SharePoint
                         itself (Graph driveItem permissions) — the
                         client must never be the gate.

     roles         = who can see the folder (read)
     write         = who can upload into it
     defaultAccess = access level stamped on new uploads
  */
  folders: [
    { id: "policies",     name: "Company Policies",        icon: "shield",    desc: "Official company-wide policies and guidelines.",                     roles: ["employee", "manager", "hr", "payroll", "admin"], write: ["hr", "admin"],            defaultAccess: "all" },
    { id: "hr-docs",      name: "HR Documents",            icon: "users",     desc: "Internal HR working documents and templates.",                       roles: ["hr", "admin"],                                   write: ["hr", "admin"],            defaultAccess: "hr" },
    { id: "payroll-docs", name: "Payroll Documents",       icon: "banknote",  desc: "Payroll calendars, forms and reference tables.",                     roles: ["payroll", "admin"],                              write: ["payroll", "admin"],       defaultAccess: "payroll" },
    { id: "leave",        name: "Leave & Absence",         icon: "calendar",  desc: "Leave policies, holiday calendars and absence forms.",               roles: ["employee", "manager", "hr", "admin"],            write: ["hr", "admin"],            defaultAccess: "all" },
    { id: "personal",     name: "Employee Personal Files", icon: "file",      desc: "Private per-employee documents — payslips, contracts, certificates.", roles: ["employee", "hr", "admin"],                       write: ["employee", "hr", "admin"], defaultAccess: "private" },
    { id: "manager-res",  name: "Manager Resources",       icon: "briefcase", desc: "Playbooks and templates for people managers.",                       roles: ["manager", "admin"],                              write: ["manager", "admin"],       defaultAccess: "manager" },
    { id: "team",         name: "Team Documents",          icon: "users",     desc: "Working documents shared within your team.",                         roles: ["manager", "admin"],                              write: ["manager", "admin"],       defaultAccess: "manager" },
    { id: "admin-shared", name: "Admin Shared Files",      icon: "lock",      desc: "Portal governance and platform administration files.",               roles: ["admin"],                                         write: ["admin"],                  defaultAccess: "admin" }
  ],

  /* Seeded documents. access: "all" | "hr" | "manager" | "payroll" |
     "admin" | "private" (private ⇒ ownerId required).
     TODO(SharePoint): becomes driveItem metadata from Graph. */
  documents: [
    /* Company Policies */
    { id: "doc-01", name: "Employee Handbook 2026",             ext: "pdf",  folderId: "policies",     uploadedBy: "HR Team",       size: "2.4 MB", modified: daysAgo(21),  access: "all" },
    { id: "doc-02", name: "Remote Work Policy v2",              ext: "pdf",  folderId: "policies",     uploadedBy: "HR Team",       size: "640 KB", modified: daysAgo(4),   access: "all" },
    { id: "doc-03", name: "Code of Conduct",                    ext: "pdf",  folderId: "policies",     uploadedBy: "Legal",         size: "890 KB", modified: daysAgo(88),  access: "all" },
    { id: "doc-04", name: "Travel & Expense Policy",            ext: "pdf",  folderId: "policies",     uploadedBy: "Finance",       size: "1.1 MB", modified: daysAgo(45),  access: "all" },
    { id: "doc-05", name: "Org Chart 2026",                     ext: "png",  folderId: "policies",     uploadedBy: "HR Team",       size: "1.8 MB", modified: daysAgo(12),  access: "all" },
    { id: "doc-06", name: "IT Acceptable Use Policy",           ext: "docx", folderId: "policies",     uploadedBy: "IT",            size: "96 KB",  modified: daysAgo(60),  access: "all" },
    /* HR Documents */
    { id: "doc-07", name: "Onboarding Checklist",               ext: "docx", folderId: "hr-docs",      uploadedBy: "Amira Hassan",  size: "112 KB", modified: daysAgo(11),  access: "hr" },
    { id: "doc-08", name: "Salary Bands 2026 (Confidential)",   ext: "xlsx", folderId: "hr-docs",      uploadedBy: "HR Director",   size: "204 KB", modified: daysAgo(19),  access: "hr" },
    { id: "doc-09", name: "Performance Review Guide",           ext: "pdf",  folderId: "hr-docs",      uploadedBy: "Amira Hassan",  size: "1.6 MB", modified: daysAgo(8),   access: "hr" },
    { id: "doc-10", name: "Interview Scorecard Template",       ext: "docx", folderId: "hr-docs",      uploadedBy: "Aisha Bello",   size: "72 KB",  modified: daysAgo(26),  access: "hr" },
    { id: "doc-11", name: "Disciplinary Process Flowchart",     ext: "png",  folderId: "hr-docs",      uploadedBy: "Amira Hassan",  size: "740 KB", modified: daysAgo(33),  access: "hr" },
    /* Payroll Documents */
    { id: "doc-12", name: "Payroll Calendar 2026",              ext: "pdf",  folderId: "payroll-docs", uploadedBy: "James Okafor",  size: "310 KB", modified: daysAgo(15),  access: "payroll" },
    { id: "doc-13", name: "Direct Deposit Change Form",         ext: "pdf",  folderId: "payroll-docs", uploadedBy: "James Okafor",  size: "96 KB",  modified: daysAgo(40),  access: "payroll" },
    { id: "doc-14", name: "Tax Year-End Summary 2025",          ext: "xlsx", folderId: "payroll-docs", uploadedBy: "Finance",       size: "540 KB", modified: daysAgo(150), access: "payroll" },
    { id: "doc-15", name: "Overtime Rate Table",                ext: "xlsx", folderId: "payroll-docs", uploadedBy: "James Okafor",  size: "88 KB",  modified: daysAgo(22),  access: "payroll" },
    /* Leave & Absence */
    { id: "doc-16", name: "Leave Policy 2026",                  ext: "pdf",  folderId: "leave",        uploadedBy: "HR Team",       size: "780 KB", modified: daysAgo(30),  access: "all" },
    { id: "doc-17", name: "Public Holidays 2026",               ext: "pdf",  folderId: "leave",        uploadedBy: "HR Team",       size: "120 KB", modified: daysAgo(95),  access: "all" },
    { id: "doc-18", name: "Parental Leave Guide",               ext: "pdf",  folderId: "leave",        uploadedBy: "HR Team",       size: "1.3 MB", modified: daysAgo(41),  access: "all" },
    { id: "doc-19", name: "Leave Request Form (offline)",       ext: "docx", folderId: "leave",        uploadedBy: "HR Team",       size: "38 KB",  modified: daysAgo(120), access: "all" },
    { id: "doc-20", name: "Absence Reporting Process",          ext: "docx", folderId: "leave",        uploadedBy: "HR Team",       size: "64 KB",  modified: daysAgo(52),  access: "all" },
    /* Employee Personal Files (private per owner) */
    { id: "doc-21", name: "Payslip — June 2026",                ext: "pdf",  folderId: "personal",     uploadedBy: "Payroll",       size: "142 KB", modified: daysAgo(2),   access: "private", ownerId: "u-employee" },
    { id: "doc-22", name: "Employment Certificate",             ext: "pdf",  folderId: "personal",     uploadedBy: "HR Team",       size: "88 KB",  modified: daysAgo(60),  access: "private", ownerId: "u-employee" },
    { id: "doc-23", name: "Payslip — June 2026",                ext: "pdf",  folderId: "personal",     uploadedBy: "Payroll",       size: "144 KB", modified: daysAgo(2),   access: "private", ownerId: "u-manager" },
    { id: "doc-24", name: "Payslip — June 2026",                ext: "pdf",  folderId: "personal",     uploadedBy: "Payroll",       size: "141 KB", modified: daysAgo(2),   access: "private", ownerId: "u-hr" },
    { id: "doc-25", name: "Payslip — June 2026",                ext: "pdf",  folderId: "personal",     uploadedBy: "Payroll",       size: "139 KB", modified: daysAgo(2),   access: "private", ownerId: "u-payroll" },
    { id: "doc-26", name: "Payslip — June 2026",                ext: "pdf",  folderId: "personal",     uploadedBy: "Payroll",       size: "140 KB", modified: daysAgo(2),   access: "private", ownerId: "u-admin" },
    { id: "doc-27", name: "Employment Contract (signed)",       ext: "pdf",  folderId: "personal",     uploadedBy: "HR Team",       size: "1.2 MB", modified: daysAgo(160), access: "private", ownerId: "e-tom" },
    { id: "doc-28", name: "Medical Certificate — March",        ext: "pdf",  folderId: "personal",     uploadedBy: "Lena Fischer",  size: "410 KB", modified: daysAgo(98),  access: "private", ownerId: "e-lena" },
    /* Manager Resources */
    { id: "doc-29", name: "Performance Conversation Playbook",  ext: "pdf",  folderId: "manager-res",  uploadedBy: "HR Team",       size: "2.1 MB", modified: daysAgo(18),  access: "manager" },
    { id: "doc-30", name: "Hiring Approval Matrix",             ext: "xlsx", folderId: "manager-res",  uploadedBy: "HR Director",   size: "76 KB",  modified: daysAgo(37),  access: "manager" },
    { id: "doc-31", name: "Team Budget Template",               ext: "xlsx", folderId: "manager-res",  uploadedBy: "Finance",       size: "132 KB", modified: daysAgo(29),  access: "manager" },
    { id: "doc-32", name: "1:1 Meeting Notes Template",         ext: "docx", folderId: "manager-res",  uploadedBy: "HR Team",       size: "44 KB",  modified: daysAgo(64),  access: "manager" },
    /* Team Documents */
    { id: "doc-33", name: "Marketing Team Charter",             ext: "docx", folderId: "team",         uploadedBy: "David Chen",    size: "156 KB", modified: daysAgo(48),  access: "manager" },
    { id: "doc-34", name: "Q3 Campaign Plan",                   ext: "pptx", folderId: "team",         uploadedBy: "David Chen",    size: "4.6 MB", modified: daysAgo(6),   access: "manager" },
    { id: "doc-35", name: "Team Vacation Planner",              ext: "xlsx", folderId: "team",         uploadedBy: "David Chen",    size: "92 KB",  modified: daysAgo(3),   access: "manager" },
    /* Admin Shared Files */
    { id: "doc-36", name: "Portal Governance Plan",             ext: "docx", folderId: "admin-shared", uploadedBy: "Priya Sharma",  size: "310 KB", modified: daysAgo(14),  access: "admin" },
    { id: "doc-37", name: "Data Retention Policy",              ext: "pdf",  folderId: "admin-shared", uploadedBy: "Legal",         size: "690 KB", modified: daysAgo(58),  access: "admin" },
    { id: "doc-38", name: "Power Platform Environment Map",     ext: "png",  folderId: "admin-shared", uploadedBy: "Priya Sharma",  size: "2.2 MB", modified: daysAgo(9),   access: "admin" },
    { id: "doc-39", name: "Entra ID App Registrations",         ext: "xlsx", folderId: "admin-shared", uploadedBy: "Priya Sharma",  size: "64 KB",  modified: daysAgo(5),   access: "admin" }
  ],

  /* Payroll form catalog. Each entry drives the dynamic form modal.
     Field types: text | number | date | month | select | textarea |
                  checkbox | file.
     Extra validation flags: minLen (textarea/text), min/max/step
     (number), noFuture (date), short (details key for long labels).
     TODO(Dataverse):     each form id maps to a Dataverse table
                          (cr_payslip_request, cr_bank_update, …).
     TODO(PowerAutomate): each form id maps to a dedicated approval
                          flow triggered on submit. */
  payrollForms: [
    {
      id: "payslip", name: "Payslip Request", icon: "receipt",
      desc: "Request an official payslip for a specific month.",
      fields: [
        { name: "month",  label: "Month", type: "select", required: true,
          options: ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"] },
        { name: "year",   label: "Year",  type: "select", required: true, options: ["2026", "2025", "2024"] },
        { name: "reason", label: "Reason", type: "textarea", required: false, placeholder: "Optional — e.g. rental application, visa paperwork" }
      ]
    },
    {
      id: "bank-details", name: "Bank Details Update", icon: "banknote",
      desc: "Change the bank account your salary is paid into.",
      fields: [
        { name: "bank",      label: "Bank name",           type: "text", required: true, placeholder: "e.g. First National Bank" },
        { name: "holder",    label: "Account holder name", type: "text", required: true },
        { name: "account",   label: "Account number",      type: "text", required: true },
        { name: "iban",      label: "Sort code / IBAN",    type: "text", required: true },
        { name: "effective", label: "Effective date",      type: "date", required: true },
        { name: "confirm",   type: "checkbox", required: true, short: "Confirmation",
          label: "I confirm I am authorized to change these bank details and the information above is correct.",
          errorMsg: "You must confirm the bank details before submitting this sensitive change." }
      ]
    },
    {
      id: "correction", name: "Payroll Correction Request", icon: "clipboard",
      desc: "Report an error in a previous pay run.",
      fields: [
        { name: "period",      label: "Pay period",           type: "month",  required: true },
        { name: "issue",       label: "Issue type",           type: "select", required: true,
          options: ["Missing overtime", "Incorrect deduction", "Wrong tax code", "Missing allowance", "Other"] },
        { name: "expected",    label: "Expected amount ($)",  type: "number", required: true, min: 0.01, step: "0.01" },
        { name: "description", label: "Description",          type: "textarea", required: true, minLen: 15,
          placeholder: "Describe what looks wrong and what you expected instead." },
        { name: "attachment",  label: "Attachment",           type: "file", required: false,
          hint: "Payslip excerpt or supporting evidence (optional)" }
      ]
    },
    {
      id: "tax-doc", name: "Tax Document Request", icon: "file",
      desc: "Request W-2s and other official tax documents.",
      fields: [
        { name: "doctype", label: "Document type", type: "select", required: true,
          options: ["W-2 (Wage & Tax Statement)", "1095-C (Health Coverage)", "Tax withholding summary", "Year-end statement"] },
        { name: "taxyear", label: "Tax year", type: "select", required: true, options: ["2025", "2024", "2023"] },
        { name: "reason",  label: "Reason", type: "textarea", required: false, placeholder: "Optional — e.g. mortgage application" }
      ]
    },
    {
      id: "expense", name: "Expense / Reimbursement Query", icon: "briefcase",
      desc: "Question a reimbursement or claim a missing expense.",
      fields: [
        { name: "date",        label: "Expense date", type: "date",   required: true, noFuture: true },
        { name: "amount",      label: "Amount ($)",   type: "number", required: true, min: 0.01, step: "0.01" },
        { name: "category",    label: "Category",     type: "select", required: true,
          options: ["Travel", "Meals", "Software", "Office supplies", "Other"] },
        { name: "description", label: "Description",  type: "textarea", required: true, minLen: 15,
          placeholder: "What was this expense for, and what needs checking?" },
        { name: "receipt",     label: "Receipt",      type: "file", required: false,
          hint: "Attach the receipt (optional)" }
      ]
    }
  ],

  /* Notifications — roles: ["all"] or a list of roles that see it. */
  notifications: [
    { id: "n-01", kind: "file",     text: "Your payslip for June 2026 is now available in Documents.",  time: daysAgo(2, 8, 5),  roles: ["all"] },
    { id: "n-02", kind: "clock",    text: "Reminder: submit expenses before the Jul 25 payroll cut-off.", time: hoursAgo(5),     roles: ["employee", "manager"] },
    { id: "n-03", kind: "check-circle", text: "Requests are waiting for your approval.",                time: hoursAgo(2),       roles: ["manager", "hr", "admin"] },
    { id: "n-04", kind: "info",     text: "Remote Work Policy v2 has been published.",                  time: daysAgo(4, 14, 30), roles: ["all"] },
    { id: "n-05", kind: "banknote", text: "Payroll cut-off moves to the 25th this month.",              time: daysAgo(1, 11, 0), roles: ["payroll", "admin"] },
    { id: "n-06", kind: "users",    text: "Performance review cycle opens on July 15.",                 time: daysAgo(3, 9, 45), roles: ["hr", "admin"] }
  ],

  /* Company announcements shown on the dashboard. */
  announcements: [
    { id: "a-01", tag: "Facilities", title: "Office closed Friday for Independence Day",       body: "All offices are closed on July 4 (observed July 3). Enjoy the long weekend!", date: daysAgo(3) },
    { id: "a-02", tag: "HR",         title: "Performance review cycle opens July 15",          body: "Self-assessments are due by July 31. Guides are available under Documents → HR.", date: daysAgo(3) },
    { id: "a-03", tag: "Finance",    title: "Payroll cut-off moved to the 25th",               body: "Submit expense claims and overtime before July 25 to be included in this month's run.", date: daysAgo(1) },
    { id: "a-04", tag: "HR",         title: "Updated Remote Work Policy now available",        body: "Version 2 clarifies hybrid schedules and equipment stipends. Please review it this week.", date: daysAgo(4) }
  ],

  /* Upcoming company holidays (fixed calendar). */
  holidays: [
    { name: "Independence Day (observed)", date: "2026-07-03" },
    { name: "Labor Day",                   date: "2026-09-07" },
    { name: "Thanksgiving",                date: "2026-11-26" },
    { name: "Day after Thanksgiving",      date: "2026-11-27" },
    { name: "Christmas Day",               date: "2026-12-25" }
  ]
};

/* ============================================================
   Pure helpers over the dataset
   ============================================================ */

/* ---------- Document Center helpers ----------
   ⚠ All of these run client-side for the DEMO ONLY. Real security
   must come from Power Pages Web Roles, Dataverse table permissions
   and/or SharePoint library permissions — see the note on
   DATA.folders above. */

function folderById(id) {
  return DATA.folders.find((f) => f.id === id) || null;
}

function employeeName(id) {
  const e = DATA.employees.find((x) => x.id === id);
  return e ? e.name : "Unknown";
}

/* Effective role for a directory employee — seeded role plus any
   local override made on the admin Permissions screen (demo only).
   TODO(EntraID): in production this is Entra ID group membership
   surfaced as Power Pages Web Roles; never editable client-side. */
function employeeRole(emp) {
  const overrides = Store.getRoleOverrides();
  return overrides[emp.id] || emp.role;
}

/* Folders the given role can open / cannot open. */
function visibleFolders(user) {
  return DATA.folders.filter((f) => f.roles.includes(user.role));
}
function restrictedFolders(user) {
  return DATA.folders.filter((f) => !f.roles.includes(user.role));
}
function writableFolders(user) {
  return DATA.folders.filter((f) => f.write.includes(user.role));
}

/* Seeded docs (minus locally "deleted" ones) + localStorage uploads.
   Uploads from an older demo-data shape (no folderId) are ignored. */
function allDocuments() {
  const removed = new Set(Store.getRemovedDocIds());
  const uploads = Store.getUploads().filter((d) => d.folderId && folderById(d.folderId));
  return uploads.concat(DATA.documents).filter((d) => !removed.has(d.id));
}

/* Can this user see this document?
   Folder visibility gates first, then the per-document access level.
   TODO(SharePoint): replaced by SharePoint's own permission model. */
function canSeeDoc(user, doc) {
  const folder = folderById(doc.folderId);
  if (!folder || !folder.roles.includes(user.role)) return false;
  if (user.role === "admin") return true;
  if (doc.access === "all") return true;
  if (doc.access === "private") return doc.ownerId === user.id || user.role === "hr";
  return doc.access === user.role;
}

/* Documents the given user is allowed to see (all folders). */
function visibleDocuments(user) {
  return allDocuments().filter((d) => canSeeDoc(user, d));
}

/* Delete rule: HR/Admin manage the library; everyone else may only
   delete what they own or uploaded themselves.
   TODO(Dataverse): becomes a Delete privilege on the metadata table. */
function canDeleteDoc(user, doc) {
  if (user.role === "hr" || user.role === "admin") return true;
  return doc.ownerId === user.id || doc.uploadedById === user.id;
}

/* Can this user approve/reject this request?
   manager → own department · hr → leave · payroll → payroll · admin → all.
   TODO(PowerAutomate): in production the approver assignment lives in
   the approval flow / Dataverse — this client-side rule is demo-only. */
function canDecideRequest(user, r) {
  if (r.status !== "pending" && r.status !== "in-review") return false;
  if (r.employeeId === user.id) return false; // never approve your own request
  if (user.role === "manager") return r.dept === user.dept;
  if (user.role === "hr")      return r.kind === "leave";
  if (user.role === "payroll") return r.kind === "payroll";
  if (user.role === "admin")   return true;
  return false;
}

/* Requests the given user can act on (approvals / processing queue).
   TODO(Dataverse): becomes a server-side filtered view per security role. */
function approvalsFor(user) {
  return Store.getAllRequests().filter((r) => canDecideRequest(user, r));
}

/* Employees whose approved leave covers today. */
function onLeaveToday() {
  const now = new Date();
  now.setHours(12, 0, 0, 0);
  return Store.getAllRequests().filter((r) => {
    if (r.kind !== "leave" || r.status !== "approved" || !r.range) return false;
    return new Date(r.range.from) <= now && now <= new Date(r.range.to);
  });
}

/* First company holiday on or after today (falls back to the last one). */
function nextHoliday() {
  const today = new Date();
  today.setHours(0, 0, 0, 0);
  return DATA.holidays.find((h) => new Date(h.date + "T23:59:59") >= today) ||
         DATA.holidays[DATA.holidays.length - 1];
}

/* ============================================================
   Store — localStorage persistence for the demo session
   ============================================================
   Seeded records above stay immutable; user actions are stored as
   deltas (new requests, status overrides, uploads) and merged at
   read time, so refreshing the page keeps your demo state.
   ============================================================ */

const Store = {

  KEYS: {
    session:   "epportal.session",
    requests:  "epportal.requests.custom",
    overrides: "epportal.requests.overrides",
    uploads:   "epportal.docs.uploads",
    removedDocs: "epportal.docs.removed",
    roleOverrides: "epportal.roles.overrides",
    readNotifs:"epportal.notifs.read",
    counter:   "epportal.requests.counter"
  },

  read(key, fallback) {
    try {
      const raw = localStorage.getItem(key);
      return raw ? JSON.parse(raw) : fallback;
    } catch {
      return fallback;
    }
  },

  write(key, value) {
    try {
      localStorage.setItem(key, JSON.stringify(value));
    } catch {
      /* storage full / blocked — demo keeps working in-memory */
    }
  },

  /* ---- session -------------------------------------------------
     TODO(EntraID): replace with MSAL — the "session" becomes the
     cached MSAL account and this whole block goes away. */
  getSession() {
    const id = this.read(this.KEYS.session, null);
    return DATA.users.find((u) => u.id === id) || null;
  },
  setSession(userId) {
    this.write(this.KEYS.session, userId);
  },
  clearSession() {
    localStorage.removeItem(this.KEYS.session);
  },

  /* ---- requests ------------------------------------------------ */
  nextRequestId() {
    const n = this.read(this.KEYS.counter, 1042);
    this.write(this.KEYS.counter, n + 1);
    return "REQ-" + n;
  },

  getCustomRequests() {
    return this.read(this.KEYS.requests, []);
  },

  /* TODO(PowerAutomate): POST the request payload to an
     HTTP-triggered flow that starts the approval process, then
     re-query Dataverse instead of writing to localStorage. */
  addRequest(req) {
    const list = this.getCustomRequests();
    list.unshift(req);
    this.write(this.KEYS.requests, list);
    return req;
  },

  /* Update a request (approve / reject / cancel). Seeded requests are
     patched via an overrides map; custom ones are edited in place.
     TODO(PowerAutomate): becomes a "Respond to approval" flow action. */
  updateRequest(id, patch) {
    const custom = this.getCustomRequests();
    const idx = custom.findIndex((r) => r.id === id);
    if (idx !== -1) {
      custom[idx] = Object.assign({}, custom[idx], patch);
      this.write(this.KEYS.requests, custom);
      return;
    }
    const overrides = this.read(this.KEYS.overrides, {});
    overrides[id] = Object.assign({}, overrides[id], patch);
    this.write(this.KEYS.overrides, overrides);
  },

  /* Hard-delete a request. Only used for drafts, which exist solely
     in the custom list — seeded records are never removed here. */
  deleteRequest(id) {
    this.write(this.KEYS.requests, this.getCustomRequests().filter((r) => r.id !== id));
  },

  /* Seeded + custom requests merged with any local status overrides,
     newest first. */
  getAllRequests() {
    const overrides = this.read(this.KEYS.overrides, {});
    const seeded = DATA.requests.map((r) =>
      overrides[r.id] ? Object.assign({}, r, overrides[r.id]) : r
    );
    return this.getCustomRequests().concat(seeded)
      .sort((a, b) => new Date(b.submitted) - new Date(a.submitted));
  },

  getMyRequests(user) {
    return this.getAllRequests().filter((r) => r.employeeId === user.id);
  },

  /* ---- document uploads (demo) ---------------------------------
     TODO(SharePoint): replace with a Graph upload session
     (PUT /drives/{id}/items/{parent}:/{filename}:/content). */
  getUploads() {
    return this.read(this.KEYS.uploads, []);
  },
  addUpload(doc) {
    const list = this.getUploads();
    list.unshift(doc);
    this.write(this.KEYS.uploads, list);
  },
  removeUpload(id) {
    this.write(this.KEYS.uploads, this.getUploads().filter((d) => d.id !== id));
  },

  /* Seeded documents can't be spliced out of DATA, so local deletes
     are recorded as an id blocklist merged out in allDocuments().
     "Reset demo data" restores everything.
     TODO(SharePoint): becomes DELETE /drives/{id}/items/{item-id}. */
  getRemovedDocIds() {
    return this.read(this.KEYS.removedDocs, []);
  },
  deleteDocument(id) {
    if (this.getUploads().some((d) => d.id === id)) {
      this.removeUpload(id);
      return;
    }
    const removed = this.getRemovedDocIds();
    if (!removed.includes(id)) {
      removed.push(id);
      this.write(this.KEYS.removedDocs, removed);
    }
  },

  /* ---- role overrides (admin Permissions screen, demo only) -----
     TODO(EntraID): becomes add/remove of Entra ID group membership
     via Graph; Power Pages Web Roles pick the change up from there. */
  getRoleOverrides() {
    return this.read(this.KEYS.roleOverrides, {});
  },
  setEmployeeRole(empId, role) {
    const overrides = this.getRoleOverrides();
    overrides[empId] = role;
    this.write(this.KEYS.roleOverrides, overrides);
  },

  /* ---- notifications ------------------------------------------- */
  getReadNotifIds() {
    return this.read(this.KEYS.readNotifs, []);
  },
  markNotifsRead(ids) {
    const set = new Set(this.getReadNotifIds().concat(ids));
    this.write(this.KEYS.readNotifs, Array.from(set));
  },

  /* ---- reset ---------------------------------------------------- */
  resetDemo() {
    Object.values(this.KEYS).forEach((k) => localStorage.removeItem(k));
  }
};
