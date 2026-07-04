# Contoso Employee Portal — Frontend MVP

A **frontend-only** Employee Portal MVP inspired by the Microsoft Power Platform / Power Pages design language. Built with static **HTML, CSS and vanilla JavaScript** — no frameworks, no build step, no backend.

> Open `index.html` in any modern browser and it runs. All data is mocked; user actions persist to `localStorage` only.

## What it demonstrates

| Concept | How it's simulated |
|---|---|
| Azure AD / Entra ID login | Sign-in preview with a Microsoft account picker (5 demo identities) |
| Role-based access | Employee, Manager, HR, Payroll, Admin — navigation, folders, data and actions all change per role |
| Document sharing | Folder-based Document Center with role-scoped visibility, drag-and-drop upload, preview and delete |
| Leave requests | Validated form with auto-filled requester info, working-day calculator, drafts and attachments |
| Payroll forms | 5 dynamic form types (payslip, bank details, correction, tax document, expense query) |
| Dataverse write-back | `localStorage` store with seeded + custom records, status overrides and resets |
| Power Automate approvals | Approval timelines, Approve/Reject for authorized roles, simulated email toasts |
| Admin tooling | Permissions screen (roles → allowed folders) and an in-app Admin Guide / handoff checklist |

## Demo roles

Sign in with any of the five demo accounts, or switch roles live from the top bar (**DEMO** switcher):

- **Employee** — Sara Mitchell · self-service: leave, payroll forms, own documents and requests
- **Manager** — David Chen · team approvals and team activity
- **HR** — Amira Hassan · leave approvals, HR documents, HR & Admin dashboard
- **Payroll** — James Okafor · payroll queue and payroll documents
- **Admin** — Priya Sharma · everything, plus Permissions and the Admin Guide

## Project structure

```
index.html                 entry point
assets/css/styles.css      design system (Fluent-inspired), organized by section
assets/js/data.js          mock data + localStorage store (the future data-access layer)
assets/js/app.js           shell: login, hash router, sidebar, header, reusable UI components
assets/js/dashboard.js     dashboards, approvals, HR & Admin, Permissions, Admin Guide
assets/js/documents.js     Document Center (folders, upload, preview, permissions demo)
assets/js/forms.js         leave request, payroll forms, My Requests, approval timeline
```

## Future integration points

Every stubbed integration is marked with a searchable tag:

- `TODO(EntraID)` — MSAL.js sign-in and profile/manager lookup
- `TODO(Dataverse)` — table writes/reads via the Dataverse Web API
- `TODO(PowerAutomate)` — approval flows and email/Teams notifications
- `TODO(SharePoint)` — document libraries via Microsoft Graph
- `TODO(PowerPages)` — Web Roles and Table Permissions for real security

The in-app **Admin Guide** (sign in as Admin) walks through each of these plus a handoff-video checklist.

> ⚠ All role/permission checks in this MVP run client-side for demo purposes only. Production security must be enforced server-side via Entra ID, Power Pages Web Roles, Dataverse Table Permissions and SharePoint permissions.
