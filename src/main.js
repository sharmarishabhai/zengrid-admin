import { renderQuoteDocument } from "./quote-template.js";
import * as XLSX from "xlsx";

function parseLeadImport(workbookData) {
  const workbook = XLSX.read(workbookData, { type: "array", cellText: true, cellDates: false });
  const sheet = workbook.Sheets[workbook.SheetNames[0]];
  const rows = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: "", raw: false });
  if (!rows.length) return [];

  const headers = rows[0].map((value) => String(value).trim().toLowerCase());
  const nameIndex = headers.findIndex((header) => /^(name|customer name|customer|lead name)$/.test(header));
  const phoneIndex = headers.findIndex((header) => /^(phone|phone number|mobile|mobile number|contact|contact number)$/.test(header));
  const fallbackNameIndex = nameIndex >= 0 ? nameIndex : 0;
  const fallbackPhoneIndex = phoneIndex >= 0 ? phoneIndex : 1;

  return rows.slice(1).map((row) => ({
    customerName: String(row[fallbackNameIndex] ?? "").trim(),
    phone: String(row[fallbackPhoneIndex] ?? "").trim(),
  })).filter((lead) => lead.customerName || lead.phone);
}

const API_BASE = import.meta.env.VITE_API_BASE_URL || "https://api.zengridsolar.com/api";
const apiUrl = (path) => `${API_BASE}/${String(path).replace(/^\/+/, "")}`;
const app = document.querySelector("#app");

const leadStatuses = ["New Lead", "Contacted", "Interested", "Follow Up", "Not Available", "Not Picking Call", "Rescheduled", "Not Interested", "Won", "Lost"];
const lrmLeadStatuses = ["New Lead", "Call Back", "Hot", "Average", "Cold", "Junk", "Won", "Follow Up", "Installed plant"];
const floors = ["G", "G+1", "G+2", "G+3", "G+4", "G+5"];
const configLabels = {
  "system-size": "System Size",
  "solar-panel": "Solar Panels",
  inverter: "Inverters",
  "structure-type": "Structure Types",
  wiring: "Wiring",
  "tax-subsidy": "GST and Subsidy",
};
const configPages = {
  "system-sizes": { label: "System Sizes", type: "system-size", fields: ["name", "sizeKw", "systemPrice", "status"] },
  "solar-panels": { label: "Solar Panels", type: "solar-panel", fields: ["name", "watt", "status"] },
  inverters: { label: "Inverters", type: "inverter", fields: ["name", "status"] },
  structures: { label: "Structure Types", type: "structure-type", fields: ["name", "status"] },
  wiring: { label: "Wiring", type: "wiring", fields: ["name", "status"] },
  "tax-subsidies": { label: "GST and Subsidy", type: "tax-subsidy", fields: ["gstPercent", "centralSubsidy", "upnedaSubsidy", "status"] },
};

const adminRoutes = {
  dashboard: "/dashboard",
  leads: "/leads",
  "lrm-management": "/lrm-management",
  "fresh-leads": "/fresh-leads",
  "lead-management": "/lead-management",
  plants: "/plants",
  maintenance: "/maintenance",
  team: "/team",
  "performance-sc": "/performance/sc",
  "performance-lrm": "/performance/lrm",
  configuration: "/configuration",
  records: "/records",
  performance: "/performance",
  report: "/reports",
};
const routeViews = Object.fromEntries(Object.entries(adminRoutes).map(([view, path]) => [path, view]));
const viewFromRoute = () => routeViews[window.location.pathname.replace(/\/+$/, "") || "/dashboard"] || "dashboard";

const state = {
  accessToken: localStorage.getItem("zg_admin_access") || "",
  refreshToken: localStorage.getItem("zg_admin_refresh") || "",
  user: JSON.parse(localStorage.getItem("zg_admin_user") || "null"),
  view: viewFromRoute(),
  summary: {},
  leads: [],
  users: [],
  scs: [],
  lrms: [],
  configs: [],
  quotes: [],
  payments: [],
  gst: [],
  meetings: [],
  followUps: [],
  performance: { sc: [], lrm: [] },
  reports: [],
  plants: [],
  maintenance: { plants: [], tasks: [] },
  freshLeadCount: 0,
  sidebarStatusCounts: {},
  lrmOwnerStatusCounts: {},
  lrmOwnerTotalCount: 0,
  configPage: "system-sizes",
  perfMode: "tiles",
  pages: { leads: 1, quote: 1, payment: 1, gst: 1 },
  leadFilters: { q: "", leadStatus: "", lrmStatus: "", source: "", assignedToUserId: "", assignedByUserId: "", meeting: "", meetingDateFrom: "", meetingDateTo: "", followUpDateFrom: "", followUpDateTo: "" },
  selectedLrmLeadIds: [],
  reportDateFilter: new Date().toISOString().slice(0, 10),
  performanceMonth: new Date().toISOString().slice(0, 7),
  performancePeriod: "month",
  loginChallenge: null,
  lrmLeadPage: 1,
  lrmLeadPageSize: 25,
  // LRM TL Lead Management starts with the complete lead set; assignment is
  // an optional filter, not an implicit restriction.
  lrmLeadFilter: { q: "", status: "", assignment: "", lrmId: "" },
};

const css = `
:root{--ink:#241a30;--muted:#6c6675;--line:#ddd8e6;--bg:#f4f2ee;--panel:#fff;--brand:#4c118f;--brand2:#2e0a57;--solar:#a8b79a;--green:#1c9a63;--purple:#7a59d1;--red:#d94b4b;--soft:#f1eafb;--shadow:0 18px 42px rgba(76,17,143,.10);font-family:Inter,Arial,sans-serif}
*{box-sizing:border-box}body{margin:0;background:linear-gradient(180deg,#f7f5f1 0%,#f1eef5 100%);color:var(--ink);font-family:inherit;font-size:14px}button,input,select,textarea{font:inherit}button{cursor:pointer}
.login{min-height:100vh;display:grid;place-items:center;padding:20px;background:linear-gradient(140deg,#4c118f 0%,#4c118f 52%,#a8b79a 52%,#a8b79a 100%)}
.loginbox{width:min(430px,100%);background:#fff;border:1px solid var(--line);border-radius:14px;padding:26px;box-shadow:0 26px 70px rgba(30,18,53,.24)}
.brand{display:flex;align-items:center;gap:12px;font-weight:900;letter-spacing:.1px}.mark{width:42px;height:42px;border-radius:10px;background:#0b0d14;box-shadow:0 10px 22px rgba(11,13,20,.18);position:relative}.mark:after{content:"";position:absolute;left:15px;top:9px;width:12px;height:23px;background:#f2c94c;clip-path:polygon(55% 0,0 53%,42% 53%,28% 100%,100% 40%,58% 40%)}
.shell{min-height:100vh;display:grid;grid-template-columns:258px minmax(0,1fr)}.side{background:linear-gradient(180deg,#4c118f 0%,#2e0a57 100%);color:#fff;padding:20px 16px;position:sticky;top:0;height:100vh;overflow:auto;box-shadow:18px 0 44px rgba(76,17,143,.12)}
.side .sub{font-size:11px;line-height:1.35;color:#d9e2d2;margin-top:4px;font-weight:700}.nav{display:grid;gap:7px;margin-top:28px}.nav button{border:1px solid transparent;background:transparent;color:#eee8f8;text-align:left;padding:11px 12px;border-radius:10px;font-weight:800}.nav button.active{background:rgba(255,255,255,.12);border-color:rgba(168,183,154,.30);color:#fff;box-shadow:inset 3px 0 0 var(--solar)}.nav button:hover{background:rgba(255,255,255,.10);color:#fff}
.main{padding:30px;overflow:auto;max-width:1480px;width:100%}.top{display:flex;align-items:flex-start;gap:14px;justify-content:space-between;margin-bottom:18px;padding-bottom:14px;border-bottom:1px solid rgba(76,17,143,.10)}.top h1{margin:0;font-size:28px;line-height:1.15;letter-spacing:0}.top p{margin:6px 0 0;color:var(--muted);font-size:13px;max-width:720px}
.btn.compact{min-height:30px;padding:6px 9px;font-size:11px;border-radius:7px;box-shadow:none}.btn.compact svg{width:13px;height:13px}.btn{border:1px solid var(--line);background:#fff;color:var(--ink);border-radius:10px;padding:9px 12px;font-weight:900;min-height:38px;display:inline-flex;align-items:center;justify-content:center;gap:6px;box-shadow:0 6px 14px rgba(76,17,143,.05)}.btn:hover{border-color:#cfc5df;transform:translateY(-1px)}.primary{background:var(--solar);border-color:#94a783;color:#261044}.blue{background:var(--brand);border-color:var(--brand);color:#fff}.green{background:var(--green);border-color:var(--green);color:#fff}.danger{background:#fff2f2;border-color:#f0c9c9;color:var(--red)}.icon-btn{width:38px;min-width:38px;padding:0}.icon-btn svg{width:16px;height:16px;display:block}.btn.icon-only{gap:0}
.stats{display:grid;grid-template-columns:repeat(6,minmax(0,1fr));gap:12px}.stat{position:relative;overflow:hidden;background:#fff;border:1px solid var(--line);border-radius:10px;padding:14px;box-shadow:0 10px 24px rgba(76,17,143,.06)}.stat:before{content:"";position:absolute;left:0;top:0;right:0;height:4px;background:var(--brand)}.stat:nth-child(2n):before{background:#8fa57f}.stat:nth-child(3n):before{background:var(--green)}.k{font-size:10px;color:var(--muted);text-transform:uppercase;font-weight:900}.v{font-size:24px;font-weight:950;margin-top:6px;letter-spacing:0;color:var(--brand)}
.grid{display:grid;gap:12px}.two{grid-template-columns:repeat(2,minmax(0,1fr))}.three{grid-template-columns:repeat(3,minmax(0,1fr))}.card{background:#fff;border:1px solid var(--line);border-radius:10px;padding:16px;box-shadow:0 10px 24px rgba(76,17,143,.06)}
.toolbar{display:flex;gap:10px;align-items:center;flex-wrap:wrap;margin:14px 0}.field{display:flex;flex-direction:column;gap:6px}.field label{font-size:11px;color:var(--muted);font-weight:900;text-transform:uppercase}.field input,.field select,.field textarea{border:1px solid var(--line);border-radius:10px;padding:11px;background:#fff;width:100%;outline:none}.field input:focus,.field select:focus,.field textarea:focus{border-color:var(--brand);box-shadow:0 0 0 3px rgba(76,17,143,.12)}.field textarea{min-height:82px;resize:vertical}
.lrm-lead-toolbar{gap:8px;padding:10px 12px;margin:10px 0 14px;background:#faf8fc;border:1px solid var(--line);border-radius:10px}.lrm-lead-toolbar>b{color:var(--brand);font-size:12px;margin-right:2px}.lrm-lead-toolbar .btn{min-height:32px;padding:6px 11px;font-size:12px;white-space:nowrap;box-shadow:none}.lrm-lead-toolbar .btn:hover{transform:none}.lrm-lead-toolbar select{min-height:32px;border:1px solid var(--line);border-radius:8px;background:#fff;color:var(--ink);padding:5px 9px;font-weight:800;font-size:12px;outline:none}.lrm-lead-toolbar select:focus{border-color:var(--brand);box-shadow:0 0 0 3px rgba(76,17,143,.12)}
table{width:100%;border-collapse:collapse}th,td{padding:12px;border-bottom:1px solid var(--line);text-align:left;vertical-align:top}th{font-size:10px;text-transform:uppercase;color:var(--muted);letter-spacing:.04em}.muted{color:var(--muted);font-size:12px}.pill{display:inline-flex;padding:5px 8px;border-radius:999px;font-size:11px;font-weight:900;line-height:1.1}.pblue{background:#f1eafb;color:var(--brand)}.pgreen{background:#e8f6ef;color:#16694a}.porange{background:#eef3ea;color:#58674e}.pred{background:#fff1f1;color:var(--red)}.ppurple{background:#f1eafb;color:var(--purple)}
.lead-board{display:grid;gap:10px}.lead-row{position:relative;display:grid;grid-template-columns:minmax(220px,1.3fr) minmax(160px,.85fr) minmax(150px,.8fr) minmax(140px,.7fr) minmax(250px,1fr);gap:14px;align-items:center;background:#fff;border:1px solid var(--line);border-radius:10px;padding:14px 16px 14px 18px;box-shadow:0 10px 24px rgba(76,17,143,.06)}.lead-row:before{content:"";position:absolute;left:0;top:0;bottom:0;width:5px;background:#a8b79a;border-radius:10px 0 0 10px}.lead-row:hover{border-color:#c9c0d8;box-shadow:0 16px 32px rgba(76,17,143,.09)}.lead-head{display:flex;gap:12px;align-items:center}.avatar{width:42px;height:42px;border-radius:10px;background:#4c118f;color:#d9e2d2;font-weight:950;display:grid;place-items:center;flex:0 0 42px}.lead-name{font-size:15px;font-weight:950}.lead-id{font-size:11px;color:var(--brand);font-weight:900;margin-top:3px}.meta-title{font-size:10px;color:var(--muted);text-transform:uppercase;font-weight:900;margin-bottom:4px}.meta-value{font-weight:800;line-height:1.35}.actions-row{display:flex;gap:7px;flex-wrap:wrap;justify-content:flex-end}.actions-row .btn.compact{min-height:30px;padding:6px 9px;font-size:11px;border-radius:7px;box-shadow:none}.btn.compact svg{width:13px;height:13px}.btn{min-height:34px;padding:7px 10px}.lead-filters{display:grid;grid-template-columns:repeat(4,minmax(0,1fr));gap:10px;margin:0 0 14px}.mini-stat{background:#fff;border:1px solid var(--line);border-radius:10px;padding:12px;box-shadow:0 8px 18px rgba(76,17,143,.04)}.mini-stat b{display:block;font-size:18px;margin-top:4px;color:var(--brand)}
.doc-board{display:grid;gap:12px}.doc-card{position:relative;overflow:hidden;background:#fff;border:1px solid var(--line);border-radius:12px;padding:14px;box-shadow:0 10px 24px rgba(76,17,143,.06)}.doc-card:before{content:"";position:absolute;left:0;top:0;bottom:0;width:5px;background:#a8b79a}.doc-card.latest{border-color:#a8b79a;box-shadow:inset 5px 0 0 #a8b79a,0 12px 26px rgba(76,17,143,.08)}.doc-head{display:flex;align-items:flex-start;justify-content:space-between;gap:12px}.doc-title{display:flex;gap:11px;align-items:flex-start;min-width:0}.doc-icon{width:40px;height:40px;border-radius:10px;background:#f1eafb;color:#4c118f;display:grid;place-items:center;font-weight:950;flex:0 0 40px}.doc-no{font-size:14px;font-weight:950;color:#241a30;overflow-wrap:anywhere}.doc-amount{font-size:22px;font-weight:950;color:#4c118f;margin-top:10px}.doc-grid{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:8px;margin-top:12px}.doc-field{background:#f7f5f1;border:1px solid var(--line);border-radius:9px;padding:9px;min-width:0}.doc-field label{display:block;font-size:10px;font-weight:900;text-transform:uppercase;color:var(--muted);margin-bottom:3px}.doc-field span{display:block;font-size:12px;font-weight:900;overflow-wrap:anywhere}.doc-actions{display:flex;gap:8px;justify-content:flex-end;margin-top:12px;padding-top:12px;border-top:1px solid var(--line)}
.modalback{position:fixed;inset:0;background:rgba(30,18,53,.68);display:grid;place-items:center;padding:16px;z-index:50}.modal{width:min(980px,100%);max-height:92vh;overflow:auto;background:#fff;border-radius:14px;padding:18px;box-shadow:0 26px 64px rgba(30,18,53,.18);border:1px solid rgba(168,183,154,.35)}.modalhead{display:flex;justify-content:space-between;gap:10px;align-items:center;margin-bottom:14px}.modalhead h2{margin:0;font-size:20px}.icon-close{width:34px;min-width:34px;height:34px;padding:0;border-radius:999px;background:#f7f5f1;border-color:#ded6ea;color:var(--brand)}.quote-paper{background:#fff;border:2px solid var(--brand);padding:18px;border-radius:14px}.quote-head{display:flex;justify-content:space-between;border-bottom:4px solid var(--solar);padding-bottom:12px;margin-bottom:12px}.quote-total{font-size:28px;font-weight:900;color:var(--green)}.empty{padding:28px;text-align:center;color:var(--muted);background:#faf9f5;border:1px dashed #a8b79a;border-radius:10px}
.bars{display:grid;gap:8px}.bar{height:28px;background:#f0eef7;border-radius:6px;overflow:hidden}.bar span{display:block;height:100%;background:linear-gradient(90deg,var(--brand),#8fa57f)}.subnav{display:flex;gap:8px;flex-wrap:wrap;margin:0 0 14px}.subnav button{border:1px solid var(--line);background:#fff;padding:10px 12px;border-radius:10px;font-weight:800}.subnav button.active{background:var(--brand);border-color:var(--brand);color:#fff}
.doc-preview-modal{width:min(1120px,calc(100vw - 24px));height:min(92vh,980px);padding:14px}.doc-preview-frame{width:100%;height:calc(92vh - 76px);border:1px solid var(--line);border-radius:10px;background:#fff}.doc-actions{display:flex;gap:7px;justify-content:flex-end;flex-wrap:wrap}.loading-overlay{position:fixed;inset:0;z-index:200;background:rgba(255,255,255,.62);backdrop-filter:blur(2px);display:grid;place-items:center}.loading-card{display:flex;align-items:center;gap:11px;background:#fff;border:1px solid var(--line);border-radius:12px;padding:14px 18px;box-shadow:0 18px 50px rgba(76,17,143,.2);color:#4c118f;font-weight:900}.loading-spinner{width:22px;height:22px;border:3px solid #e8def5;border-top-color:#4c118f;border-radius:50%;animation:zgspin .75s linear infinite}@keyframes zgspin{to{transform:rotate(360deg)}}@media(max-width:1180px){.lead-row{grid-template-columns:1fr 1fr}.actions-row{justify-content:flex-start}.stats{grid-template-columns:repeat(3,1fr)}}@media(max-width:900px){.shell{grid-template-columns:1fr}.side{height:auto;position:static}.main{padding:18px}.lead-filters{grid-template-columns:repeat(2,1fr)}.two,.three{grid-template-columns:1fr}}@media(max-width:600px){.stats,.lead-filters{grid-template-columns:1fr}.lead-row{grid-template-columns:1fr}.top{display:block}.main{padding:12px}}
`;
document.head.insertAdjacentHTML("beforeend", `<style>${css}</style>`);
document.head.insertAdjacentHTML("beforeend", `<style>.sidebar-status{margin:12px 4px 0;padding-top:8px;border-top:1px solid rgba(255,255,255,.16)}.sidebar-status-title{color:#d9e2d2;font-size:10px;font-weight:900;margin:0 0 5px}.sidebar-status-btn{display:flex!important;justify-content:space-between;align-items:center;width:100%;min-height:30px;padding:6px 8px!important;border:0!important;border-radius:7px!important;color:#f5f0fb!important;font-size:12px;font-weight:800!important;line-height:1.2}.sidebar-status-btn span{color:#d9e2d2;font-weight:900}.sidebar-status-btn.active,.sidebar-status-btn:hover{background:rgba(255,255,255,.13)!important;color:#fff!important}</style>`);
document.head.insertAdjacentHTML("beforeend", `<style>.masked-phone{display:inline-block;min-width:72px}.phone-reveal{border:0;background:transparent;color:var(--brand);cursor:pointer;padding:0 3px;margin-left:3px;font-size:13px;line-height:1}.phone-reveal:hover{transform:scale(1.12)}</style>`);
document.head.insertAdjacentHTML("beforeend", `<style>.nav>button[data-view]{display:flex;align-items:center;justify-content:space-between;gap:10px}.nav-count{display:inline-flex;align-items:center;justify-content:center;min-width:22px;height:20px;padding:0 6px;border-radius:999px;background:#a8b79a;color:#261044;font-size:11px;font-weight:950;line-height:1}.shell.sidebar-collapsed{grid-template-columns:76px minmax(0,1fr)}.side{transition:width .2s ease,padding .2s ease}.sidebar-toggle{width:34px;height:34px;padding:0!important;display:grid;place-items:center;margin-left:auto;border:1px solid rgba(255,255,255,.22)!important;background:rgba(255,255,255,.1)!important;color:#fff!important}.sidebar-collapsed .side{padding-left:12px;padding-right:12px}.sidebar-collapsed .side .brand>div:not(.mark),.sidebar-collapsed .side .nav button span:first-child,.sidebar-collapsed .side .sidebar-status,.sidebar-collapsed .side>#logout{display:none}.sidebar-collapsed .side .brand{justify-content:center}.sidebar-collapsed .side .sidebar-toggle{margin:0 auto}.lead-table-wrap{overflow:auto;border:1px solid var(--line);border-radius:12px;background:#fff}.lead-table{width:100%;min-width:1080px;border-collapse:separate;border-spacing:0;font-size:12px}.lead-table th{position:sticky;top:0;z-index:2;background:#f4f1f8;color:#4c118f;text-align:left;text-transform:uppercase;font-size:10px;letter-spacing:.04em;font-weight:950;padding:10px;border-bottom:2px solid #ded4e9;white-space:nowrap}.lead-table td{padding:9px 10px;border-bottom:1px solid #eee9f3;vertical-align:middle;color:#211a2d}.lead-table tbody tr{cursor:pointer}.lead-table tbody tr:hover td{background:#faf7ff}.lead-table tbody tr:last-child td{border-bottom:0}.lead-table .serial{width:42px;text-align:center;color:#756a82;font-weight:900}.lead-table .lead-cell{min-width:180px}.lead-table .lead-cell b{font-size:12px;color:#1d1430}.lead-table .lead-cell small,.lead-table small{display:block;color:#756a82;font-size:10px;margin-top:2px}.lead-table .phone-cell{white-space:nowrap}.lead-table .status-cell{white-space:nowrap}.lead-table .actions-cell{min-width:190px}.lead-table .actions-row{justify-content:flex-start;flex-wrap:nowrap}.lead-table .actions-row .btn{flex:0 0 auto}.lead-table .check-cell{width:34px}.lead-table input[type=checkbox]{width:16px;height:16px}.sidebar-collapsed .main{min-width:0}@media(max-width:900px){.shell.sidebar-collapsed{grid-template-columns:1fr}.sidebar-toggle{display:none}.side{position:relative}.lead-table-wrap{margin-inline:-2px}}</style>`);
document.head.insertAdjacentHTML("beforeend", `<style>.follow-up-overdue td{background:#fff5f5}.follow-up-overdue td:first-child{box-shadow:inset 3px 0 0 #d94b4b}.overdue-cell,.overdue-text{color:#c93642!important;font-weight:950}.overdue-cell small{color:#c93642!important;font-weight:950}.sidebar-collapsed .sidebar-toggle{border-radius:10px!important;box-shadow:0 8px 18px rgba(0,0,0,.18)!important}.sidebar-collapsed .side .nav{margin-top:28px}.sidebar-collapsed .side .nav button{justify-content:center;padding-left:8px;padding-right:8px}.sidebar-collapsed .side .nav button:before{content:"•";font-size:20px;line-height:1;color:#d9e2d2}.sidebar-collapsed .side .nav button.active:before{color:#a8b79a}.lead-table-wrap{max-height:calc(100vh - 330px)}.lead-table thead th{top:0}</style>`);
document.head.insertAdjacentHTML("beforeend", `<style>.mark{background:#fff url('/quote-assets/gst-logo.jpeg') center/cover no-repeat!important;overflow:hidden}.mark:after{display:none!important}</style>`);
document.head.insertAdjacentHTML("beforeend", `<style>.card .lead-filters{grid-template-columns:minmax(220px,2fr) repeat(4,minmax(125px,1fr));gap:8px;align-items:end;margin-bottom:0}.card .lead-filters .field{gap:3px}.card .lead-filters .field label{font-size:9px;letter-spacing:.04em}.card .lead-filters .field input,.card .lead-filters .field select{padding:8px 9px;border-radius:8px;font-size:12px}.lead-filter-card{padding:0;overflow:hidden}.lead-filter-card summary{display:flex;align-items:center;justify-content:space-between;gap:12px;padding:12px 14px;cursor:pointer;list-style:none;font-weight:900;color:var(--brand)}.lead-filter-card summary::-webkit-details-marker{display:none}.lead-filter-card summary:after{content:"▾";font-size:16px;transition:transform .2s ease}.lead-filter-card:not([open]) summary:after{transform:rotate(-90deg)}.lead-filter-card .lead-filter-body{padding:0 14px 12px}.lead-filter-card .lead-filters+.toolbar{margin-top:8px}.lead-board{max-height:calc(100vh - 300px);overflow-y:auto;padding:2px 7px 2px 2px;scrollbar-width:thin;scrollbar-color:#c9b8dc transparent}.lead-board::-webkit-scrollbar{width:8px}.lead-board::-webkit-scrollbar-thumb{background:#c9b8dc;border-radius:8px}@media(max-width:900px){.card .lead-filters{grid-template-columns:repeat(2,minmax(0,1fr))}.lead-board{max-height:calc(100vh - 390px)}}@media(max-width:600px){.card .lead-filters{grid-template-columns:1fr}.lead-board{max-height:none;overflow:visible}}</style>`);
document.head.insertAdjacentHTML("beforeend", `<style>.dashboard-hero{position:relative;overflow:hidden;background:linear-gradient(135deg,#4c118f 0%,#6f35b5 58%,#8fa57f 140%);color:#fff;border:0;box-shadow:0 18px 38px rgba(76,17,143,.22)}.dashboard-hero:after{content:"";position:absolute;width:220px;height:220px;right:-55px;top:-95px;border:28px solid rgba(255,255,255,.08);border-radius:50%}.dashboard-hero h2{margin:0 0 5px;font-size:22px;position:relative;z-index:1}.dashboard-hero p{margin:0;color:rgba(255,255,255,.78);position:relative;z-index:1}.dashboard-hero .btn{background:#fff;color:#4c118f;border:0;position:relative;z-index:1;transition:transform .2s ease,box-shadow .2s ease}.dashboard-hero .btn:hover{transform:translateY(-2px);box-shadow:0 8px 18px rgba(0,0,0,.18)}.dashboard-grid{align-items:start}.dashboard-card{transition:transform .2s ease,box-shadow .2s ease}.dashboard-card:hover{transform:translateY(-2px);box-shadow:0 16px 30px rgba(76,17,143,.11)}.dashboard-card h3{display:flex;align-items:center;justify-content:space-between}.dashboard-link{border:0;background:none;color:var(--brand);font-weight:900;cursor:pointer}.dashboard-link:hover{text-decoration:underline}.dashboard-status{display:grid;grid-template-columns:1fr 42px;gap:8px;align-items:center;padding:9px 0;border-bottom:1px solid #f0ebf6;cursor:pointer}.dashboard-status:last-child{border-bottom:0}.dashboard-status .bar{grid-column:1/-1}.dashboard-status:hover{color:var(--brand)}.dashboard-status:hover .bar span{filter:brightness(1.08)}.dashboard-recent{display:grid;gap:8px}.dashboard-recent-row{display:flex;align-items:center;justify-content:space-between;gap:10px;padding:10px 0;border-bottom:1px solid #f0ebf6}.dashboard-recent-row:last-child{border-bottom:0}.dashboard-actions{display:flex;gap:8px;flex-wrap:wrap;margin-top:14px}.dashboard-actions .btn{transition:transform .2s ease}.dashboard-actions .btn:hover{transform:translateY(-2px)}@media(max-width:600px){.dashboard-hero h2{font-size:19px}.dashboard-hero .grid.two{gap:16px}.dashboard-recent-row{align-items:flex-start;flex-direction:column}}</style>`);
document.head.insertAdjacentHTML("beforeend", `<style>.stats .stat{background:linear-gradient(145deg,#fff 0%,#fbf9ff 58%,#f1f6ed 100%);transition:transform .2s ease,box-shadow .2s ease}.stats .stat:hover{transform:translateY(-3px);box-shadow:0 16px 30px rgba(76,17,143,.13)}.stats .stat:after{content:"";position:absolute;right:-28px;bottom:-34px;width:92px;height:92px;border-radius:50%;background:linear-gradient(135deg,rgba(76,17,143,.08),rgba(168,183,154,.18));pointer-events:none}.dashboard-card,.dashboard-visual-grid .card{border-color:#e2dced;background:linear-gradient(145deg,#fff 0%,#fdfcff 72%,#f4f8f1 100%)}.dashboard-visual-grid .card h3,.dashboard-grid .card h3{color:#2d2140}.dashboard-donut{box-shadow:0 12px 25px rgba(76,17,143,.14)}.dashboard-bar span,.bar span{background-image:linear-gradient(90deg,#4c118f,#8b5bd4 55%,#8fa57f)}.dashboard-status b{color:#4c118f}.dashboard-recent-row:hover{background:linear-gradient(90deg,rgba(241,234,251,.5),rgba(238,243,234,.5));border-radius:8px;padding-left:8px;padding-right:8px}.dashboard-hero{background-image:linear-gradient(120deg,#351064 0%,#5e249b 42%,#23846d 125%)}@media(prefers-reduced-motion:reduce){.dashboard-visual,.dashboard-donut,.dashboard-bar span{animation:none!important}.dashboard-card,.stats .stat{transition:none!important}}</style>`);
document.head.insertAdjacentHTML("beforeend", `<style>.legacy-quote-form{border:0;background:#fff;padding:0}.quote-customer{background:#eef3ea;border:1.5px solid #a8b79a;border-radius:8px;padding:11px 14px;margin-bottom:18px;font-size:13px;color:#58674e}.quote-customer span{margin-left:14px}.legacy-quote-form .field input,.legacy-quote-form .field select,.legacy-quote-form .field textarea{border-color:#d8d2df;background:#fff;padding:10px 11px;border-radius:8px}.legacy-quote-form .field label{font-size:10px;letter-spacing:.04em}.legacy-quote-form .field textarea{min-height:58px}</style>`);

const rupee = (n) => `Rs ${Number(n || 0).toLocaleString("en-IN")}`;
let pendingRequests = 0;
let loadSequence = 0;
function setLoading(active) {
  pendingRequests += active ? 1 : -1;
  pendingRequests = Math.max(0, pendingRequests);
  let overlay = document.querySelector("#loadingOverlay");
  if (pendingRequests > 0 && !overlay) { overlay = document.createElement("div"); overlay.id = "loadingOverlay"; overlay.className = "loading-overlay"; overlay.innerHTML = `<div class="loading-card"><span class="loading-spinner"></span><span>Loading…</span></div>`; document.body.append(overlay); }
  if (pendingRequests === 0) overlay?.remove();
}
const esc = (v) => String(v ?? "").replace(/[&<>"']/g, (m) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[m]));
const active = (type) => state.configs.filter((x) => x.type === type && x.status === "active");
const badge = (s) => s === "Won" || s === "done" || s === "active" ? "pgreen" : s === "Lost" || s === "Not Interested" ? "pred" : s === "Interested" ? "ppurple" : s === "Follow Up" || s === "Rescheduled" ? "porange" : "pblue";
const quoteTaxDefaults = () => active("tax-subsidy")[0] || { gstPercent: 8.9, centralSubsidy: 78000, upnedaSubsidy: 30000 };
const isAdmin = () => state.user?.userType === "admin";
const isLrm = () => state.user?.userType === "lrm" || state.user?.userType === "lrm_tl";
const canManageCommercialDocs = () => isAdmin() || state.user?.userType === "sc" || state.user?.userType === "lrm_tl";
const leadKey = (leadId) => String(leadId?._id || leadId || "");
const pageSize = { leads: 25, quote: 10, payment: 10, gst: 10 };
const clampPage = (page, total, size) => Math.min(Math.max(1, page), Math.max(1, Math.ceil(total / size)));
const pageRows = (rows, name) => {
  const size = pageSize[name] || 25;
  const page = clampPage(state.pages[name] || 1, rows.length, size);
  state.pages[name] = page;
  return rows.slice((page - 1) * size, page * size);
};
const pager = (name, total) => {
  const size = pageSize[name] || 25;
  const page = clampPage(state.pages[name] || 1, total, size);
  const pages = Math.max(1, Math.ceil(total / size));
  const start = total ? (page - 1) * size + 1 : 0;
  const end = Math.min(total, page * size);
  return `<div class="toolbar" style="justify-content:space-between"><span class="muted">${start}-${end} of ${total}</span><div class="toolbar" style="margin:0"><button class="btn compact" data-page="${name}:${page - 1}" ${page <= 1 ? "disabled" : ""}>Previous</button><span class="muted">Page ${page} / ${pages}</span><button class="btn compact" data-page="${name}:${page + 1}" ${page >= pages ? "disabled" : ""}>Next</button></div></div>`;
};
const cleanPhone = (v) => String(v || "").replace(/\D/g, "").slice(-10);
const maskPhone = (v) => {
  const phone = String(v || "");
  if (!phone) return "-";
  const digits = phone.replace(/\D/g, "");
  if (digits.length < 4) return "••••";
  return `${phone.slice(0, Math.min(2, phone.length))}${"•".repeat(Math.max(4, phone.length - 4))}${phone.slice(-2)}`;
};
const customerPhone = (v) => {
  const phone = String(v || "");
  if (!phone) return esc("-");
  return `<span class="masked-phone" data-phone="${esc(phone)}" data-masked="${esc(maskPhone(phone))}">${esc(maskPhone(phone))}</span><button type="button" class="phone-reveal" data-reveal-phone title="View phone number" aria-label="View phone number">👁</button>`;
};
const docContactActions = (type, row) => {
  const label = type === "quote" ? "Quotation" : type === "payment" ? "Payment Receipt" : "GST Invoice";
  const subject = encodeURIComponent(`${label} - ${row.quoteNo || row.paymentNo || row.invoiceNo || ""}`);
  const body = encodeURIComponent(`Hello ${row.leadName || row.customerName || ""}, please find your ${label.toLowerCase()}.`);
  const email = row.email ? `<button class="btn compact" data-email="${esc(row.email)}" data-subject="${subject}" data-body="${body}">Email</button>` : "";
  const whatsapp = row.whatsappNumber ? `<button class="btn compact green" data-send-wa="${cleanPhone(row.whatsappNumber || row.phone)}" data-wa-msg="${body}">WhatsApp</button>` : "";
  return `<div class="doc-actions"><button class="btn compact blue" data-doc="${type}:${row._id}">${icon("view")} View</button>${email}${whatsapp}</div>`;
};
const icon = (name) => ({
  edit: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M12 20h9"/><path d="M16.5 3.5a2.1 2.1 0 0 1 3 3L7 19l-4 1 1-4 12.5-12.5z"/></svg>',
  assign: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M15 3h6v6"/><path d="m10 14 11-11"/><path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V7a2 2 0 0 1 2-2h4"/></svg>',
  history: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M3 12a9 9 0 1 0 9-9"/><path d="M3 3v6h6"/><path d="M12 7v5l3 3"/></svg>',
  quote: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M3 7h18"/><path d="M6 7v14h12V7"/><path d="M9 11h6"/><path d="M9 15h6"/></svg>',
  payment: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><rect x="3" y="5" width="18" height="14" rx="2"/><path d="M3 10h18"/><path d="M7 15h4"/></svg>',
  gst: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M7 3h10l4 4v14H3V3z"/><path d="M14 3v5h5"/><path d="M8 13h8"/><path d="M8 17h8"/></svg>',
  add: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M12 5v14"/><path d="M5 12h14"/></svg>',
  close: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.5" stroke-linecap="round"><path d="M6 6l12 12"/><path d="M18 6 6 18"/></svg>',
  view: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M2 12s3.5-7 10-7 10 7 10 7-3.5 7-10 7-10-7-10-7z"/><circle cx="12" cy="12" r="3"/></svg>',
})[name] || "";

function fetchWithTimeout(url, options = {}, timeoutMs = 20000) {
  const controller = new AbortController();
  const timer = setTimeout(() => controller.abort(), timeoutMs);
  return fetch(url, { ...options, signal: controller.signal })
    .catch((error) => { if (error.name === "AbortError") throw new Error("Request timed out. Please try again."); throw error; })
    .finally(() => clearTimeout(timer));
}

async function api(path, options = {}) {
  setLoading(true);
  const headers = new Headers(options.headers || {});
  headers.set("Content-Type", "application/json");
  if (state.accessToken) headers.set("Authorization", `Bearer ${state.accessToken}`);
  try {
    let res = await fetchWithTimeout(apiUrl(path), { ...options, headers });
    if (res.status === 401 && state.refreshToken && path !== "/auth/refresh") {
      const refreshRes = await fetchWithTimeout(apiUrl("/auth/refresh"), { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ refreshToken: state.refreshToken }) });
      const refreshData = await refreshRes.json().catch(() => ({}));
      if (refreshRes.ok && refreshData.accessToken) {
        state.accessToken = refreshData.accessToken;
        localStorage.setItem("zg_admin_access", state.accessToken);
        headers.set("Authorization", `Bearer ${state.accessToken}`);
        res = await fetchWithTimeout(apiUrl(path), { ...options, headers });
      } else {
        localStorage.removeItem("zg_admin_access"); localStorage.removeItem("zg_admin_refresh"); localStorage.removeItem("zg_admin_user");
        Object.assign(state, { accessToken: "", refreshToken: "", user: null });
        document.querySelectorAll(".modalback").forEach((node) => node.remove());
        renderLogin();
        throw new Error("Session expired. Please log in again.");
      }
    }
    const data = await res.json().catch(() => ({}));
    if ((res.status === 401 || res.status === 403) && /session|token|authorized/i.test(data.message || "")) {
      localStorage.removeItem("zg_admin_access"); localStorage.removeItem("zg_admin_refresh"); localStorage.removeItem("zg_admin_user");
      Object.assign(state, { accessToken: "", refreshToken: "", user: null });
      document.querySelectorAll(".modalback").forEach((node) => node.remove());
      renderLogin();
      throw new Error(data.message || "Session expired. Please log in again.");
    }
    if (!res.ok) throw new Error(data.message || "Request failed");
    return data;
  } finally {
    setLoading(false);
  }
}

async function loadSidebarStatusCounts() {
  const adminLrmWorkspace = isAdmin() && state.view === "lrm-management";
  if (!['lrm', 'lrm_tl'].includes(state.user?.userType) && !adminLrmWorkspace) return {};
  const endpoint = adminLrmWorkspace ? "/admin/pages/lrm-management" : "/admin/pages/leads";
  const scope = state.user?.userType === "lrm_tl" ? "&teamScoped=true" : "";
  const [totalResult, unmarkedResult, ...results] = await Promise.all([
    api(`${endpoint}?limit=1&page=1${scope}`).catch(() => ({ pagination: { total: 0 } })),
    api(`${endpoint}?unmarked=true&limit=1&page=1${scope}`).catch(() => ({ pagination: { total: 0 } })),
    ...lrmLeadStatuses.map((status) =>
      api(`${endpoint}?lrmStatus=${encodeURIComponent(status)}${state.user?.userType === "lrm_tl" ? "&teamScoped=true" : ""}&limit=1&page=1`)
      .catch(() => ({ pagination: { total: 0 } }))
  )]);
  return Object.fromEntries([["__total", Number(totalResult?.pagination?.total || 0)], ["__unmarked", Number(unmarkedResult?.pagination?.total || 0)], ...lrmLeadStatuses.map((status, index) => [
    status,
    Number(results[index]?.pagination?.total || 0),
  ])]);
}

function toast(message) {
  let el = document.querySelector(".toast");
  if (!el) {
    el = document.createElement("div");
    el.className = "toast";
    Object.assign(el.style, { position: "fixed", right: "18px", bottom: "18px", background: "#10243D", color: "#fff", padding: "12px 14px", borderRadius: "8px", zIndex: 80 });
    document.body.append(el);
  }
  el.textContent = message;
  clearTimeout(el.t);
  el.t = setTimeout(() => el.remove(), 2600);
}

async function loadData() {
  if (!state.accessToken) return renderLogin();
  const requestId = ++loadSequence;
  try {
    // The user profile is persisted after login. Reuse it during navigation
    // so every page does not pay for an extra auth round trip. The API wrapper
    // still refreshes expired access tokens when the page request is made.
    if (!state.user) {
      const me = await api("/auth/me");
      state.user = me.user;
    }
    if (state.view === "dashboard") return loadDashboardPageData(requestId);
    if (["leads", "fresh-leads", "lead-management", "lrm-management"].includes(state.view)) {
      return loadLeadPageData(requestId);
    }
    if (["performance", "performance-sc", "performance-lrm", "report", "records", "configuration", "team", "plants", "maintenance"].includes(state.view)) {
      return loadSinglePageData(requestId);
    }
    const isFullLrmLeadManagement = (state.user?.userType === "lrm_tl" && state.view === "lead-management") || (isAdmin() && state.view === "lrm-management");
    const leadFilter = state.view === "fresh-leads" ? {} : state.user?.userType === "lrm_tl" && !isFullLrmLeadManagement ? (state.lrmLeadFilter || { assignment: "unassigned" }) : {};
    const fullPersonalLrm = state.user?.userType === "lrm";
    const leadParams = new URLSearchParams({ limit: isFullLrmLeadManagement || fullPersonalLrm ? "5000" : String(state.lrmLeadPageSize || 25), page: "1" });
    if (isAdmin()) leadParams.set("limit", "5000");
    if (leadFilter.assignment) leadParams.set("assignment", leadFilter.assignment);
    if (leadFilter.status) leadParams.set("lrmStatus", leadFilter.status);
    if (leadFilter.lrmId) leadParams.set("lrmAssignedToUserId", leadFilter.lrmId);
    if (leadFilter.q) leadParams.set("q", leadFilter.q);
    if (isAdmin()) {
      const f = state.leadFilters || {};
      if (f.q) leadParams.set("q", f.q);
      if (f.leadStatus) leadParams.set("status", f.leadStatus);
      if (f.source) leadParams.set("source", f.source);
      if (f.lrmStatus) leadParams.set("lrmStatus", f.lrmStatus);
      if (f.assignedToUserId) leadParams.set("assignedToUserId", f.assignedToUserId);
      if (f.assignedByUserId) leadParams.set("assignedByUserId", f.assignedByUserId);
      if (f.meeting) leadParams.set("meeting", f.meeting);
      if (f.meetingDateFrom) leadParams.set("meetingDateFrom", f.meetingDateFrom);
      if (f.meetingDateTo) leadParams.set("meetingDateTo", f.meetingDateTo);
      if (f.followUpDateFrom) leadParams.set("followUpDateFrom", f.followUpDateFrom);
      if (f.followUpDateTo) leadParams.set("followUpDateTo", f.followUpDateTo);
    }
    if (state.view === "fresh-leads") { leadParams.set("fresh", "true"); leadParams.set("limit", "5000"); }
    const leadEndpoint = `${state.view === "fresh-leads" ? "/admin/pages/fresh-leads" : "/admin/pages/leads"}?${leadParams.toString()}`;
    const canLoadLrmResources = isAdmin() || isLrm();
    const canLoadFreshCount = isAdmin() || ["lrm", "lrm_tl"].includes(state.user?.userType);
    const freshLeadCountRequest = canLoadFreshCount
      ? api(`${isAdmin() ? "/leads" : "/leads/mine"}?fresh=true&limit=1&page=1`)
      : Promise.resolve({ pagination: { total: 0 } });
    const sidebarStatusCountRequest = state.user?.userType === "lrm_tl"
      ? Promise.all(lrmLeadStatuses.map((status) => api(`/leads/mine?lrmStatus=${encodeURIComponent(status)}&limit=1&page=1`).catch(() => ({ pagination: { total: 0 } }))))
      : Promise.resolve([]);
    const baseCalls = [
      api("/activities/summary"), api(leadEndpoint), canLoadLrmResources ? api("/users/scs") : Promise.resolve({ users: [] }), api("/config"),
    ];
    if (canManageCommercialDocs()) baseCalls.push(api("/activities/quotes?limit=500"), api("/activities/payments?limit=500"), api("/activities/gst?limit=500"));
    baseCalls.push(
      api("/activities/meetings"),
      api("/followups"),
      canLoadLrmResources ? api(`/activities/performance/${isAdmin() ? "admin" : state.user?.userType === "lrm_tl" ? "team" : "me"}?${state.performancePeriod === "all" ? "period=all" : `month=${encodeURIComponent(state.performanceMonth || new Date().toISOString().slice(0, 7))}`}`) : Promise.resolve({ sc: [], lrm: [] }),
      canLoadLrmResources ? api(`/activities/daily-reports?reportDate=${encodeURIComponent(state.reportDateFilter || new Date().toISOString().slice(0, 10))}`) : Promise.resolve({ reports: [] })
    );
    // Plant locations are only available to admins and SCs. Do not let the
    // forbidden LRM request reject Promise.all and blank the whole account.
    if (isAdmin() || state.user?.userType === "sc") baseCalls.push(api("/plants"));
    if (isAdmin()) baseCalls.push(api("/maintenance/plants"), api("/maintenance/tasks"));
    if (isAdmin()) baseCalls.splice(2, 0, api("/users"), api("/users/lrms"));
    else if (state.user?.userType === "lrm_tl") baseCalls.push(api("/users/lrms"));
    const settled = await Promise.allSettled(baseCalls);
    const freshLeadCountResult = await freshLeadCountRequest.catch(() => ({ pagination: { total: 0 } }));
    const sidebarStatusResults = await sidebarStatusCountRequest;
    if (!state.accessToken || !state.user) return renderLogin();
    const failed = settled.filter((result) => result.status === "rejected");
    const data = settled.map((result) => result.status === "fulfilled" ? result.value : {});
    if (failed.length) toast(`${failed.length} dashboard service${failed.length > 1 ? "s" : ""} unavailable; other data loaded`);
    if (requestId !== loadSequence) return;
    const offset = isAdmin() ? 2 : 0;
    const responseLeads = data[1].leads || [];
    // Fresh rows are already role-scoped by the backend. Do not filter the
    // paginated response again on the client or counts and rows can diverge.
    const visibleLeads = responseLeads;
    Object.assign(state, {
      summary: data[0].summary || {},
      leads: visibleLeads,
      lrmLeadPagination: data[1].pagination || {},
      users: isAdmin() ? data[2].users || [] : [],
      lrms: isAdmin() ? data[3].users || [] : state.user?.userType === "lrm_tl" ? (data.find((x) => Array.isArray(x.users) && x.users.some((u) => u.userType === "lrm"))?.users || []) : [],
      scs: data[2 + offset].users || [],
      configs: data[3 + offset].items || [],
      quotes: canManageCommercialDocs() ? data[4 + offset].quotes || [] : [],
      payments: canManageCommercialDocs() ? data[5 + offset].payments || [] : [],
      gst: canManageCommercialDocs() ? data[6 + offset].invoices || [] : [],
      meetings: data[(canManageCommercialDocs() ? 7 : 4) + offset].meetings || [],
      followUps: data[(canManageCommercialDocs() ? 8 : 5) + offset].followUps || [],
      performance: data[(canManageCommercialDocs() ? 9 : 6) + offset] || { sc: [], lrm: [] },
      reports: data[(canManageCommercialDocs() ? 10 : 7) + offset].reports || [],
      plants: isAdmin() ? data[data.length - 3].plants || [] : state.user?.userType === "sc" ? data[data.length - 1].plants || [] : [],
      maintenance: isAdmin() ? { plants: data[data.length - 2].plants || [], tasks: data[data.length - 1].tasks || [] } : state.maintenance,
      // On the Fresh Leads page, use the same response as the rendered rows.
      // This prevents a separate count request from becoming stale or showing
      // a number that opens to an empty list.
      freshLeadCount: state.view === "fresh-leads"
        ? Number(data[1].pagination?.total || 0)
        : Number(freshLeadCountResult.pagination?.total || 0),
      sidebarStatusCounts: Object.fromEntries(lrmLeadStatuses.map((status, index) => [status, Number(sidebarStatusResults[index]?.pagination?.total || 0)])),
    });
    localStorage.setItem("zg_admin_user", JSON.stringify(state.user));
  } catch (e) {
    if (requestId !== loadSequence) return;
    if (/session expired|invalid token|not authorized/i.test(e.message || "")) {
      localStorage.removeItem("zg_admin_access"); localStorage.removeItem("zg_admin_refresh"); localStorage.removeItem("zg_admin_user");
      Object.assign(state, { accessToken: "", refreshToken: "", user: null });
      return renderLogin();
    }
    toast(e.message);
  }
  render();
}

// Navigation must invalidate the previous page request before rendering the
// next page. Otherwise a slow response from Fresh Leads can win the race and
// leave Lead Management showing the previous page's empty rows until refresh.
function switchView(view) {
  loadSequence += 1;
  state.view = view;
  const route = adminRoutes[view] || adminRoutes.dashboard;
  if (window.location.pathname !== route) window.history.pushState({ view }, "", route);
  state.leads = [];
  state.lrmLeadPagination = {};
  render();
  void loadData();
}

window.addEventListener("popstate", () => {
  const nextView = viewFromRoute();
  if (nextView === state.view) return;
  switchView(nextView);
});

async function loadLeadPageData(requestId = ++loadSequence) {
  if (!state.accessToken) return renderLogin();
  try {
    const userType = state.user?.userType;
    const fresh = state.view === "fresh-leads";
    const lrmWorkspace = (userType === "lrm_tl" && state.view === "lead-management") || (isAdmin() && state.view === "lrm-management");
    const requestedPage = lrmWorkspace ? state.lrmLeadPage : state.pages.leads || 1;
    const params = new URLSearchParams({ limit: "25", page: String(requestedPage) });
    if (fresh) params.set("fresh", "true");
    if (lrmWorkspace) {
      // LRM TL lead management uses the full lead filter panel. The previous
      // condition checked `leads` (a route that is not used here), so none of
      // these filters reached the API.
      const f = isAdmin() && state.view === "lrm-management" ? (state.lrmLeadFilter || {}) : (state.leadFilters || {});
      if (f.q) params.set("q", f.q);
      if (f.leadStatus) params.set("status", f.leadStatus);
      if (f.lrmStatus) f.lrmStatus === "unmarked" ? params.set("unmarked", "true") : params.set("lrmStatus", f.lrmStatus);
      if (f.source) params.set("source", f.source);
      if (f.assignedToUserId) params.set("assignedToUserId", f.assignedToUserId);
      if (f.assignedByUserId) params.set("lrmAssignedToUserId", f.assignedByUserId);
      if (f.meeting) params.set("meeting", f.meeting);
      if (f.meetingDateFrom) params.set("meetingDateFrom", f.meetingDateFrom);
      if (f.meetingDateTo) params.set("meetingDateTo", f.meetingDateTo);
      if (f.followUpDateFrom) params.set("followUpDateFrom", f.followUpDateFrom);
      if (f.followUpDateTo) params.set("followUpDateTo", f.followUpDateTo);
      if (isAdmin() && state.view === "lrm-management") {
        if (f.assignment) params.set("assignment", f.assignment);
        if (f.status) f.status === "unmarked" ? params.set("unmarked", "true") : params.set("lrmStatus", f.status);
        if (f.lrmId) params.set("lrmAssignedToUserId", f.lrmId);
      }
    } else if (userType === "lrm_tl") {
      const filter = state.lrmLeadFilter || {};
      if (filter.assignment) params.set("assignment", filter.assignment);
      if (filter.status) filter.status === "unmarked" ? params.set("unmarked", "true") : params.set("lrmStatus", filter.status);
      if (filter.lrmId) params.set("lrmAssignedToUserId", filter.lrmId);
      if (filter.q) params.set("q", filter.q);
    }
    if (isAdmin() && !lrmWorkspace) {
      const f = state.leadFilters || {};
      if (f.q) params.set("q", f.q);
      if (f.leadStatus) params.set("status", f.leadStatus);
      if (f.lrmStatus) f.lrmStatus === "unmarked" ? params.set("unmarked", "true") : params.set("lrmStatus", f.lrmStatus);
      if (f.source) params.set("source", f.source);
      if (f.assignedToUserId) params.set("assignedToUserId", f.assignedToUserId);
      if (f.assignedByUserId) params.set("assignedByUserId", f.assignedByUserId);
      if (f.meeting) params.set("meeting", f.meeting);
      if (f.meetingDateFrom) params.set("meetingDateFrom", f.meetingDateFrom);
      if (f.meetingDateTo) params.set("meetingDateTo", f.meetingDateTo);
      if (f.followUpDateFrom) params.set("followUpDateFrom", f.followUpDateFrom);
      if (f.followUpDateTo) params.set("followUpDateTo", f.followUpDateTo);
    } else if (userType !== "lrm_tl") {
      const f = state.leadFilters || {};
      if (f.q) params.set("q", f.q);
      if (f.leadStatus) params.set("status", f.leadStatus);
      if (f.source) params.set("source", f.source);
      if (f.lrmStatus) f.lrmStatus === "unmarked" ? params.set("unmarked", "true") : params.set("lrmStatus", f.lrmStatus);
      if (f.meeting) params.set("meeting", f.meeting);
      if (f.meetingDateFrom) params.set("meetingDateFrom", f.meetingDateFrom);
      if (f.meetingDateTo) params.set("meetingDateTo", f.meetingDateTo);
      if (f.followUpDateFrom) params.set("followUpDateFrom", f.followUpDateFrom);
      if (f.followUpDateTo) params.set("followUpDateTo", f.followUpDateTo);
    }
    const endpoint = state.view === "fresh-leads" ? "/admin/pages/fresh-leads" : state.view === "lrm-management" ? "/admin/pages/lrm-management" : "/admin/pages/leads";
    const requests = [api(`${endpoint}?${params.toString()}`)];
    if (isAdmin()) requests.push(api("/users"), api("/users/lrms"), api("/users/scs"));
    else if (["lrm", "lrm_tl"].includes(userType)) requests.push(api("/users/scs"));
    if (userType === "lrm_tl") requests.push(api("/users/lrms"));
    const sidebarStatusCountRequest = loadSidebarStatusCounts();
    const results = await Promise.allSettled(requests);
    const sidebarStatusCounts = await sidebarStatusCountRequest;
    if (requestId !== loadSequence) return;
    const leadData = results[0].status === "fulfilled" ? results[0].value : { leads: [], pagination: { total: 0 } };
    const resourceData = results.slice(1).map((result) => result.status === "fulfilled" ? result.value : {});
    state.leads = leadData.leads || [];
    state.lrmLeadPagination = leadData.pagination || {};
    if (isAdmin()) {
      state.users = resourceData.find((data) => Array.isArray(data.users) && data.users.some((u) => u.userType === "admin" || u.userType === "sc"))?.users || [];
      state.lrms = resourceData.find((data) => Array.isArray(data.users) && data.users.some((u) => u.userType === "lrm"))?.users || [];
      state.scs = resourceData[resourceData.length - 1]?.users || [];
    } else {
      state.scs = resourceData.find((data) => Array.isArray(data.users) && data.users.some((u) => u.userType === "sc"))?.users || [];
      if (userType === "lrm_tl") state.lrms = resourceData.find((data) => Array.isArray(data.users) && data.users.some((u) => u.userType === "lrm"))?.users || [];
    }
    state.freshLeadCount = fresh ? Number(leadData.pagination?.total || 0) : state.freshLeadCount;
    state.sidebarStatusCounts = sidebarStatusCounts;
    if (lrmWorkspace) state.lrmLeadPage = Number(leadData.pagination?.page || requestedPage);
    else state.pages.leads = Number(leadData.pagination?.page || requestedPage);
    if (results.some((result) => result.status === "rejected")) toast("Some lead resources were unavailable; lead data loaded");
    render();
  } catch (error) {
    if (requestId !== loadSequence) return;
    toast(error.message || "Unable to load leads");
    render();
  }
}

async function loadDashboardPageData(requestId = ++loadSequence) {
  try {
    const endpoint = isAdmin() ? "/leads" : "/leads/mine";
    const freshLeadCountRequest = (isAdmin() || ["lrm", "lrm_tl"].includes(state.user?.userType))
      ? api("/admin/pages/fresh-leads?limit=1&page=1").catch(() => ({ pagination: { total: 0 } }))
      : Promise.resolve({ pagination: { total: 0 } });
    const requests = [
      api(`/admin/pages/dashboard/${isAdmin() ? "admin" : state.user?.userType === "lrm_tl" ? "lrm-tl" : "lrm"}`),
      api(`${endpoint}?limit=25&page=1`),
    ];
    if (["lrm", "lrm_tl"].includes(state.user?.userType)) requests.push(api("/users/scs"), api("/activities/daily-reports?reportDate=" + encodeURIComponent(state.reportDateFilter)));
    if (state.user?.userType === "lrm_tl") requests.push(api("/users/lrms"));
    const sidebarStatusCountRequest = loadSidebarStatusCounts();
    const results = await Promise.allSettled(requests);
    const sidebarStatusCounts = await sidebarStatusCountRequest;
    const freshLeadCountResult = await freshLeadCountRequest;
    if (requestId !== loadSequence) return;
    const value = (index, fallback = {}) => results[index]?.status === "fulfilled" ? results[index].value : fallback;
    const summary = value(0, { summary: {} });
    const leads = value(1, { leads: [] });
    Object.assign(state, {
      summary: summary.summary || {},
      leads: leads.leads || [],
      scs: value(2, { users: [] }).users || [],
      reports: ["lrm", "lrm_tl"].includes(state.user?.userType) ? value(3, { reports: [] }).reports || [] : state.reports,
      lrms: state.user?.userType === "lrm_tl" ? value(4, { users: [] }).users || [] : state.lrms,
      sidebarStatusCounts,
      freshLeadCount: Number(freshLeadCountResult.pagination?.total || 0),
    });
    if (results.some((result) => result.status === "rejected")) toast("Some dashboard data was unavailable; available data loaded");
    render();
  } catch (error) {
    if (requestId !== loadSequence) return;
    toast(error.message || "Unable to load dashboard");
    render();
  }
}

async function loadSinglePageData(requestId = ++loadSequence) {
  const view = state.view;
  try {
    const freshLeadCountRequest = (isAdmin() || ["lrm", "lrm_tl"].includes(state.user?.userType))
      ? api("/admin/pages/fresh-leads?limit=1&page=1").catch(() => ({ pagination: { total: 0 } }))
      : Promise.resolve({ pagination: { total: 0 } });
    const month = encodeURIComponent(state.performanceMonth || new Date().toISOString().slice(0, 7));
    const date = encodeURIComponent(state.reportDateFilter || new Date().toISOString().slice(0, 10));
    const loadAllMaintenancePlants = async () => {
      const plants = [];
      let page = 1;
      const limit = 100;
      while (true) {
        const response = await api(`/admin/pages/maintenance/plants?page=${page}&limit=${limit}`);
        plants.push(...(response.plants || []));
        if ((response.plants || []).length < limit) break;
        page += 1;
      }
      return { ...({ success: true }), plants };
    };
    const calls = {
      performance: () => [api(`/admin/pages/performance/${isAdmin() ? "admin" : state.user?.userType === "lrm_tl" ? "team" : "me"}?${state.performancePeriod === "all" ? "period=all" : `month=${month}`}`)],
      "performance-sc": () => [api(`/admin/pages/performance/admin?${state.performancePeriod === "all" ? "period=all" : `month=${month}`}`)],
      "performance-lrm": () => [api(`/admin/pages/performance/${isAdmin() ? "lrm" : "me"}?${state.performancePeriod === "all" ? "period=all" : `month=${month}`}`)],
      report: () => [api(`/admin/pages/reports?reportDate=${date}`)],
      records: () => [api("/admin/pages/records/quotes?limit=500"), api("/admin/pages/records/payments?limit=500"), api("/admin/pages/records/gst?limit=500")],
      configuration: () => [api("/admin/pages/configuration")],
      team: () => isAdmin() ? [api("/admin/pages/team"), api("/admin/pages/team/lrms")] : [api("/admin/pages/team/lrms")],
      plants: () => [api("/admin/pages/plants")],
      maintenance: () => [loadAllMaintenancePlants(), api("/admin/pages/maintenance/tasks")],
    }[view]();
    const results = await Promise.allSettled(calls);
    const freshLeadCountResult = await freshLeadCountRequest;
    if (requestId !== loadSequence) return;
    const value = (index, fallback = {}) => results[index]?.status === "fulfilled" ? results[index].value : fallback;
    if (view.startsWith("performance")) state.performance = value(0, { sc: [], lrm: [] });
    if (view === "report") state.reports = value(0, { reports: [] }).reports || [];
    if (view === "records") {
      state.quotes = value(0, { quotes: [] }).quotes || [];
      state.payments = value(1, { payments: [] }).payments || [];
      state.gst = value(2, { invoices: [] }).invoices || [];
    }
    if (view === "configuration") state.configs = value(0, { items: [] }).items || [];
    if (view === "team") {
      if (isAdmin()) {
        state.users = value(0, { users: [] }).users || [];
        state.lrms = value(1, { users: [] }).users || [];
      } else state.lrms = value(0, { users: [] }).users || [];
    }
    if (view === "plants") state.plants = value(0, { plants: [] }).plants || [];
    if (view === "maintenance") state.maintenance = { plants: value(0, { plants: [] }).plants || [], tasks: value(1, { tasks: [] }).tasks || [] };
    state.freshLeadCount = Number(freshLeadCountResult.pagination?.total || 0);
    if (results.some((result) => result.status === "rejected")) toast("Some page data was unavailable; available data loaded");
    render();
  } catch (error) {
    if (requestId !== loadSequence) return;
    toast(error.message || "Unable to load page data");
    render();
  }
}

async function loadLrmLeadData() {
  if (!state.accessToken) return renderLogin();
  const filter = state.lrmLeadFilter || { assignment: "unassigned" };
  const params = new URLSearchParams({ limit: String(state.lrmLeadPageSize || 25), page: String(state.lrmLeadPage || 1) });
  if (filter.assignment) params.set("assignment", filter.assignment);
      if (filter.status) filter.status === "unmarked" ? params.set("unmarked", "true") : params.set("lrmStatus", filter.status);
  if (filter.lrmId) params.set("lrmAssignedToUserId", filter.lrmId);
  if (filter.q) params.set("q", filter.q);
  try {
    const endpoint = isAdmin() && state.view === "lrm-management" ? "/admin/pages/lrm-management" : "/admin/pages/leads";
    const data = await api(`${endpoint}?${params.toString()}`);
    state.leads = data.leads || [];
    state.lrmLeadPagination = data.pagination || {};
    render();
  } catch (e) { toast(e.message); }
}

async function loadLrmOwnerStatusCounts(lrmId) {
  if (!lrmId) {
    state.lrmOwnerStatusCounts = {};
    return;
  }
  const statuses = ["Call Back", "Hot", "Average", "Cold", "Junk", "Won", "Follow Up", "Installed plant"];
  const endpoint = isAdmin() && state.view === "lrm-management" ? "/admin/pages/lrm-management" : "/admin/pages/leads";
  const [totalResult, unmarkedResult, ...results] = await Promise.all([
    api(`${endpoint}?lrmAssignedToUserId=${encodeURIComponent(lrmId)}&limit=1&page=1`).catch(() => ({ pagination: { total: 0 } })),
    api(`${endpoint}?lrmAssignedToUserId=${encodeURIComponent(lrmId)}&unmarked=true&limit=1&page=1`).catch(() => ({ pagination: { total: 0 } })),
    ...statuses.map((status) => api(`${endpoint}?lrmAssignedToUserId=${encodeURIComponent(lrmId)}&lrmStatus=${encodeURIComponent(status)}&limit=1&page=1`).catch(() => ({ pagination: { total: 0 } }))),
  ]);
  state.lrmOwnerTotalCount = Number(totalResult?.pagination?.total || 0);
  state.lrmOwnerStatusCounts = Object.fromEntries([["__unmarked", Number(unmarkedResult?.pagination?.total || 0)], ...statuses.map((status, index) => [status, Number(results[index]?.pagination?.total || 0)])]);
}

function renderLogin() {
  if (window.location.pathname !== "/login") window.history.replaceState({ view: "login" }, "", "/login");
  app.innerHTML = `<div class="login"><div class="loginbox"><div class="brand"><div class="mark"></div><div>Zen Grid Solar<div class="sub">Admin CRM</div></div></div><h1>Login</h1><div class="grid"><div class="field"><label>First Name</label><input id="email" autocomplete="username"></div><div class="field"><label>Password</label><input id="password" type="password" autocomplete="current-password"><label style="display:flex;flex-direction:row;align-items:center;gap:6px;text-transform:none;font-size:12px;font-weight:700"><input id="showPassword" type="checkbox" style="width:auto"> View password</label></div><button class="btn primary" id="loginBtn">Login</button></div></div></div>`;
  document.querySelector("#showPassword").onchange = (e) => { document.querySelector("#password").type = e.target.checked ? "text" : "password"; };
  document.querySelector("#loginBtn").onclick = async () => {
    setLoading(true);
    try {
      const data = await fetchWithTimeout(apiUrl("/auth/login"), { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ username: email.value.trim(), password: password.value }) }).then((r) => r.json().then((d) => r.ok ? d : Promise.reject(d)));
      if (data.requiresOtp) return renderLoginOtp(data);
      Object.assign(state, { accessToken: data.accessToken, refreshToken: data.refreshToken, user: data.user });
      localStorage.setItem("zg_admin_access", data.accessToken);
      localStorage.setItem("zg_admin_refresh", data.refreshToken);
      localStorage.setItem("zg_admin_user", JSON.stringify(data.user));
      switchView("dashboard");
    } catch (e) { toast(e.message || "Login failed"); } finally { setLoading(false); }
  };
}

function renderLoginOtp(challenge) {
  state.loginChallenge = challenge;
  app.innerHTML = `<div class="login"><div class="loginbox"><div class="brand"><div class="mark"></div><div>Zen Grid Solar<div class="sub">Admin CRM</div></div></div><h1>Verify your email</h1><p class="muted">We sent a 6-digit code to ${challenge.maskedEmail || "your email"}.</p><div class="grid"><div class="field"><label>Verification code</label><input id="otp" inputmode="numeric" autocomplete="one-time-code" maxlength="6" pattern="[0-9]{6}" autofocus></div><button class="btn primary" id="verifyOtp">Verify and sign in</button><button class="btn" id="resendOtp" type="button">Resend code</button><button class="btn" id="backToLogin" type="button">Back to login</button><p id="otpMessage" class="muted"></p></div></div></div>`;
  const message = document.querySelector("#otpMessage");
  document.querySelector("#verifyOtp").onclick = async () => {
    const button = document.querySelector("#verifyOtp"); button.disabled = true;
    try { const data = await fetchWithTimeout(apiUrl("/auth/login/verify-otp"), { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ challengeId: challenge.challengeId, otp: document.querySelector("#otp").value.trim() }) }).then((r) => r.json().then((d) => r.ok ? d : Promise.reject(d))); Object.assign(state, { accessToken: data.accessToken, refreshToken: data.refreshToken, user: data.user, loginChallenge: null }); localStorage.setItem("zg_admin_access", data.accessToken); localStorage.setItem("zg_admin_refresh", data.refreshToken); localStorage.setItem("zg_admin_user", JSON.stringify(data.user)); switchView("dashboard"); } catch (e) { message.textContent = e.message || "Verification failed"; button.disabled = false; }
  };
  document.querySelector("#resendOtp").onclick = async () => { try { const data = await fetchWithTimeout(apiUrl("/auth/login/resend-otp"), { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ challengeId: challenge.challengeId }) }).then((r) => r.json().then((d) => r.ok ? d : Promise.reject(d))); challenge.challengeId = data.challengeId; challenge.maskedEmail = data.maskedEmail; message.textContent = "A new code was sent."; } catch (e) { message.textContent = e.message || "Could not resend code"; } };
  document.querySelector("#backToLogin").onclick = () => { state.loginChallenge = null; renderLogin(); };
}

function modal(title, body, onSave, wide = true) {
  document.querySelectorAll(".modalback").forEach((node) => node.remove());
  const host = document.createElement("div");
  host.className = "modalback";
  host.innerHTML = `<form class="modal" style="${wide ? "" : "width:min(520px,100%)"}"><div class="modalhead"><h2>${title}</h2><button type="button" class="btn icon-btn icon-close" aria-label="Close" data-close>${icon("close")}</button></div>${body}<div class="toolbar" style="justify-content:flex-end"><button type="button" class="btn" data-close>Cancel</button><button class="btn primary">Save</button></div></form>`;
  document.body.append(host);
  host.querySelectorAll("[data-close]").forEach((b) => b.onclick = () => host.remove());
  const customerSearch = host.querySelector("[data-plant-customer-search]");
  const customerSelect = host.querySelector("[data-plant-customer-select]");
  const customerCount = host.querySelector("[data-plant-customer-count]");
  customerSearch?.addEventListener("input", () => {
    const term = customerSearch.value.trim().toLowerCase();
    let visible = 0;
    customerSelect?.querySelectorAll("option[data-customer-search]").forEach((option) => {
      const match = !term || option.dataset.customerSearch.includes(term);
      option.hidden = !match;
      if (match) visible += 1;
    });
    if (customerCount) customerCount.textContent = `${visible} customer${visible === 1 ? "" : "s"} found`;
    if (customerSelect && customerSelect.value && customerSelect.selectedOptions[0]?.hidden) customerSelect.value = "";
  });
  host.querySelector("form").onsubmit = async (e) => {
    e.preventDefault();
    try { await onSave(Object.fromEntries(new FormData(e.target).entries()), host); host.remove(); await loadData(); } catch (err) { toast(err.message); }
  };
}

function infoModal(title, body) {
  document.querySelectorAll(".modalback").forEach((node) => node.remove());
  const host = document.createElement("div");
  host.className = "modalback";
  host.innerHTML = `<div class="modal"><div class="modalhead"><h2>${title}</h2><button type="button" class="btn icon-btn icon-close" aria-label="Close" data-close>${icon("close")}</button></div>${body}</div>`;
  document.body.append(host);
  host.querySelectorAll("[data-close]").forEach((b) => b.onclick = () => host.remove());
  return host;
}

function renderShell(content) {
  const nav = isAdmin()
    ? [["dashboard", "Admin Dashboard"], ["leads", "Lead Management"], ["lrm-management", "LRM Lead Management"], ["fresh-leads", "Fresh Leads"], ["plants", "Plant Locations"], ["maintenance", "Maintenance & Cleaning"], ["team", "Team"], ["performance-sc", "SC Performance"], ["performance-lrm", "LRM Performance"], ["configuration", "Configuration"], ["records", "Records"]]
    : state.user?.userType === "sc"
    ? [["dashboard", "SC Dashboard"], ["leads", "My Leads"], ["records", "Records"]]
    : state.user?.userType === "lrm_tl"
    ? [["dashboard", "LRM TL Dashboard"], ["leads", "Team Leads"], ["fresh-leads", "Fresh Leads"], ["lead-management", "Lead Management"], ["performance", "Team Performance"], ["report", "Reports"]]
    : [["dashboard", "LRM Dashboard"], ["leads", "My Leads"], ["fresh-leads", "Fresh Leads"], ["performance", "My Performance"], ["report", "Day-End Report"]];
  const accessLabel = isAdmin() ? "Admin full access" : state.user?.userType === "sc" ? "SC workspace" : state.user?.userType === "lrm_tl" ? "LRM Team Lead workspace" : "LRM workspace";
  const freshCount = isAdmin() || ["lrm", "lrm_tl"].includes(state.user?.userType) ? Number(state.freshLeadCount || 0) : 0;
  const navMarkup = nav.map(([id, label]) => `<button class="${state.view === id ? "active" : ""}" data-view="${id}"><span>${label}</span>${id === "fresh-leads" ? `<span class="nav-count" aria-label="${freshCount} fresh leads">${freshCount}</span>` : ""}</button>`).join("");
  const selectedOwner = (state.user?.userType === "lrm_tl" || (isAdmin() && state.view === "lrm-management")) ? state.lrmLeadFilter?.lrmId : "";
  const sidebarCounts = selectedOwner ? state.lrmOwnerStatusCounts : state.sidebarStatusCounts;
  const totalCount = selectedOwner ? Number(state.lrmOwnerTotalCount || 0) : Number(state.sidebarStatusCounts.__total || 0);
  const adminLrmWorkspace = isAdmin() && state.view === "lrm-management";
  const showLrmBuckets = ["lrm", "lrm_tl"].includes(state.user?.userType) || adminLrmWorkspace;
  const bucketStatus = state.user?.userType === "lrm_tl" ? state.lrmLeadFilter.status : adminLrmWorkspace ? state.lrmLeadFilter.status : state.leadFilters.lrmStatus;
  const sidebarStatusFilter = showLrmBuckets ? `<div class="sidebar-status" style="display:grid!important;gap:7px!important;margin:12px 4px 0!important"><button type="button" class="sidebar-status-btn ${!bucketStatus ? "active" : ""}" data-sidebar-status="" style="display:flex!important;width:100%!important;justify-content:space-between!important">Total Leads <span>${totalCount}</span></button><button type="button" class="sidebar-status-btn ${bucketStatus === "unmarked" ? "active" : ""}" data-sidebar-status="unmarked" style="display:flex!important;width:100%!important;justify-content:space-between!important">Unmarked Leads <span>${Number(sidebarCounts.__unmarked || 0)}</span></button>${lrmLeadStatuses.filter((s) => s !== "New Lead").map((s) => { const count = Number(sidebarCounts[s] || 0); return `<button type="button" class="sidebar-status-btn ${bucketStatus === s ? "active" : ""}" data-sidebar-status="${esc(s)}" style="display:flex!important;width:100%!important;justify-content:space-between!important">${esc(s)} <span>${count}</span></button>`; }).join("")}</div>` : "";
  app.innerHTML = `<div class="shell"><aside class="side"><div class="brand"><div class="mark"></div><div>Zen Grid Solar<div class="sub">${esc(state.user?.firstName || "User")} / ${accessLabel}</div></div><button class="sidebar-toggle" id="sidebarToggle" type="button" aria-label="Collapse sidebar" title="Collapse sidebar">‹</button></div><div class="nav">${navMarkup}${sidebarStatusFilter}</div><button class="btn danger" style="margin-top:20px;width:100%" id="logout">Logout</button></aside><main class="main">${content}</main></div>`;
  const shell = document.querySelector(".shell");
  const collapsed = localStorage.getItem("zg-admin-sidebar-collapsed") === "1";
  shell.classList.toggle("sidebar-collapsed", collapsed);
  const sidebarToggle = document.querySelector("#sidebarToggle");
  sidebarToggle.textContent = collapsed ? "›" : "‹";
  sidebarToggle.setAttribute("aria-label", collapsed ? "Expand sidebar" : "Collapse sidebar");
  sidebarToggle.onclick = () => { const next = !shell.classList.contains("sidebar-collapsed"); shell.classList.toggle("sidebar-collapsed", next); localStorage.setItem("zg-admin-sidebar-collapsed", next ? "1" : "0"); sidebarToggle.textContent = next ? "›" : "‹"; sidebarToggle.setAttribute("aria-label", next ? "Expand sidebar" : "Collapse sidebar"); };
  document.querySelectorAll("[data-view]").forEach((b) => b.onclick = () => switchView(b.dataset.view));
  document.querySelectorAll("[data-sidebar-status]").forEach((b) => b.onclick = () => { const status = b.dataset.sidebarStatus || ""; const adminLrmWorkspace = isAdmin() && state.view === "lrm-management"; if (state.user?.userType === "lrm_tl" || adminLrmWorkspace) { state.lrmLeadFilter = { ...(state.lrmLeadFilter || {}), status, assignment: "" }; state.lrmLeadPage = 1; } else { state.leadFilters.lrmStatus = status; state.pages.leads = 1; } switchView(adminLrmWorkspace ? "lrm-management" : "leads"); });
  document.querySelector("#logout").onclick = () => { localStorage.clear(); Object.assign(state, { accessToken: "", user: null }); renderLogin(); };
}

function top(title, sub, action = "") {
  return `<div class="top"><div><h1>${title}</h1><p>${sub}</p></div><div class="toolbar">${action}<button class="btn" id="refresh">Refresh</button></div></div>`;
}

function maintenanceView() {
  const tasks = state.maintenance.tasks || [];
  const counts = ["Scheduled", "In Progress", "Completed", "Cancelled"].map((s) => `<div class="stat"><div class="k">${s}</div><div class="v">${tasks.filter((t) => t.status === s).length}</div></div>`).join("");
  const rows = (state.maintenance.plants || []).map((p) => { const t = p.latestTask; const partner = t?.assignedPartnerId; const partnerName = partner ? `${partner.firstName || ""} ${partner.lastName || ""}`.trim() : "Unassigned"; return `<div class="card"><div class="section-head"><div><h3>${esc(p.leadId?.customerName || "Customer")}</h3><div class="muted">${customerPhone(p.leadId?.phone)} · ${esc(p.leadId?.address || p.locationLabel || "No address")}</div></div><span class="pill ${badge(t?.status || "Unassigned")}">${esc(t?.status || "Unassigned")}</span></div><div class="grid three"><div><small class="muted">Capacity</small><b>Installed plant</b></div><div><small class="muted">Assigned partner</small><b>${esc(partnerName)}</b></div><div><small class="muted">Next cleaning</small><b>${t?.scheduledDate ? new Date(t.scheduledDate).toLocaleDateString() : "-"}</b></div></div><div class="toolbar"><button class="btn primary compact" data-maint-assign="${p._id}">Assign cleaning</button><button class="btn compact" data-maint-history="${p._id}">View history</button></div></div>`; }).join("");
  return `${top("Maintenance & Cleaning", "Installed plants, recurring cleaning assignments, and submission tracking.")}<div class="stats">${counts}</div><div class="toolbar"><input id="maintenanceSearch" placeholder="Search customer or address" style="max-width:340px"></div><div class="grid two">${rows || `<div class="empty">No installed plants found.</div>`}</div>`;
}

function performanceTiles(rows, keys, type) {
  if (!rows.length) return `<div class="empty">No ${type} performance data</div>`;
  if (type === "lrm") return `<div class="grid two" style="grid-template-columns:repeat(auto-fit,minmax(300px,1fr));gap:14px">${rows.map((row, index) => {
    const metrics = [["Total Calls", row.totalCalls, "#4c118f"], ["Connected", row.connectedCalls, "#2d8cff"], ["Meetings Scheduled", row.meetingsScheduled, "#f5a623"], ["Meetings Done", row.meetingsDone, "#8fa57f"], ["Orders Closed", row.ordersClosed, "#1c9a63"]];
    const conversion = Number(row.conversionPercentage || 0);
    return `<div class="card" style="padding:16px;border-radius:14px;background:linear-gradient(145deg,#fff 0%,#faf7ff 100%);border:1px solid #e5deef;box-shadow:0 8px 20px rgba(76,17,143,.09);animation:zgDashRise .35s ease ${index * 45}ms both"><div style="display:flex;align-items:center;justify-content:space-between;gap:8px"><div class="lead-head" style="align-items:center"><div class="avatar">${esc((row.name || "?").slice(0, 1).toUpperCase())}</div><div><div class="lead-name">${esc(row.name || "-")}</div><div class="muted">${row.role === "lrm_tl" ? "LRM Team Lead" : "Lead Relationship Manager"}</div></div></div><span class="pill ${conversion ? "pgreen" : "pblue"}" style="white-space:nowrap">${conversion}% conv.</span></div><div style="display:grid;grid-template-columns:repeat(5,minmax(0,1fr));gap:8px;margin-top:16px">${metrics.map(([label, value, color]) => `<div style="text-align:center;padding:10px 5px;border-radius:10px;background:#fff;border-top:3px solid ${color};min-width:0"><b style="display:block;font-size:22px;color:${color}">${Number(value || 0)}</b><span style="display:block;margin-top:5px;font-size:10px;color:#6c6675;font-weight:800;line-height:1.15">${label}</span></div>`).join("")}</div><button class="btn compact" data-set-target="${esc(row.userId || "")}" style="width:100%;margin-top:12px">Set Performance Target</button></div>`;
  }).join("")}</div>`;
  return `<div class="grid two">${rows.map((row) => `<div class="card"><div class="lead-head" style="align-items:flex-start"><div class="avatar">${esc((row.name || "?").slice(0, 1).toUpperCase())}</div><div><div class="lead-name">${esc(row.name || "-")}</div><div class="muted">${type === "sc" ? "Sales Counselor" : row.role === "lrm_tl" ? "LRM Team Lead" : "Lead Relationship Manager"}</div></div></div><div class="grid two" style="margin-top:14px">${keys.map((k) => `<div class="mini-stat"><span class="k">${k}</span><b>${esc(String(row[k] ?? 0))}</b></div>`).join("")}</div></div>`).join("")}</div>`;
}

function performanceTable(rows, keys) {
  if (!rows.length) return `<div class="empty">No records found</div>`;
  return `<table><thead><tr>${keys.map((k) => `<th>${k}</th>`).join("")}</tr></thead><tbody>${rows.map((r) => `<tr>${keys.map((k) => `<td>${esc(String(r[k] ?? 0))}</td>`).join("")}</tr>`).join("")}</tbody></table>`;
}

function stats() {
  const s = state.summary;
  return `<div class="stats">
    ${[["Total Leads", s.totalLeads], ["Won", s.won], ["Revenue", rupee(s.revenueTotal)], ["Pending", rupee(s.pendingAmount)], ["Quotations", s.totalQuotes], ["GST Invoices", s.totalGstInvoices]].map(([k, v]) => `<div class="stat"><div class="k">${k}</div><div class="v">${v || 0}</div></div>`).join("")}
  </div>`;
}

function dashboardVisuals() {
  const s = state.summary || {};
  const useLrmStatuses = ["lrm", "lrm_tl"].includes(state.user?.userType) && Object.keys(state.sidebarStatusCounts || {}).length > 0;
  const lrmCounts = state.sidebarStatusCounts || {};
  const status = useLrmStatuses ? lrmLeadStatuses.map((label) => [label, Number(lrmCounts[label] || 0)]) : Object.entries(s.leadStatus || {});
  const total = Math.max(Number(useLrmStatuses ? lrmCounts.__total : s.totalLeads) || 0, 1);
  const won = Number(useLrmStatuses ? lrmCounts.Won : s.won) || 0;
  const visualWon = won;
  const conversion = Math.min(100, Math.round((won / total) * 100));
  const colors = ["#4c118f", "#8fa57f", "#f5a623", "#2d8cff", "#d94f70", "#6b7280"];
  const totalLabel = useLrmStatuses ? lrmCounts.__total || 0 : s.totalLeads || 0;
  return `<style>@keyframes zgDashRise{from{opacity:0;transform:translateY(10px)}to{opacity:1;transform:none}}@keyframes zgDashSpin{from{transform:rotate(-90deg)}to{transform:rotate(0)}}.dashboard-visual{animation:zgDashRise .45s ease both}.dashboard-donut{width:132px;height:132px;border-radius:50%;background:conic-gradient(var(--brand) ${conversion}%,#eee8f8 0);display:grid;place-items:center;animation:zgDashSpin .8s ease both}.dashboard-donut:after{content:"";width:92px;height:92px;border-radius:50%;background:#fff}.dashboard-donut-label{position:absolute;text-align:center;z-index:1;font-weight:950;color:var(--brand)}.dashboard-bar{height:9px;border-radius:99px;background:#eee8f8;overflow:hidden}.dashboard-bar span{display:block;height:100%;border-radius:inherit;transform-origin:left;animation:zgDashBar .8s ease both}@keyframes zgDashBar{from{transform:scaleX(0)}}@media(max-width:600px){.dashboard-visual-grid{grid-template-columns:1fr!important}}</style><div class="grid two dashboard-visual-grid dashboard-visual" style="margin-top:14px;grid-template-columns:1fr 1.6fr"><div class="card dashboard-card"><h3>Conversion <span class="muted">${conversion}%</span></h3><div style="display:flex;justify-content:center;position:relative;margin:18px 0"><div class="dashboard-donut"></div><div class="dashboard-donut-label">${visualWon}<small style="display:block;font-size:10px;color:var(--muted)">closed</small></div></div></div><div class="card dashboard-card"><h3>${useLrmStatuses ? "LRM status" : "Lead status"} <span class="muted">${totalLabel} total</span></h3>${status.slice(0,6).map(([label,value],i)=>`<div style="margin:12px 0"><div style="display:flex;justify-content:space-between;font-weight:800;font-size:12px"><span>${esc(label)}</span><span>${value || 0}</span></div><div class="dashboard-bar"><span style="width:${Math.min(100,Math.round((Number(value)||0)/total*100))}%;background:${colors[i%colors.length]}"></span></div></div>`).join("") || `<div class="empty">No lead status data</div>`}</div></div>`;
}

function dashboardView() {
  if (isLrm()) return lrmDashboardView();
  const status = Object.entries(state.summary.leadStatus || {});
  const revenue = Object.entries(state.summary.monthlyRevenue || {});
  const recentLeads = state.leads.slice(0, 5);
  const maxStatus = Math.max(...status.map(([, v]) => Number(v) || 0), 1);
  const maxRevenue = Math.max(...revenue.map(([, v]) => Number(v) || 0), 1);
  return `<div class="card dashboard-hero"><div class="grid two"><div><h2>Good day, ${esc(state.user?.firstName || "Team")} 👋</h2><p>Here’s the pulse of your solar operations today.</p></div><div style="display:flex;justify-content:flex-end;align-items:center"><button class="btn" data-dashboard-action="leads">View all leads →</button></div></div></div>${stats()}${dashboardVisuals()}
  <div class="grid two dashboard-grid" style="margin-top:14px">
    <div class="card dashboard-card"><h3>Lead pipeline <button class="dashboard-link" data-dashboard-action="leads">Open leads</button></h3><div>${status.map(([k, v]) => `<div class="dashboard-status" data-dashboard-status="${esc(k)}"><span>${esc(k)}</span><b>${v}</b><div class="bar"><span style="width:${Math.round((Number(v) / maxStatus) * 100)}%"></span></div></div>`).join("") || `<div class="empty">No status data</div>`}</div></div>
    <div class="card dashboard-card"><h3>Revenue trend <span class="muted">Monthly</span></h3><div class="bars">${revenue.map(([k, v]) => `<div>${esc(k)} <b style="float:right">${rupee(v)}</b></div><div class="bar"><span style="width:${Math.round((Number(v) / maxRevenue) * 100)}%"></span></div>`).join("") || `<div class="empty">No revenue yet</div>`}</div></div>
  </div>
  <div class="grid two dashboard-grid" style="margin-top:14px"><div class="card dashboard-card"><h3>Recent leads <button class="dashboard-link" data-dashboard-action="leads">See all</button></h3><div class="dashboard-recent">${recentLeads.map((l) => `<div class="dashboard-recent-row"><div><b>${esc(l.customerName || "-")}</b><div class="muted">${esc(l.area || "")}${l.area && l.phone ? " · " : ""}${l.phone ? customerPhone(l.phone) : "No details"}</div></div><span class="pill ${badge(l.leadStatus)}">${esc(l.leadStatus || "New Lead")}</span></div>`).join("") || `<div class="empty">No recent leads</div>`}</div></div><div class="card dashboard-card"><h3>Quick actions</h3><p class="muted">Jump straight into your daily workflow.</p><div class="dashboard-actions"><button class="btn primary" id="dashboardAddLead">+ Add lead</button><button class="btn" id="dashboardViewPayments">Payments</button><button class="btn" id="dashboardViewPerformance">Performance</button></div></div></div>
  <div class="card" style="margin-top:14px"><h3>Recent payments</h3>${recordTable(state.summary.recentPayments || [], ["paymentNo", "leadName", "paidAmount", "paymentDate"])}</div>`;
}

function lrmDashboardView() {
  const s = state.summary;
  const lrmCounts = state.sidebarStatusCounts || {};
  const scopedTotal = Number(lrmCounts.__total || s.totalLeads || 0);
  const scopedWon = Number(lrmCounts.Won || 0);
  const connected = state.reports.reduce((sum, r) => sum + Number(r.connectedCalls || 0), 0);
  const calls = state.reports.reduce((sum, r) => sum + Number(r.totalCalls || 0), 0);
  const conversion = scopedTotal ? Math.round((scopedWon / scopedTotal) * 100) : 0;
  const dashboardClosed = scopedWon;
  const recent = state.leads.slice(0, 5);
  const teamLead = state.user?.userType === "lrm_tl";
  return `${top(teamLead ? "LRM Team Lead Dashboard" : "LRM Dashboard", teamLead ? "Manage your team’s leads, quality and assignments." : "Your leads, calls, scheduled meetings and closures.")}
  <div class="stats">
    ${[[teamLead ? "Total Leads" : "My Leads", scopedTotal], ...(teamLead ? [["Team Members", state.lrms.filter((u) => u.userType === "lrm").length], ["Assigned Leads", s.totalAssignedLeads || 0]] : [["Assigned", s.assignedToSc || 0]]), ["Closed Leads", dashboardClosed], ["Conversion", `${conversion}%`]].map(([k, v]) => `<div class="stat"><div class="k">${k}</div><div class="v">${v || 0}</div></div>`).join("")}
  </div>${dashboardVisuals()}
  <div class="grid two" style="margin-top:14px">
  <div class="card"><h3>Recent Leads</h3>${recent.map((l) => `<div class="card" style="margin-top:8px"><b>${esc(l.customerName)}</b><div class="muted">${customerPhone(l.phone)} / ${esc(l.area)} / ${esc(l.leadStatus)}</div></div>`).join("") || `<div class="empty">No recent leads</div>`}</div>
    <div class="card"><h3>Available SC</h3>${state.scs.map((u) => `<div class="card" style="margin-top:8px"><b>${esc(u.firstName)} ${esc(u.lastName)}</b><div class="muted">${esc(u.phoneNumber)} / ${esc(u.status)}</div></div>`).join("") || `<div class="empty">No SC found</div>`}</div>
  </div>`;
}

function recordTable(rows, keys) {
  if (!rows.length) return `<div class="empty">No records found</div>`;
  return `<table><thead><tr>${keys.map((k) => `<th>${k}</th>`).join("")}</tr></thead><tbody>${rows.map((r) => `<tr>${keys.map((k) => `<td>${k.toLowerCase().includes("amount") ? rupee(r[k]) : esc(r[k])}</td>`).join("")}</tr>`).join("")}</tbody></table>`;
}

function leadHistory(id) {
  const lead = state.leads.find((l) => l._id === id);
  const quotes = state.quotes.filter((q) => String(q.leadId) === String(id));
  const payments = state.payments.filter((p) => String(p.leadId) === String(id));
  const gst = state.gst.filter((g) => String(g.leadId) === String(id));
  const body = `<div class="grid three"><div class="card"><h3>Quotations</h3>${documentCards(quotes, "quote")}</div><div class="card"><h3>Receipts</h3>${documentCards(payments, "payment")}</div><div class="card"><h3>GST Invoices</h3>${documentCards(gst, "gst")}</div></div>`;
  modal(`${lead?.customerName || "Lead"} History`, body, async () => {}, true);
  const save = document.querySelector(".modal .toolbar");
  if (save) save.remove();
  bindDocumentButtons();
  bindSendButtons();
}

async function leadDetailModal(id) {
  document.querySelectorAll(".modalback").forEach((node) => node.remove());
  let lead = state.leads.find((l) => l._id === id);
  if (!lead) return;
  // List endpoints may project fields for speed. Fetch the complete lead so
  // remarks added by an LRM, SC, or another permitted user are never omitted.
  try {
    const result = await api(`/leads/${encodeURIComponent(id)}`);
    if (result.lead) lead = result.lead;
  } catch (error) {
    // Keep the list record usable if the detail request fails.
  }
  const remarks = [lead.note, lead.remarks, lead.remark, lead.comments].filter(Boolean).join("\n");
  let remarkHistory = [];
  try { remarkHistory = (await api(`/leads/${encodeURIComponent(id)}/remarks`)).remarks || []; } catch (error) { /* legacy deployments may not expose history yet */ }
  const hasRemarks = Boolean(remarks || remarkHistory.length);
  const docs = [
    { label: "Quotes", count: state.quotes.filter((x) => leadKey(x.leadId) === id).length, type: "quote" },
    { label: "Receipts", count: state.payments.filter((x) => leadKey(x.leadId) === id).length, type: "payment" },
    { label: "GST", count: state.gst.filter((x) => leadKey(x.leadId) === id).length, type: "gst" },
  ];
  const body = `
    <div class="grid two">
      <div class="card">
        <div class="lead-head" style="align-items:flex-start">
          <div class="avatar">${esc((lead.customerName || "?").slice(0, 1).toUpperCase())}</div>
          <div>
            <div class="lead-name">${esc(lead.customerName || "-")}</div>
            <div class="lead-id">${esc(lead.leadId || "-")}</div>
            <div class="muted">${customerPhone(lead.phone)} / ${esc(lead.source || "-")}</div>
          </div>
        </div>
        <div class="grid two" style="margin-top:14px">
          <div><div class="meta-title">Lead Status</div><div><span class="pill ${badge(lead.leadStatus)}">${esc(lead.leadStatus || "-")}</span></div></div>
          <div><div class="meta-title">LRM Status</div><div><span class="pill ${badge(lead.lrmStatus)}">${esc(lead.lrmStatus || "New Lead")}</span></div></div>
          <div><div class="meta-title">Monthly Bill</div><div class="meta-value">${lead.monthlyBill ? rupee(lead.monthlyBill) : "-"}</div></div>
          <div><div class="meta-title">Phone</div><div class="meta-value">${customerPhone(lead.phone)}</div></div>
          <div><div class="meta-title">WhatsApp</div><div class="meta-value">${esc(lead.whatsappNumber || "-")}</div></div>
          <div><div class="meta-title">Email</div><div class="meta-value">${esc(lead.email || "-")}</div></div>
          <div><div class="meta-title">Address</div><div class="meta-value">${esc(lead.address || "-")}</div></div>
          <div><div class="meta-title">Area</div><div class="meta-value">${esc(lead.area || "-")}</div></div>
          <div><div class="meta-title">Locality</div><div class="meta-value">${esc(lead.locality || "-")}</div></div>
          <div><div class="meta-title">Assigned LRM</div><div class="meta-value">${esc(lead.assignedBy || lead.lrmName || "Not set")}</div></div>
          <div><div class="meta-title">Assigned SC</div><div class="meta-value">${esc(lead.assignedTo || "No SC")}</div></div>
          <div><div class="meta-title">Assignment date</div><div class="meta-value">${lead.assignedAt ? esc(new Date(lead.assignedAt).toLocaleString()) : "-"}</div></div>
          <div><div class="meta-title">Meeting</div><div class="meta-value">${esc(lead.meetingDate || "Not scheduled")}</div></div>
          <div><div class="meta-title">Time</div><div class="meta-value">${esc(lead.meetingTime || "-")}</div></div>
          <div><div class="meta-title">Meeting status</div><div class="meta-value">${esc(lead.meetingStatus || "Not scheduled")}</div></div>
          <div><div class="meta-title">Follow-up</div><div class="meta-value ${lead.followUpDate && lead.followUpDate < new Date().toISOString().slice(0, 10) ? "overdue-text" : ""}">${esc(lead.followUpDate || "Not scheduled")}${lead.followUpTime ? ` · ${esc(lead.followUpTime)}` : ""}</div></div>
        </div>
        ${hasRemarks ? `<div class="card" style="margin-top:14px;background:#faf7ff"><div class="meta-title">Remarks / Notes</div>${remarks ? `<div class="meta-value" style="white-space:pre-wrap">${esc(remarks)}</div>` : ""}${remarkHistory.length ? `<div style="margin-top:10px;border-top:1px solid #e5deef;padding-top:8px">${remarkHistory.map((item) => `<div style="margin-top:8px"><div class="muted"><b>${esc(item.actor || "User")}</b> · ${esc(new Date(item.createdAt).toLocaleString())}</div><div class="meta-value" style="white-space:pre-wrap;margin-top:3px">${esc(item.note || "")}</div></div>`).join("")}</div>` : `<div class="muted" style="margin-top:8px">Updated ${esc(new Date(lead.updatedAt).toLocaleString())}</div>`}</div>` : `<div class="card" style="margin-top:14px;background:#faf7ff"><div class="meta-title">Remarks / Notes</div><div class="muted">No remarks added yet.</div></div>`}
      </div>
      <div class="card">
        <h3>Lead Documents</h3>
        <div class="grid" style="gap:10px">
          ${docs.map((d) => `<div class="mini-stat"><span class="k">${d.label}</span><b>${d.count}</b><div class="toolbar" style="margin-top:8px"><button class="btn blue" data-open-doc="${d.type}">${icon("view")} View</button></div></div>`).join("")}
        </div>
      </div>
    </div>
  `;
  const host = infoModal("Lead Details", body);
  host.querySelectorAll("[data-open-doc]").forEach((b) => b.onclick = () => {
    host.remove();
    const type = b.dataset.openDoc;
    if (type === "quote") openQuote(id);
    if (type === "payment") openPayment(id);
    if (type === "gst") openGst(id);
  });
}

function leadRows(rows = state.leads) {
  const showLrm = isAdmin() || state.user?.userType === "lrm_tl";
  const isoToday = new Date().toISOString().slice(0, 10);
  const followUpOverdue = (lead) => Boolean(lead.followUpDate && lead.followUpDate < isoToday && !(lead.meetingDate === lead.followUpDate && String(lead.meetingStatus || "").toLowerCase() === "done"));
  const lrmName = (lead) => {
    const assignedId = lead.lrmAssignedToUserId || lead.assignedByUserId;
    const assigned = state.lrms.find((u) => String(u._id) === String(assignedId));
    if (assigned) return `${assigned.firstName || ""} ${assigned.lastName || ""}`.trim();
    if (String(assignedId || "") === String(state.user?._id || "")) return `${state.user.firstName || ""} ${state.user.lastName || ""}`.trim();
    return lead.assignedBy || "No LRM";
  };
  const docButtons = (id) => canManageCommercialDocs() ? `
        <button class="btn icon-btn primary" title="Quote" aria-label="Quote" data-quote="${id}">${icon("quote")}</button>
        ${state.user?.userType === "lrm_tl" ? "" : `<button class="btn icon-btn green" title="Receipt" aria-label="Receipt" data-pay="${id}">${icon("payment")}</button>`}
        ${isAdmin() ? `<button class="btn icon-btn" title="GST" aria-label="GST" data-gst="${id}">${icon("gst")}</button>` : ""}` : "";
  const contactButtons = (lead) => !isAdmin() && state.user?.userType !== "lrm_tl" ? `<a class="btn compact" href="tel:${esc(lead.phone || "")}">Call</a><a class="btn compact green" target="_blank" rel="noreferrer" href="https://wa.me/${esc(String(lead.whatsappNumber || lead.phone || "").replace(/\D/g, ""))}">WhatsApp</a>` : "";
  return `<div class="lead-table-wrap"><table class="lead-table"><thead><tr><th class="serial">#</th><th>Lead ID</th><th>Customer Name</th><th>Customer Phone</th><th>Assigned SC</th>${showLrm ? "<th>Assigned LRM</th>" : ""}<th>Lead Status</th><th>Meeting Date</th><th>Follow-up Date</th><th>LRM Status</th><th>Actions</th></tr></thead><tbody>${rows.map((l, index) => `<tr data-lead-open="${l._id}" role="button" tabindex="0" class="${followUpOverdue(l) ? "follow-up-overdue" : ""}"><td class="serial">${index + 1}</td><td><b>${esc(l.leadId || "-")}</b><small>${esc(l.source || "")}</small></td><td class="lead-cell"><b>${esc(l.customerName || "-")}</b><small>${esc([l.address, l.area, l.locality].filter(Boolean).join(", ") || "")}</small></td><td class="phone-cell">${customerPhone(l.phone)}${l.whatsappNumber ? `<small>WA ${esc(l.whatsappNumber)}</small>` : ""}</td><td>${esc(l.assignedTo || "No SC")}</td>${showLrm ? `<td>${esc(lrmName(l))}</td>` : ""}<td class="status-cell"><span class="pill ${badge(l.leadStatus)}">${esc(l.leadStatus || "New Lead")}</span></td><td>${esc(l.meetingDate || "-")}<small>${esc(l.meetingTime || "")}</small></td><td class="${followUpOverdue(l) ? "overdue-cell" : ""}">${esc(l.followUpDate || "-")}${followUpOverdue(l) ? `<small>Overdue</small>` : ""}</td><td class="status-cell"><span class="pill ${badge(l.lrmStatus)}">${esc(l.lrmStatus || "New Lead")}</span></td><td class="actions-cell"><div class="actions-row"><button class="btn icon-btn" title="Edit" aria-label="Edit" data-edit="${l._id}">${icon("edit")}</button><button class="btn icon-btn blue" title="Assign" aria-label="Assign" data-assign="${l._id}">${icon("assign")}</button><button class="btn icon-btn" title="History" aria-label="History" data-history="${l._id}">${icon("history")}</button>${contactButtons(l)}${docButtons(l._id)}</div></td></tr>`).join("")}</tbody></table></div>`;
}

function leadsView() {
  if ((state.user?.userType === "lrm_tl" && !["lead-management", "fresh-leads"].includes(state.view)) || (isAdmin() && state.view === "lrm-management")) return lrmTeamLeadLeadsView();
  const f = state.leadFilters;
  // The backend scopes Fresh Leads to this LRM/team and filters out SC-owned
  // leads. Do not require the LRM fields to be empty here: these leads are
  // expected to already belong to an LRM.
  const leadPool = state.leads;
  // Search, filters, authorization, and pagination are applied by the API.
  // Do not re-filter the current page on the client.
  const filtered = leadPool;
  const won = filtered.filter((l) => l.leadStatus === "Won").length;
  const follow = filtered.filter((l) => l.leadStatus === "Follow Up").length;
  const meetings = filtered.filter((l) => l.meetingDate).length;
  const unassigned = filtered.filter((l) => !l.assignedToUserId).length;
  const visibleLeads = filtered;
  const leadTotal = Number(state.lrmLeadPagination?.total ?? filtered.length);
  const select = (name, value, options, label) => `<div class="field"><label>${label}</label><select data-lead-filter="${name}"><option value="">All ${label}</option>${options.map((x) => `<option value="${esc(x.value || x)}" ${String(value) === String(x.value || x) ? "selected" : ""}>${esc(x.label || x)}</option>`).join("")}</select></div>`;
  const activeFilters = Object.values(f).some(Boolean);
  const leadActions = state.user?.userType === "lrm" ? `<button class="btn primary" id="addLead">Add Lead</button>` : `<button class="btn" id="downloadLeadSample">Download sample</button><button class="btn" id="importLeads">Import leads</button><button class="btn primary" id="addLead">Add Lead</button>`;
  return `${top(state.view === "fresh-leads" ? "Fresh Leads" : "Lead Management", state.view === "fresh-leads" ? "Unassigned leads ready for assignment." : "Create, assign, update status, schedule follow-ups and generate records.", leadActions)}
  <div class="lead-filters">
    <div class="mini-stat"><span class="k">Won</span><b>${won}</b></div>
    <div class="mini-stat"><span class="k">Follow Ups</span><b>${follow}</b></div>
    <div class="mini-stat"><span class="k">Meetings</span><b>${meetings}</b></div>
    <div class="mini-stat"><span class="k">Unassigned SC</span><b>${unassigned}</b></div>
  </div>
   <details class="card lead-filter-card" ${activeFilters ? "open" : ""}><summary><span>Lead filters${activeFilters ? " · Active" : ""}</span><span class="muted">${leadTotal} matching leads</span></summary><div class="lead-filter-body"><div class="lead-filters" style="margin:0"><div class="field"><label>Search leads</label><input data-lead-filter="q" value="${esc(f.q)}" placeholder="Name, phone, ID, email, area..."></div>${select("leadStatus", f.leadStatus, leadStatuses, "Status")}${select("source", f.source, ["Website","Social Media","Field Visit","Import"], "Source")}${select("assignedToUserId", f.assignedToUserId, state.scs.map((u) => ({ value:u._id, label:`${u.firstName} ${u.lastName}` })), "Consultant")}${select("assignedByUserId", f.assignedByUserId, state.lrms.map((u) => ({ value:u._id, label:`${u.firstName} ${u.lastName}` })), "LRM") }<div class="field"><label>Meeting</label><select data-lead-filter="meeting"><option value="">All meetings</option><option value="scheduled" ${f.meeting === "scheduled" ? "selected" : ""}>Scheduled</option><option value="done" ${f.meeting === "done" ? "selected" : ""}>Meeting Done</option></select></div><div class="field"><label>Meeting date from</label><input type="date" data-lead-filter="meetingDateFrom" value="${f.meetingDateFrom}"></div><div class="field"><label>Meeting date to</label><input type="date" data-lead-filter="meetingDateTo" value="${f.meetingDateTo}"></div><div class="field"><label>Follow-up from</label><input type="date" data-lead-filter="followUpDateFrom" value="${f.followUpDateFrom}"></div><div class="field"><label>Follow-up to</label><input type="date" data-lead-filter="followUpDateTo" value="${f.followUpDateTo}"></div></div><div class="toolbar" style="margin-bottom:0"><span class="muted">Use filters to narrow the list</span>${activeFilters ? `<button class="btn compact" id="clearLeadFilters">Clear filters</button>` : ""}</div></div></details>
  ${pager("leads", leadTotal)}
  <div class="lead-board">${leadRows(visibleLeads) || `<div class="empty">No leads found</div>`}</div>
  ${pager("leads", leadTotal)}`;
}

function lrmTeamLeadLeadsView() {
  const statuses = ["Call Back", "Hot", "Average", "Cold", "Junk", "Won", "Follow Up", "Installed plant"];
  const selected = new Set(state.selectedLrmLeadIds);
  const filter = state.lrmLeadFilter || { q: "", status: "", assignment: "unassigned", lrmId: "" };
  const q = String(filter.q || "").toLowerCase();
  const rows = state.leads.slice().sort((a, b) => new Date(b.createdAt || 0) - new Date(a.createdAt || 0));
  const allVisibleSelected = rows.length > 0 && rows.every((lead) => selected.has(String(lead._id)));
  const isoToday = new Date().toISOString().slice(0, 10);
  const cards = `<div class="lead-table-wrap"><table class="lead-table"><thead><tr><th class="check-cell"></th><th class="serial">#</th><th>Lead ID</th><th>Customer Name</th><th>Customer Phone</th><th>Assigned SC</th><th>Assigned LRM</th><th>Lead Status</th><th>Meeting Date</th><th>Follow-up Date</th><th>LRM Status</th></tr></thead><tbody>${rows.map((l, index) => { const ownerId = l.lrmAssignedToUserId || l.assignedByUserId; const owner = state.lrms.find((u) => String(u._id) === String(ownerId)); const overdue = Boolean(l.followUpDate && l.followUpDate < isoToday && !(l.meetingDate === l.followUpDate && String(l.meetingStatus || "").toLowerCase() === "done")); return `<tr data-lead-open="${l._id}" role="button" tabindex="0" class="${overdue ? "follow-up-overdue" : ""}"><td class="check-cell"><input type="checkbox" data-lrm-select="${l._id}" ${selected.has(String(l._id)) ? "checked" : ""}></td><td class="serial">${index + 1}</td><td><b>${esc(l.leadId || "-")}</b><small>${esc(l.source || "")}</small></td><td class="lead-cell"><b>${esc(l.customerName || "-")}</b><small>${esc(l.area || l.locality || "")}</small></td><td class="phone-cell">${customerPhone(l.phone)}${l.whatsappNumber ? `<small>WA ${esc(l.whatsappNumber)}</small>` : ""}</td><td>${esc(l.assignedTo || "No SC")}</td><td>${esc(owner ? `${owner.firstName} ${owner.lastName}` : "Unassigned")}</td><td><span class="pill ${badge(l.leadStatus || "New Lead")}">${esc(l.leadStatus || "New Lead")}</span></td><td>${esc(l.meetingDate || "-")}<small>${esc(l.meetingTime || "")}</small></td><td class="${overdue ? "overdue-cell" : ""}">${esc(l.followUpDate || "-")}${overdue ? "<small>Overdue</small>" : ""}</td><td><span class="pill ${badge(l.lrmStatus || "New Lead")}">${esc(l.lrmStatus || "New Lead")}</span></td></tr>`; }).join("")}</tbody></table></div>`;
  const tab = (label, assignment = "", status = "") => label === "All Leads" ? "" : `<button type="button" class="btn lrm-view-btn ${filter.assignment === assignment && filter.status === status && !filter.lrmId ? "primary active" : ""}" style="backdrop-filter:blur(8px)" data-lrm-tab="${assignment}" data-lrm-tab-status="${status}">${label}</button>${label === "New Leads (unassigned)" ? `<label class="btn" style="display:inline-flex;align-items:center;gap:6px"><input type="checkbox" data-lrm-select-all ${allVisibleSelected ? "checked" : ""}> Select all</label>` : ""}`;
  const page = Number(state.lrmLeadPagination?.page || 1); const pages = Number(state.lrmLeadPagination?.pages || 1);
  return `${top("LRM Lead Management", "All LRM lead statuses are loaded with the leads; use the buckets below to filter them.", `<button type="button" class="btn primary" id="assignSelectedLrm" ${selected.size ? "" : "disabled"}>Assign ${selected.size || ""} selected</button>`)}<div class="toolbar lrm-lead-toolbar"><b>Lead views</b>${tab("New Leads (unassigned)", "unassigned")}${statuses.map((s) => `<button type="button" class="btn ${filter.status === s ? "primary" : ""}" data-lrm-tab-status="${s}">${s === "New Lead" ? "New Lead (quality)" : s}</button>`).join("")}<select id="lrmLeadOwner"><option value="">Leads by LRM</option>${state.lrms.filter((u) => u.userType === "lrm").map((u) => `<option value="${u._id}" ${String(filter.lrmId) === String(u._id) ? "selected" : ""}>${esc(u.firstName)} ${esc(u.lastName)}</option>`).join("")}</select>${tab("Assigned Leads", "assigned")}${tab("All Leads")}</div><div class="card"><div class="field"><label>Search leads</label><input id="lrmLeadSearch" value="${esc(filter.q)}" placeholder="Name, phone, lead ID..."></div></div><div class="toolbar"><b>${rows.length}</b><span class="muted">leads loaded · ${selected.size} selected${state.lrmLeadPagination?.total ? ` · ${state.lrmLeadPagination.total} total` : ""}</span></div><div class="lead-board">${cards || `<div class="empty">No leads found in this category.</div>`}</div><div class="toolbar" style="justify-content:center"><button type="button" class="btn" data-lrm-page="${page - 1}" ${page <= 1 ? "disabled" : ""}>Previous</button><span class="muted">Page ${page} of ${pages}</span><button type="button" class="btn" data-lrm-page="${page + 1}" ${page >= pages ? "disabled" : ""}>Next</button></div>`;
}

function leadForm(lead = {}) {
  const showAssignedBy = isAdmin() || state.user?.userType === "lrm_tl";
  const lrmUsers = state.lrms.filter((u) => u.userType === "lrm");
  // Keep the dropdown driven by the canonical SC list, but fall back to the
  // loaded team list if the dedicated /users/scs response was unavailable.
  const scUsers = (state.scs.length ? state.scs : state.users.filter((u) => u.userType === "sc"));
  const legacyAssignedName = String(lead.assignedTo || "").trim().toLowerCase();
  const selectedSc = lead.assignedToUserId || scUsers.find((u) => `${u.firstName} ${u.lastName}`.trim().toLowerCase() === legacyAssignedName)?._id || "";
  const scOptions = scUsers.map((u) => `<option value="${u._id}" ${String(selectedSc) === String(u._id) ? "selected" : ""}>${esc(`${u.firstName} ${u.lastName}`.trim())}</option>`).join("");
  const assigneeFields = `<div class="field"><label>Assigned By (LRM)</label>${showAssignedBy ? `<select name="assignedByUserId" required><option value="">Select LRM</option>${lrmUsers.map((u) => `<option value="${u._id}" ${String(lead.assignedByUserId || "") === String(u._id) ? "selected" : ""}>${esc(u.firstName)} ${esc(u.lastName)}</option>`).join("")}</select>${!lrmUsers.length ? `<small class="muted">No LRMs are currently assigned to this team.</small>` : ""}` : `<input value="${esc(`${state.user?.firstName || ""} ${state.user?.lastName || ""}`.trim())}" disabled>`}</div><div class="field"><label>Assigned To (SC optional)</label><select name="assignedToUserId"><option value="">No SC yet</option>${scOptions}</select>${!scUsers.length ? `<small class="muted">No SC users are currently available. Add or activate an SC from Team Management.</small>` : ""}</div>`;
  return `<div class="grid two">
    <div class="field"><label>Name</label><input name="customerName" required value="${esc(lead.customerName)}"></div><div class="field"><label>Phone</label><input name="phone" required value="${esc(lead.phone)}"></div>
    <div class="field"><label>WhatsApp Number</label><input name="whatsappNumber" value="${esc(lead.whatsappNumber)}"></div><div class="field"><label>Email</label><input type="email" name="email" value="${esc(lead.email)}"></div>
    <div class="field"><label>Address</label><input name="address" value="${esc(lead.address)}"></div><div class="field"><label>Area</label><input name="area" value="${esc(lead.area)}"></div><div class="field"><label>Locality</label><input name="locality" value="${esc(lead.locality)}"></div>
    ${assigneeFields}
    <div class="field"><label>Monthly Bill</label><input type="number" name="monthlyBill" value="${lead.monthlyBill || ""}"></div><div class="field"><label>Source</label><select name="source">${["Website", "Social Media", "Field Visit", "Import"].map((x) => `<option ${lead.source === x ? "selected" : ""}>${x}</option>`).join("")}</select></div>
    <div class="field"><label>Main Lead Status</label><select name="leadStatus">${leadStatuses.map((x) => `<option ${lead.leadStatus === x ? "selected" : ""}>${x}</option>`).join("")}</select></div><div class="field"><label>LRM Lead Status</label><select name="lrmStatus">${lrmLeadStatuses.map((x) => `<option ${String(lead.lrmStatus || "New Lead") === x ? "selected" : ""}>${x}</option>`).join("")}</select></div><div class="field"><label>Follow-up Date</label><input type="date" name="followUpDate" value="${esc(lead.followUpDate)}"></div>
    <div class="field"><label>Meeting Date</label><input type="date" name="meetingDate" value="${esc(lead.meetingDate)}"></div><div class="field"><label>Meeting Time</label><input type="time" name="meetingTime" value="${esc(lead.meetingTime)}"></div>
    <div class="field" style="grid-column:1/-1"><label>Notes</label><textarea name="note">${esc(lead.note)}</textarea></div></div>`;
}

function teamView() {
  return `${top("Team Management", "Manage LRM team leads, LRMs and SCs.", `<button class="btn primary" id="addUser">Add Team Member</button>`)}
  <div class="card"><table><thead><tr><th>Name</th><th>Contact</th><th>Role</th><th>Status</th><th>Action</th></tr></thead><tbody>${state.users.map((u) => `<tr><td><b>${esc(u.firstName)} ${esc(u.lastName)}</b><br>${esc(u.email)}</td><td>${esc(u.phoneNumber)}</td><td><span class="pill ${u.userType === "lrm" ? "porange" : "pblue"}">${u.userType}</span></td><td><span class="pill ${badge(u.status)}">${u.status}</span></td><td><button class="btn" data-user="${u._id}">Edit</button></td></tr>`).join("")}</tbody></table></div>`;
}

function userForm(u = {}) {
  const reportsTo = `<div class="field" id="reportsToField" style="${u.userType === "lrm" ? "" : "display:none"}"><label>Reports to (LRM Team Lead)</label><select name="reportsToUserId"><option value="">None</option>${state.users.filter((x) => x.userType === "lrm_tl").map((x) => `<option value="${x._id}" ${String(u.reportsToUserId || "") === String(x._id) ? "selected" : ""}>${esc(x.firstName)} ${esc(x.lastName)}</option>`).join("")}</select></div>`;
  return `<div class="grid two"><div class="field"><label>First Name</label><input name="firstName" required value="${esc(u.firstName)}"></div><div class="field"><label>Last Name</label><input name="lastName" required value="${esc(u.lastName)}"></div><div class="field"><label>Phone</label><input name="phoneNumber" required value="${esc(u.phoneNumber)}"></div><div class="field"><label>Email</label><input name="email" required value="${esc(u.email)}"></div><div class="field"><label>Password</label><input type="password" name="password"></div><div class="field"><label>Role</label><select name="userType"><option value="lrm_tl" ${u.userType === "lrm_tl" ? "selected" : ""}>LRM Team Lead</option><option value="lrm" ${u.userType === "lrm" ? "selected" : ""}>LRM</option><option value="sc" ${u.userType === "sc" ? "selected" : ""}>SC</option><option value="maintenance_cleaning_partner" ${u.userType === "maintenance_cleaning_partner" ? "selected" : ""}>Maintenance & Cleaning Partner</option></select></div>${reportsTo}<div class="field"><label>Status</label><select name="status">${["active", "inactive", "blocked"].map((x) => `<option ${u.status === x ? "selected" : ""}>${x}</option>`).join("")}</select></div></div>`;
}

function configView() {
  const page = configPages[state.configPage] || configPages["system-sizes"];
  const rows = state.configs.filter((c) => c.type === page.type);
  return `${top("Configuration", "Each configuration master has its own page, fields and backend schema.", `<button class="btn primary" id="addConfig">Add ${page.label}</button>`)}
  <div class="subnav">${Object.entries(configPages).map(([key, cfg]) => `<button class="${state.configPage === key ? "active" : ""}" data-config-page="${key}">${cfg.label}</button>`).join("")}</div>
  <div class="card" style="overflow:auto"><h3>${page.label}</h3>${configTable(state.configPage, rows)}</div>`;
}

function plantsView() {
  return `${top("Plant Locations", "Manage installed customer plants and their map coordinates.", `<button class="btn primary" id="addPlant">Add Plant</button>`)}<div class="card" style="overflow:auto"><table><thead><tr><th>Customer</th><th>Phone</th><th>Coordinates</th><th>Location</th><th>Action</th></tr></thead><tbody>${state.plants.map((p) => { const l = p.leadId || {}; return `<tr><td><b>${esc(l.customerName || "-")}</b></td><td>${customerPhone(l.phone)}</td><td>${Number(p.latitude).toFixed(6)}, ${Number(p.longitude).toFixed(6)}</td><td>${esc(p.locationLabel || "-")}</td><td><button class="btn" data-edit-plant="${p._id}">Edit</button> <button class="btn danger" data-delete-plant="${p._id}">Delete</button></td></tr>`; }).join("") || `<tr><td colspan="5"><div class="empty">No plant locations yet.</div></td></tr>`}</tbody></table></div>`;
}

function plantForm(plant = {}) {
  const selected = plant.leadId?._id || plant.leadId || "";
  const options = state.leads.map((l) => `<option value="${l._id}" data-customer-search="${esc(`${l.customerName || ""} ${l.phone || ""} ${l.email || ""}`.toLowerCase())}" ${String(selected) === String(l._id) ? "selected" : ""}>${esc(l.customerName)} - ${esc(l.phone)}${l.email ? ` - ${esc(l.email)}` : ""}</option>`).join("");
  return `<div class="grid"><div class="field"><label>Search customer by name, phone or email</label><input type="search" data-plant-customer-search placeholder="Type customer name, phone or email..." autocomplete="off"><select name="leadId" data-plant-customer-select required ${selected ? "disabled" : ""}><option value="">Select customer</option>${options}</select>${selected ? `<input type="hidden" name="leadId" value="${selected}">` : ""}<small class="muted" data-plant-customer-count>${state.leads.length} customers available</small></div><div class="grid two"><div class="field"><label>Latitude</label><input name="latitude" type="number" step="any" required value="${esc(plant.latitude)}"></div><div class="field"><label>Longitude</label><input name="longitude" type="number" step="any" required value="${esc(plant.longitude)}"></div></div><div class="field"><label>Location label</label><input name="locationLabel" value="${esc(plant.locationLabel)}" placeholder="Rooftop plant"></div></div>`;
}

function configTable(pageKey, rows) {
  const fields = configPages[pageKey].fields;
  if (!rows.length) return `<div class="empty">No ${configPages[pageKey].label} records</div>`;
  return `<table><thead><tr>${fields.map((f) => `<th>${fieldLabel(f)}</th>`).join("")}<th>Action</th></tr></thead><tbody>${rows.map((r) => `<tr>${fields.map((f) => `<td>${f === "status" ? `<span class="pill ${badge(r.status)}">${r.status}</span>` : valueForField(r, f)}</td>`).join("")}<td><button class="btn" data-config="${r._id}">Edit</button></td></tr>`).join("")}</tbody></table>`;
}

function fieldLabel(field) {
  return ({ name: "Name", sizeKw: "System Size (kW)", systemPrice: "System Price", watt: "Watt", gstPercent: "GST %", centralSubsidy: "Central Subsidy", upnedaSubsidy: "UPNEDA Subsidy", status: "Status" })[field] || field;
}

function valueForField(row, field) {
  if (["systemPrice", "centralSubsidy", "upnedaSubsidy"].includes(field)) return rupee(row[field]);
  if (field === "watt") return `${Number(row[field] || 0)} W`;
  return esc(row[field]);
}

function configForm(pageKey, c = {}) {
  const fields = configPages[pageKey].fields;
  return `<div class="grid two">${fields.map((field) => {
    if (field === "status") return `<div class="field"><label>Status</label><select name="status"><option ${c.status === "active" ? "selected" : ""}>active</option><option ${c.status === "inactive" ? "selected" : ""}>inactive</option></select></div>`;
    const type = ["sizeKw", "systemPrice", "watt", "gstPercent", "centralSubsidy", "upnedaSubsidy"].includes(field) ? "number" : "text";
    const step = field === "sizeKw" ? ` step="any"` : field === "gstPercent" ? ` step="0.01"` : "";
    return `<div class="field"><label>${fieldLabel(field)}</label><input name="${field}" type="${type}"${step} ${field === "name" ? "required" : ""} value="${esc(c[field])}"></div>`;
  }).join("")}</div>`;
}

function performanceView() {
  if (state.user?.userType === "lrm_tl") return lrmPerformanceView();
  const title = isAdmin() ? "Team Performance" : "My Performance";
  const subtitle = isAdmin() ? "Separate pages for SC and LRM performance, each with current-month meeting and closure metrics." : "Your current-month LRM call performance, meetings done and orders closed.";
  const mode = state.perfMode || "tiles";
  const controls = `${performanceMonthControls()}${isAdmin() ? `<div class="subnav"><button class="${mode === "tiles" ? "active" : ""}" data-perf-mode="tiles">Tiles</button><button class="${mode === "table" ? "active" : ""}" data-perf-mode="table">Table</button></div>` : ""}`;
  return `${top(title, subtitle, controls)}
  <div class="subnav">${isAdmin() ? `<button class="${state.view === "performance-sc" ? "active" : ""}" data-view="performance-sc">SC Performance</button><button class="${state.view === "performance-lrm" ? "active" : ""}" data-view="performance-lrm">LRM Performance</button>` : ""}</div>
  ${isAdmin() ? performanceShell() : lrmPerformanceShell()}`;
}

function performanceMonthControls() {
  return `<div class="toolbar"><button class="btn ${state.performancePeriod === "all" ? "primary" : ""}" data-performance-period="all">All Time</button><button class="btn ${state.performancePeriod === "month" && state.performanceMonth === new Date().toISOString().slice(0, 7) ? "primary" : ""}" data-performance-period="this">This Month</button><button class="btn ${state.performancePeriod === "month" && state.performanceMonth !== new Date().toISOString().slice(0, 7) ? "primary" : ""}" data-performance-period="last">Last Month</button><label style="font-size:11px;font-weight:800">Month <input type="month" id="performanceMonth" value="${esc(state.performanceMonth || new Date().toISOString().slice(0, 7))}"></label><button class="btn primary" id="searchPerformance">Apply</button></div>`;
}

function performanceShell() {
  const scRows = state.performance.sc || [];
  const lrmRows = state.performance.lrm || [];
  const mode = state.perfMode || "tiles";
  const scView = mode === "tiles"
    ? performanceTiles(scRows, ["totalAssigned", "meetingsDone", "ordersClosed", "conversionPercentage"], "sc")
    : performanceTable(scRows, ["name", "totalAssigned", "meetingsDone", "ordersClosed", "conversionPercentage"]);
  const lrmView = mode === "tiles"
    ? performanceTiles(lrmRows, ["totalCalls", "connectedCalls", "meetingsScheduled", "meetingsDone", "ordersClosed", "conversionPercentage"], "lrm")
    : performanceTable(lrmRows, ["name", "totalCalls", "connectedCalls", "meetingsScheduled", "meetingsDone", "ordersClosed", "conversionPercentage"]);
  return `<div class="grid two"><div class="card"><h3>SC Performance</h3>${scView}</div><div class="card"><h3>LRM Performance</h3>${lrmView}</div></div>`;
}

function lrmPerformanceShell() {
  const rows = state.performance.lrm || [];
  const row = rows.find((x) => String(x.userId || "") === String(state.user?._id || "")) || rows[0];
  if (!row) return `<div class="card"><div class="empty">No performance data yet. Add a day-end report to start tracking your performance.</div></div>`;
  return `<div class="card" style="padding:22px;border-radius:16px;background:linear-gradient(145deg,#fff 0%,#faf7ff 100%);box-shadow:0 14px 32px rgba(76,17,143,.10)"><div style="display:flex;justify-content:space-between;align-items:flex-start;gap:16px;flex-wrap:wrap"><div><h3 style="margin:0 0 7px;font-size:18px">${esc(row.name || `${state.user?.firstName || ""} ${state.user?.lastName || ""}`.trim() || "My Performance")}</h3><div class="muted">Your assigned leads and submitted day-end reports</div></div><span class="pill pblue" style="padding:7px 11px;font-size:12px">${row.conversionPercentage || 0}% conversion</span></div><div style="display:grid;grid-template-columns:repeat(5,minmax(105px,1fr));gap:10px;margin-top:20px">${[["Total Calls", row.totalCalls, "#4c118f"], ["Connected", row.connectedCalls, "#2d8cff"], ["Meetings Scheduled", row.meetingsScheduled, "#f5a623"], ["Meetings Done", row.meetingsDone, "#8fa57f"], ["Orders Closed", row.ordersClosed, "#1c9a63"]].map(([label, value, color]) => `<div style="padding:14px 12px;border:1px solid #e5deef;border-radius:12px;background:rgba(255,255,255,.82);border-top:4px solid ${color};box-shadow:0 5px 14px rgba(76,17,143,.06)"><b style="display:block;font-size:24px;color:${color};line-height:1.1">${value || 0}</b><span style="display:block;margin-top:7px;font-size:11px;color:#6c6675;font-weight:800">${label}</span></div>`).join("")}</div></div>`;
}

function scPerformanceView() {
  const rows = state.performance.sc || [];
  const mode = state.perfMode || "tiles";
  return `${top("SC Performance", "Performance for the selected month: meetings done and orders closed.", `${performanceMonthControls()}<div class="subnav"><button class="${mode === "tiles" ? "active" : ""}" data-perf-mode="tiles">Tiles</button><button class="${mode === "table" ? "active" : ""}" data-perf-mode="table">Table</button></div>`) }
  ${mode === "tiles" ? performanceTiles(rows, ["totalAssigned", "meetingsDone", "ordersClosed", "conversionPercentage"], "sc") : performanceTable(rows, ["name", "totalAssigned", "meetingsDone", "ordersClosed", "conversionPercentage"])}`;
}

function lrmPerformanceView() {
  const rows = state.performance.lrm || [];
  const mode = state.perfMode || "tiles";
  const title = state.user?.userType === "lrm_tl" ? "Team Performance" : "LRM Performance";
  const subtitle = state.user?.userType === "lrm_tl" ? "Current-month performance of you and all LRMs assigned to your team." : "Current-month LRM performance with meetings done and orders closed.";
  return `${top(title, subtitle, `${performanceMonthControls()}<div class="subnav"><button class="${mode === "tiles" ? "active" : ""}" data-perf-mode="tiles">Tiles</button><button class="${mode === "table" ? "active" : ""}" data-perf-mode="table">Table</button></div>`) }
  ${mode === "tiles" ? performanceTiles(rows, ["totalCalls", "connectedCalls", "meetingsScheduled", "meetingsDone", "ordersClosed", "conversionPercentage"], "lrm") : performanceTable(rows, ["name", "totalCalls", "connectedCalls", "meetingsScheduled", "meetingsDone", "ordersClosed", "conversionPercentage"])}`;
}

async function loadReportsForDate() {
  const date = state.reportDateFilter || new Date().toISOString().slice(0, 10);
  try { const data = await api(`/activities/daily-reports?reportDate=${encodeURIComponent(date)}`); state.reports = data.reports || []; render(); } catch (e) { toast(e.message); }
}

function reportView() {
  const date = state.reportDateFilter || new Date().toISOString().slice(0, 10);
  const reports = state.reports.filter((r) => r.reportDate === date && (state.user?.userType !== "lrm" || String(r.lrmUserId || "") === String(state.user?._id || "")));
  const personal = state.user?.userType === "lrm";
  const sum = reports.reduce((a, r) => ({ totalCalls: a.totalCalls + Number(r.totalCalls || 0), connectedCalls: a.connectedCalls + Number(r.connectedCalls || 0), meetingsScheduled: a.meetingsScheduled + Number(r.meetingsScheduled || 0), meetingsDone: a.meetingsDone + Number(r.meetingsDone || 0), ordersClosed: a.ordersClosed + Number(r.ordersClosed || 0) }), { totalCalls: 0, connectedCalls: 0, meetingsScheduled: 0, meetingsDone: 0, ordersClosed: 0 });
  return `${top("Reports", personal ? "Submit and review your personal day-by-day report." : "Submit your report and review your LRM team day by day.", `<button class="btn primary" id="addReport">Submit Report</button>`)}<div class="card"><div class="toolbar" style="margin:0"><div class="field"><label>Select report date</label><input type="date" id="reportDateFilter" value="${esc(date)}"></div><button class="btn primary" id="searchReports">Search</button></div><div class="muted" style="margin-top:8px">Selected date: ${esc(date)}</div></div><div class="stats">${[[personal ? "My report" : "LRMs reported", reports.length], ["Total calls", sum.totalCalls], ["Connected", sum.connectedCalls], ["Meetings", sum.meetingsScheduled], ["Closed", sum.ordersClosed]].map(([k,v]) => `<div class="stat"><div class="k">${k}</div><div class="v">${v}</div></div>`).join("")}</div><div class="card"><h3>${personal ? "My report" : `LRM reports for ${esc(date)}`}</h3>${recordTable(reports, ["reportDate", "lrmName", "totalCalls", "connectedCalls", "meetingsScheduled", "meetingsDone", "ordersClosed", "note"])}</div>`;
}

function reportForm(r = {}) {
  return `<div class="grid two">
    <div class="field"><label>Date</label><input type="date" name="reportDate" value="${esc(r.reportDate || new Date().toISOString().slice(0,10))}"></div>
    <div class="field"><label>Total Calls</label><input type="number" name="totalCalls" value="${r.totalCalls || ""}"></div>
    <div class="field"><label>Connected Calls</label><input type="number" name="connectedCalls" value="${r.connectedCalls || ""}"></div>
    <div class="field" style="grid-column:1/-1"><small class="muted">Meetings scheduled/done and orders closed are calculated automatically from lead assignments, meeting status, and Won status.</small></div>
    <div class="field" style="grid-column:1/-1"><label>Note</label><textarea name="note">${esc(r.note || "")}</textarea></div>
  </div>`;
}

function recordsView() {
  return `${top("Records", "Quotation, payment receipt, GST invoice and meeting history.")}
  <div class="grid three"><div class="card"><h3>Quotations</h3>${documentCards(state.quotes, "quote")}</div><div class="card"><h3>Payment Receipts</h3>${documentCards(state.payments, "payment")}</div><div class="card"><h3>GST Invoices</h3>${documentCards(state.gst, "gst")}</div></div>`;
}

function documentCards(rows, type) {
  if (!rows.length) return `<div class="empty">No records found</div>`;
  const visibleRows = pageRows(rows, type);
  return `${pager(type, rows.length)}<div class="doc-board">${visibleRows.map((r, index) => {
    const lead = state.leads.find((l) => leadKey(l._id) === leadKey(r.leadId));
    r = { ...r, email: r.email || lead?.email || "", whatsappNumber: r.whatsappNumber || lead?.whatsappNumber || "", phone: r.phone || lead?.phone || "" };
    const no = r.quoteNo || r.paymentNo || r.invoiceNo;
    const amount = type === "quote" ? r.netEffectivePrice : type === "payment" ? r.paidAmount : Number(r.taxableAmount || 0) + Number(r.cgst || 0) + Number(r.sgst || 0) + Number(r.igst || 0);
    const date = type === "payment" ? r.paymentDate || r.createdAt : r.createdAt;
    const fields = type === "quote"
      ? [["Lead", r.leadName], ["System Size", r.systemSize || "-"], ["Panel", r.panel || "-"], ["Date", fmtDocDate(date)]]
      : type === "payment"
        ? [["Lead", r.leadName], ["Mode", r.paymentMode || "-"], ["Balance Due", rupee(r.remainingAmount)], ["Date", fmtDocDate(date)]]
        : [["Lead", r.leadName], ["Taxable", rupee(r.taxableAmount)], ["GST", rupee(Number(r.cgst || 0) + Number(r.sgst || 0) + Number(r.igst || 0))], ["Date", fmtDocDate(date)]];
    return `<div class="doc-card ${index === 0 ? "latest" : ""}"><div class="doc-head"><div class="doc-title"><div class="doc-icon">${type === "quote" ? "Q" : type === "payment" ? "R" : "G"}</div><div><div class="doc-no">${esc(no)}</div><div class="muted">${index === 0 ? "Latest record" : "Previous record"}</div></div></div><span class="pill ${type === "payment" ? "pgreen" : type === "gst" ? "pblue" : "porange"}">${esc(type.toUpperCase())}</span></div><div class="doc-amount">${rupee(amount)}</div><div class="doc-grid">${fields.map(([label, value]) => `<div class="doc-field"><label>${label}</label><span>${esc(value)}</span></div>`).join("")}</div>${docContactActions(type, r)}</div>`;
  }).join("")}</div>${pager(type, rows.length)}`;
}

function bindDocumentButtons() {
  document.querySelectorAll("[data-doc]").forEach((b) => b.onclick = () => {
    const [type, id] = b.dataset.doc.split(":");
    const row = type === "quote" ? state.quotes.find((x) => x._id === id) : type === "payment" ? state.payments.find((x) => x._id === id) : state.gst.find((x) => x._id === id);
    if (!row) return toast("Record not found");
    if (type === "quote") viewQuotePdf(row);
    if (type === "payment") viewReceiptPdf(row);
    if (type === "gst") viewGstPdf(row);
  });
}

function bindSendButtons() {
  document.querySelectorAll("[data-send-wa]").forEach((b) => b.onclick = (e) => { e.stopPropagation(); window.open(`https://wa.me/91${b.dataset.sendWa}?text=${b.dataset.waMsg || ""}`, "_blank"); });
  document.querySelectorAll("[data-email]").forEach((b) => b.onclick = (e) => { e.stopPropagation(); location.href = `mailto:${b.dataset.email}?subject=${b.dataset.subject || ""}&body=${b.dataset.body || ""}`; });
}

function openAssign(id) {
  const lead = state.leads.find((l) => l._id === id);
  modal("Assign Lead", `<div class="field"><label>Assign to SC</label><select name="assignedToUserId" required>${state.scs.map((u) => `<option value="${u._id}">${esc(u.firstName)} ${esc(u.lastName)}</option>`).join("")}</select></div><div class="grid two" style="margin-top:12px"><div class="field"><label>Meeting Date</label><input type="date" name="meetingDate" value="${esc(lead?.meetingDate)}"></div><div class="field"><label>Meeting Time</label><input type="time" name="meetingTime" value="${esc(lead?.meetingTime)}"></div></div>`, (data) => api(`/leads/${id}/assign`, { method: "PATCH", body: JSON.stringify(data) }), false);
}

async function openNewQuote(id) {
  // Quotation creation can be opened directly from Lead Management. Do not
  // depend on the Configuration page having been visited first.
  const requiredConfigTypes = ["system-size", "solar-panel", "inverter", "structure-type", "wiring", "tax-subsidy"];
  if (!requiredConfigTypes.every((type) => state.configs.some((item) => item.type === type))) {
    try {
      const result = await api("/config");
      state.configs = result.items || [];
    } catch (error) {
      toast(error.message || "Unable to load quotation configuration");
      return;
    }
  }
  const lead = state.leads.find((l) => l._id === id);
  const options = (type) => active(type).map((x) => `<option value="${x._id}" data-price="${x.systemPrice || 0}">${esc(x.name)}</option>`).join("");
  const tax = quoteTaxDefaults();
  modal("📄 Quotation Generate Karo", `<div class="quote-paper legacy-quote-form"><div class="quote-customer">⚡ Customer: <strong>${esc(lead?.customerName || "—")}</strong><span>📞 ${esc(lead?.phone || "—")}</span><span>📍 ${esc(lead?.area || "—")}</span></div><div class="grid two"><div class="field"><label>System Size (kW)</label><select name="systemSizeConfigId" id="systemPick" required>${options("system-size")}</select></div><div class="field"><label>Solar Panel</label><select name="panelConfigId">${options("solar-panel")}</select></div><div class="field"><label>Inverter</label><select name="inverterConfigId">${options("inverter")}</select></div><div class="field"><label>Structure Type</label><select name="structureConfigId">${options("structure-type")}</select></div><div class="field"><label>Floor / Height</label><select name="floor">${floors.map((x) => `<option>${x}</option>`)}</select></div><div class="field"><label>Wiring</label><select name="wiringConfigId">${options("wiring")}</select></div><div class="field"><label>Cleaning Frequency</label><select name="cleaning"><option>Yes</option><option>No</option></select></div><div class="field"><label>System Price (₹)</label><input type="number" name="price" id="qPrice"></div><div class="field"><label>Early Bird Discount (₹)</label><input type="number" name="discount1" value="10000"></div><div class="field"><label>Extra Discount (₹)</label><input type="number" name="discount2" value="0"></div><div class="field"><label>GST %</label><input type="number" name="gstPercent" value="${tax.gstPercent || 0}"></div><div class="field"><label>Govt Subsidy (₹)</label><input type="number" name="subsidy1" value="${tax.centralSubsidy || 0}"></div><div class="field"><label>UPNEDA Subsidy (₹)</label><input type="number" name="subsidy2" value="${tax.upnedaSubsidy || 0}"></div><div class="field"><label>Overhead Price (₹)</label><input type="number" name="overheadPrice" value="0"></div><div class="field" style="grid-column:1/-1"><label>Note (optional)</label><textarea name="note" placeholder="Koi special note..."></textarea></div></div></div>`, async (data) => { const res = await api(`/activities/quotes/${id}`, { method: "POST", body: JSON.stringify(data) }); viewQuotePdf(res.quote); });
  const pick = document.querySelector("#systemPick"), price = document.querySelector("#qPrice");
  const setPrice = () => { price.value = pick.selectedOptions[0]?.dataset.price || 0; };
  pick.onchange = setPrice; setPrice();
}

function openNewPayment(id) {
  modal("Payment Receipt", `<div class="grid two"><div class="field"><label>Total Amount</label><input type="number" name="totalAmount" required></div><div class="field"><label>Paid Amount</label><input type="number" name="paidAmount" required></div><div class="field"><label>Payment Mode</label><select name="paymentMode"><option>Cash</option><option>UPI</option><option>Bank Transfer</option><option>Cheque</option></select></div><div class="field"><label>Date</label><input type="date" name="paymentDate" value="${new Date().toISOString().slice(0,10)}"></div><div class="field" style="grid-column:1/-1"><label>Notes</label><textarea name="notes"></textarea></div></div>`, async (data) => { const res = await api(`/activities/payments/${id}`, { method: "POST", body: JSON.stringify(data) }); viewReceiptPdf(res.payment); }, false);
}

function openNewGst(id) {
  const lead = state.leads.find((l) => l._id === id);
  const inverter = state.quotes.filter((q) => leadKey(q.leadId) === id).sort((a, b) => new Date(b.createdAt || 0) - new Date(a.createdAt || 0))[0]?.inverter || "Not available";
  modal("GST Invoice", `<div class="grid two"><div class="field"><label>Customer GSTIN</label><div style="display:flex;gap:8px"><input name="customerGSTIN" id="gstinInput" maxlength="15" style="text-transform:uppercase"><button type="button" class="btn compact blue" id="verifyGstin">Verify GSTIN</button></div><small id="gstVerifyStatus" class="muted">Verification is optional; you can still enter details manually.</small></div><div class="field"><label>PAN</label><input name="customerPAN" id="gstPan"></div><div class="field"><label>Customer / Legal Name</label><input name="customerName" id="gstCustomerName" value="${esc(lead?.customerName || "")}"></div><div class="field"><label>Inverter</label><input value="${esc(inverter)}" readonly></div><div class="field"><label>Final Invoice Amount (GST inclusive)</label><input type="number" name="finalAmount" id="gstFinalAmount" min="0" step="0.01"></div><div class="field"><label>Taxable Amount (before GST)</label><input type="number" id="gstTaxableAmount" readonly style="background:#f7f5f1"></div><div class="field"><label>GST @ 8.9%</label><input type="number" name="cgst" id="gstAmount" readonly style="background:#f7f5f1"></div><div class="field" style="grid-column:1/-1"><label>Address</label><textarea name="address" id="gstAddress">${esc(lead?.address || "")}</textarea></div></div>`, async (data) => {
    
    const finalAmount = Math.max(0, Number(data.finalAmount) || 0);
    const gstAmount = Math.round((finalAmount * 8.9) / 108.9);
    data.taxableAmount = finalAmount - gstAmount;
    data.cgst = gstAmount;
    delete data.finalAmount;
    delete data.finalAmount;
    const res = await api(`/activities/gst/${id}`, { method: "POST", body: JSON.stringify(data) });
    viewGstPdf(res.invoice);
  });
  document.querySelector("#verifyGstin")?.addEventListener("click", async () => {
    const input = document.querySelector("#gstinInput"); const status = document.querySelector("#gstVerifyStatus"); const gstin = input.value.trim().toUpperCase(); input.value = gstin;
    status.textContent = "Verifying…";
    try { const result = await api(`/activities/gst/verify/${encodeURIComponent(gstin)}`); const v = result.verified; document.querySelector("#gstPan").value = v.customerPAN || ""; document.querySelector("#gstCustomerName").value = v.customerName || ""; document.querySelector("#gstAddress").value = v.address || ""; status.textContent = `Verified: ${v.status || "Active"}${v.state ? ` · ${v.state}` : ""}`; status.style.color = "var(--green)"; } catch (e) { status.textContent = e.message || "GSTIN verification failed"; status.style.color = "var(--red)"; }
  });
  const gstGrid = document.querySelector(".modal .grid.two");
  if (gstGrid) { const field = document.createElement("div"); field.className = "field"; field.innerHTML = `<label>Invoice Number (optional)</label><input name="invoiceNo" placeholder="Auto-generated if blank">`; gstGrid.prepend(field); const serial = document.createElement("div"); serial.className = "field"; serial.innerHTML = `<label>Inverter Serial Number</label><input name="inverterSerialNo" required>`; gstGrid.insertBefore(serial, document.querySelector("#gstFinalAmount")?.parentElement || null); }
  const taxable = document.querySelector("#gstTaxableAmount");
  const finalAmount = document.querySelector("#gstFinalAmount");
  const gstAmount = document.querySelector("#gstAmount");
  const calculateGst = () => {
    const final = Math.max(0, Number(finalAmount.value) || 0);
    const tax = Math.round((final * 8.9) / 108.9);
    gstAmount.value = tax;
    taxable.value = final - tax;
  };
  finalAmount.addEventListener("input", calculateGst);
}

function openEditGst(invoice, leadId) {
  const total = Number(invoice.taxableAmount || 0) + Number(invoice.cgst || 0) + Number(invoice.sgst || 0) + Number(invoice.igst || 0);
  modal("Edit GST Invoice", `<div class="grid two"><div class="field"><label>GST Invoice Serial Number</label><input name="invoiceNo" value="${esc(invoice.invoiceNo || "")}" required></div><div class="field"><label>Inverter</label><input value="${esc(invoice.inverter || "Not available")}" readonly></div><div class="field"><label>Customer GSTIN</label><input name="customerGSTIN" maxlength="15" value="${esc(invoice.customerGSTIN || "")}"></div><div class="field"><label>PAN</label><input name="customerPAN" value="${esc(invoice.customerPAN || "")}"></div><div class="field"><label>Customer / Legal Name</label><input name="customerName" value="${esc(invoice.customerName || invoice.leadName || "")}"></div><div class="field"><label>Total Invoice Amount</label><input type="number" name="finalAmount" id="editGstFinalAmount" value="${total}" min="0" step="0.01"></div><div class="field"><label>Taxable Amount</label><input type="number" id="editGstTaxableAmount" readonly value="${Number(invoice.taxableAmount || 0)}"></div><div class="field"><label>GST Amount</label><input type="number" id="editGstAmount" readonly value="${Number(invoice.cgst || 0) + Number(invoice.sgst || 0) + Number(invoice.igst || 0)}"></div><div class="field" style="grid-column:1/-1"><label>Address</label><textarea name="address">${esc(invoice.address || "")}</textarea></div></div>`, async (data) => {
    const finalAmount = Math.max(0, Number(data.finalAmount) || 0);
    const gstAmount = Math.round((finalAmount * 8.9) / 108.9);
    data.taxableAmount = finalAmount - gstAmount;
    data.cgst = gstAmount;
    delete data.finalAmount;
    const result = await api(`/activities/gst/${invoice._id}`, { method: "PATCH", body: JSON.stringify(data) });
    viewGstPdf(result.invoice);
  });
  const serialField = document.querySelector('.modal input[name="invoiceNo"]')?.parentElement; if (serialField && !document.querySelector('.modal input[name="inverterSerialNo"]')) { const field = document.createElement("div"); field.className = "field"; field.innerHTML = `<label>Inverter Serial Number</label><input name="inverterSerialNo" value="${esc(invoice.inverterSerialNo || "")}" required>`; serialField.after(field); }
  const final = document.querySelector("#editGstFinalAmount");
  const taxable = document.querySelector("#editGstTaxableAmount");
  const gst = document.querySelector("#editGstAmount");
  final?.addEventListener("input", () => { const amount = Math.max(0, Number(final.value) || 0); const tax = Math.round((amount * 8.9) / 108.9); gst.value = tax; taxable.value = amount - tax; });
}

function leadDocs(id, type) {
  const lead = state.leads.find((l) => l._id === id);
  const rows = type === "quote" ? state.quotes.filter((q) => leadKey(q.leadId) === id) : type === "payment" ? state.payments.filter((p) => leadKey(p.leadId) === id) : state.gst.filter((g) => leadKey(g.leadId) === id);
  const title = type === "quote" ? "Quotations" : type === "payment" ? "Payment Receipts" : "GST Invoices";
  const addLabel = type === "quote" ? "Add New Quote" : type === "payment" ? "Add New Receipt" : "Add New GST";
  const addClass = type === "quote" ? "primary" : type === "payment" ? "green" : "blue";
  const cards = rows.map((rawRow) => {
    const r = { ...rawRow, email: rawRow.email || lead?.email || "", whatsappNumber: rawRow.whatsappNumber || lead?.whatsappNumber || "", phone: rawRow.phone || lead?.phone || "" };
    const no = r.quoteNo || r.paymentNo || r.invoiceNo;
    const amount = type === "quote" ? r.netEffectivePrice : type === "payment" ? r.paidAmount : Number(r.taxableAmount || 0) + Number(r.cgst || 0) + Number(r.sgst || 0) + Number(r.igst || 0);
    const fields = type === "quote"
      ? [["System Size", r.systemSize || "-"], ["Panel", r.panel || "-"], ["Inverter", r.inverter || "-"], ["Date", fmtDocDate(r.createdAt)]]
      : type === "payment"
        ? [["Mode", r.paymentMode || "-"], ["Total", rupee(r.totalAmount)], ["Balance Due", rupee(r.remainingAmount)], ["Date", fmtDocDate(r.paymentDate || r.createdAt)]]
        : [["Taxable", rupee(r.taxableAmount)], ["GST", rupee(Number(r.cgst || 0) + Number(r.sgst || 0) + Number(r.igst || 0))], ["Inverter", r.inverter || "Not available"], ["Inverter Serial No.", r.inverterSerialNo || "Not available"], ["Date", fmtDocDate(r.createdAt)]];
    return `<div class="doc-card"><div class="doc-head"><div class="doc-title"><div class="doc-icon">${type === "quote" ? "Q" : type === "payment" ? "R" : "G"}</div><div><div class="doc-no">${esc(no)}</div><div class="muted">${esc(r.leadName || lead?.customerName || "")}</div></div></div><span class="pill ${type === "payment" ? "pgreen" : type === "gst" ? "pblue" : "porange"}">${rupee(amount)}</span></div><div class="doc-grid">${fields.map(([label, value]) => `<div class="doc-field"><label>${label}</label><span>${esc(value)}</span></div>`).join("")}</div>${type === "gst" ? `<div class="toolbar"><button class="btn compact blue" data-gst-view="${r._id}">View Invoice</button><button class="btn compact" data-gst-edit="${r._id}">Edit Invoice</button></div>` : docContactActions(type, r)}</div>`;
  }).join("");
  const host = infoModal(`${title} - ${lead?.customerName || "Lead"}`, `<div class="top" style="margin-bottom:12px"><div><h1 style="font-size:20px">${title}</h1><p>${rows.length} previous record${rows.length === 1 ? "" : "s"}</p></div><div class="toolbar"><button class="btn ${addClass}" data-add-doc>${addLabel}</button></div></div><div class="doc-board">${cards || `<div class="empty">No previous ${title.toLowerCase()} for this lead</div>`}</div>`);
  host.querySelector("[data-add-doc]").onclick = () => {
    host.remove();
    if (type === "quote") openNewQuote(id);
    if (type === "payment") openNewPayment(id);
    if (type === "gst") openNewGst(id);
  };
  bindDocumentButtons();
  host.querySelectorAll("[data-gst-view]").forEach((b) => b.onclick = () => viewGstPdf(rows.find((row) => String(row._id) === String(b.dataset.gstView))));
  host.querySelectorAll("[data-gst-edit]").forEach((b) => b.onclick = () => openEditGst(rows.find((row) => String(row._id) === String(b.dataset.gstEdit)), id));
  bindSendButtons();
}

function openQuote(id) {
  leadDocs(id, "quote");
}

function openPayment(id) {
  leadDocs(id, "payment");
}

function openGst(id) {
  leadDocs(id, "gst");
}

function fmtDocDate(value = new Date()) {
  const d = value ? new Date(value) : new Date();
  if (Number.isNaN(d.getTime())) return "";
  return `${d.getDate()} ${["January","February","March","April","May","June","July","August","September","October","November","December"][d.getMonth()]} ${d.getFullYear()}`;
}

function numberWords(num) {
  const a = ["","One","Two","Three","Four","Five","Six","Seven","Eight","Nine","Ten","Eleven","Twelve","Thirteen","Fourteen","Fifteen","Sixteen","Seventeen","Eighteen","Nineteen"];
  const b = ["","","Twenty","Thirty","Forty","Fifty","Sixty","Seventy","Eighty","Ninety"];
  const words = (n) => {
    n = Math.floor(Number(n) || 0);
    if (!n) return "";
    if (n < 20) return a[n] || "";
    if (n < 100) return [b[Math.floor(n / 10)] || "", a[n % 10] || ""].filter(Boolean).join(" ");
    return [a[Math.floor(n / 100)] || "", "Hundred", words(n % 100)].filter(Boolean).join(" ");
  };
  const n = Math.round(Number(num || 0));
  if (!n) return "Zero";
  const lakh = Math.floor(n / 100000);
  const thousand = Math.floor((n % 100000) / 1000);
  const remainder = n % 1000;
  return [lakh ? `${words(lakh)} Lakh` : "", thousand ? `${words(thousand)} Thousand` : "", words(remainder)]
    .filter(Boolean).join(" ");
}

function zengridLogoMarkup(size = 34) {
  return `<img src="/quote-assets/gst-logo.jpeg" alt="Zengrid Solar" style="width:${size}px;height:${size}px;object-fit:cover;border-radius:8px;display:block">`;
}

function openDocument(html, width = 980, height = 1100) {
  if (window.__zgGstInverter && html.includes("<title>GST Invoice")) html = html.replace('<div class="inv-meta">', `<div class="inv-meta"><div class="meta-item"><label>Inverter</label><span>${esc(window.__zgGstInverter)}</span></div><div class="meta-item"><label>Inverter Serial No.</label><span>${esc(window.__zgGstInverterSerial || "Not available")}</span></div>`);
  html = html.replace('<div class="sign-line">Authorized Signatory</div>', '<div style="width:220px;margin:0 0 0 auto;text-align:center"><img src="/quote-assets/signature.jpeg" alt="Zen Grid Solar stamp" style="width:56px;height:56px;object-fit:contain;display:block;margin:0 auto -4px"><div class="sign-line" style="border-top:1.5px solid #0A0F1A;padding-top:.25rem;text-align:center">Authorized Signatory</div></div>');
  html = html.replace(/Inclusive of [^%]+% GST/g, "Inclusive of 8.9% GST");
  if (html.includes("<title>GST Invoice")) {
    html = html.replace('.sign-box p{font-size:11px;color:#9AAABB;margin-bottom:2.5rem}', '.sign-box p{font-size:11px;color:#9AAABB;margin-bottom:.2rem}');
    const taxRows = html.match(/<tr><td>(?:CGST|SGST|IGST)<\/td><td>(.*?)<\/td><\/tr>/g) || [];
    const displayedGst = taxRows.reduce((sum, row) => {
      const amount = row.match(/<td>(?:Rs|₹)\s*([\d,.-]+)/)?.[1] || "0";
      return sum + (Number(amount.replace(/,/g, "")) || 0);
    }, 0);
    html = html.replace(/9954/g, "85414011")
      .replace("* CGST & SGST applicable as per GST Act.", "* GST applicable as per GST Act.")
      .replace(/<tr><td>CGST<\/td><td>.*?<\/td><\/tr><tr><td>SGST<\/td><td>.*?<\/td><\/tr><tr><td>IGST<\/td><td>.*?<\/td><\/tr>/, `<tr><td>GST @ 8.9%</td><td>${rupee(displayedGst)}</td></tr>`);
  }
  const host = document.createElement("div");
  host.className = "modalback doc-preview-back";
  host.innerHTML = `<div class="modal doc-preview-modal"><div class="modalhead"><h2>Document Preview</h2><button type="button" class="icon-close" data-close aria-label="Close">x</button></div><iframe class="doc-preview-frame" title="Document Preview"></iframe></div>`;
  document.body.append(host);
  host.querySelectorAll("[data-close]").forEach((b) => b.onclick = () => host.remove());
  const frame = host.querySelector("iframe");
  frame.srcdoc = html
    .replace("Commercial <span>Offer</span>", "Our offer <span>for you</span>")
    .replace("Solar Rooftop System Price", "Rooftop System")
    .replace('>Net Price</td>', '>Net Price (Inclusive of 8.9% GST)</td>')
    .replace('>Net Effective Price</td>', '>⚡ Net Effective Price*</td>');
}

function viewQuotePdf(q) {
  const inverterWarranty = /havells/i.test(String(q.inverter || "")) ? "10 Year Warranty" : "8 Year Warranty";
  const quoteHtml = renderQuoteDocument(q, { esc, rupee, fmtDocDate, logo: zengridLogoMarkup })
    .replace(/10\s*\/\s*7 Year Warranty/g, inverterWarranty)
    .replace(/(<tr><td>Solar Panel Mounting Structure<\/td>.*?<\/tr>)/, "$1<tr><td><b>Structure Guarantee</b></td><td>25 Years</td><td>Zen Grid Solar</td><td>—</td></tr>");
  openDocument(quoteHtml);
  return;
  const price = Number(q.price || 0);
  const discounts = Number(q.discount1 || 0) + Number(q.discount2 || 0) + Number(q.extraDiscount || 0);
  const netPrice = Number(q.netPrice || price - discounts);
  const netEff = Number(q.netEffectivePrice || 0);
  const panelWatt = Number(String(q.panel || "").match(/\d{3,4}/)?.[0] || 540);
  const sizeKw = Number(String(q.systemSize || "").match(/\d+(?:\.\d+)?/)?.[0] || 0);
  const panels = Math.max(1, Math.round(sizeKw * 1000 / panelWatt));
  const dateStr = fmtDocDate(q.createdAt);
  const qNum = q.quoteNo || "ZGS-Q";
  openDocument(`<!DOCTYPE html><html><head><meta charset="UTF-8"/><title>Quote - ${esc(q.leadName)}</title>
  <link href="https://fonts.googleapis.com/css2?family=Plus+Jakarta+Sans:wght@400;500;600;700;800&display=swap" rel="stylesheet"/>
  <style>
  *{box-sizing:border-box;margin:0;padding:0}body{font-family:"Plus Jakarta Sans",sans-serif;background:#fff;color:#0A0F1A;font-size:14px}.page{width:210mm;min-height:297mm;margin:0 auto;background:#fff;position:relative;overflow:hidden}.no-print{position:fixed;top:16px;right:16px;z-index:999;display:flex;gap:8px}.no-print button{padding:.6rem 1.2rem;border:none;border-radius:8px;font-weight:700;cursor:pointer;font-size:13px}.btn-print{background:#F5A623;color:#fff}.btn-close{background:#eee;color:#333}
  .cover{height:297mm;page-break-after:always;background:linear-gradient(135deg,#2D1B69 0%,#6B21A8 58%,#F5A623 58%,#F5A623 100%);color:#fff;padding:42mm 26mm}.cover h1{font-size:52px;line-height:1.05;margin-top:70mm;font-weight:800}.cover h1 span{color:#F5A623}.cover p{font-size:18px;color:rgba(255,255,255,.75);margin-top:14px}.cover-meta{position:absolute;left:26mm;right:26mm;bottom:28mm;display:flex;justify-content:space-between;color:rgba(255,255,255,.78);font-weight:700}
  .offer-page,.comp-page,.contact-page{padding:2.5rem;min-height:297mm;page-break-after:always}.warranty-page{padding:2rem 2.5rem;min-height:297mm;page-break-after:always}.page-header{display:flex;align-items:center;justify-content:space-between;padding-bottom:1.25rem;border-bottom:2px solid #F5A623;margin-bottom:2rem}.logo-sm{display:flex;align-items:center;gap:.6rem}.logo-sm-txt{font-weight:800;font-size:1rem;color:#0A0F1A}.logo-sm-txt span{color:#F5A623}.qnum{font-size:11px;color:#6B7A90;font-weight:600;text-align:right}h2.section-title{font-size:1.5rem;font-weight:800;color:#0A0F1A;margin-bottom:.25rem}h2.section-title span{color:#F5A623}.customer-band{background:linear-gradient(90deg,#2D1B69,#6B21A8);border-radius:12px;padding:1.25rem 1.5rem;margin-bottom:1.5rem;color:#fff}.cust-name{font-size:1.3rem;font-weight:800;margin-bottom:.2rem}.cust-meta{font-size:13px;color:rgba(255,255,255,0.6)}.specs-grid{display:grid;grid-template-columns:1fr 1fr;gap:.75rem;margin-bottom:1.5rem}.spec-card{background:#F4F6F9;border-radius:10px;padding:.85rem 1rem;display:flex;align-items:center;gap:.75rem}.spec-icon{width:36px;height:36px;background:#FFF8EC;border-radius:8px;display:flex;align-items:center;justify-content:center;font-size:1.1rem;flex-shrink:0}.spec-label{font-size:10.5px;color:#6B7A90;font-weight:600;text-transform:uppercase;letter-spacing:.5px}.spec-val{font-size:13.5px;font-weight:700;color:#0A0F1A}.price-table,.comp-table,.warranty-table{width:100%;border-collapse:collapse;border-radius:12px;overflow:hidden;border:1.5px solid #EEF1F6}.price-table th{background:#F4F6F9;padding:.65rem 1rem;text-align:left;font-size:11px;font-weight:700;color:#6B7A90;text-transform:uppercase;letter-spacing:.6px}.price-table th:last-child{text-align:right}.price-table td{padding:.7rem 1rem;font-size:13.5px;color:#1E2A3B;border-top:1px solid #EEF1F6}.price-table td:last-child{text-align:right;font-weight:600}.price-table td.disc{color:#E53935}.net-row td{background:#FFF8EC;font-weight:700;color:#0A0F1A;font-size:14px}.final-row td{background:#F5A623;color:#fff;font-weight:800;font-size:1rem}
  .comp-table{margin-top:1.5rem}.comp-table th{background:#4A0E80;color:#fff;padding:.65rem 1rem;font-size:11px;font-weight:700;text-transform:uppercase;letter-spacing:.6px;text-align:left}.comp-table td{padding:.8rem 1rem;font-size:13px;color:#1E2A3B;border-top:1px solid #EEF1F6;vertical-align:top}.comp-table tr:nth-child(even) td{background:#F9FAFB}.comp-name{font-weight:700;color:#0A0F1A;margin-bottom:2px}.comp-sub{font-size:11.5px;color:#6B7A90}.warranty-grid{display:grid;grid-template-columns:1fr 1fr;gap:.75rem;margin:1rem 0}.w-card{border-radius:10px;padding:.75rem 1rem}.w-card.green{background:#E8FAF2;border:1.5px solid #00A85A}.w-card.red{background:#FFEBEB;border:1.5px solid #E53935}.w-card-title{font-weight:700;font-size:13px;margin-bottom:.5rem}.w-card.green .w-card-title{color:#005E30}.w-card.red .w-card-title{color:#7A1010}.w-card p{font-size:12px;color:#3D4E63;line-height:1.5}.warranty-table th{background:#F4F6F9;padding:.45rem 1rem;font-size:11px;font-weight:700;color:#6B7A90;text-transform:uppercase;letter-spacing:.6px;text-align:left}.warranty-table td{padding:.5rem 1rem;font-size:13px;color:#1E2A3B;border-top:1px solid #EEF1F6}.warranty-table td:last-child{font-weight:700;color:#00A85A}.tnc{margin-top:1rem;background:#F4F6F9;border-radius:10px;padding:.75rem 1.25rem;page-break-inside:avoid}.tnc-title{font-size:12px;font-weight:700;color:#3D4E63;margin-bottom:.5rem}.tnc ol{padding-left:1.25rem;font-size:12px;color:#6B7A90;line-height:1.7}.contact-band{background:linear-gradient(135deg,#2D1B69,#6B21A8);border-radius:16px;padding:2rem;color:#fff;margin-bottom:1.5rem;text-align:center}.contact-band h2{font-size:1.4rem;font-weight:800;margin-bottom:1.25rem}.contact-grid{display:grid;grid-template-columns:1fr 1fr;gap:1rem;text-align:left}.contact-item{background:rgba(255,255,255,0.1);border-radius:10px;padding:.85rem 1rem}.contact-item-label{font-size:10.5px;color:rgba(255,255,255,0.5);font-weight:600;text-transform:uppercase;letter-spacing:.5px;margin-bottom:.25rem}.contact-item-val{font-size:13.5px;font-weight:700;color:#fff}.bank-card{background:#F4F6F9;border-radius:12px;padding:1.25rem 1.5rem;margin-bottom:1.25rem;border:1.5px solid #EEF1F6}.bank-card h3{font-size:13px;font-weight:700;color:#6B7A90;text-transform:uppercase;letter-spacing:.6px;margin-bottom:1rem}.bank-grid{display:grid;grid-template-columns:1fr 1fr;gap:.75rem}.bank-item label{font-size:11px;color:#9AAABB;display:block;margin-bottom:.2rem}.bank-item span{font-size:13.5px;font-weight:700;color:#0A0F1A}.footer-bar{background:#0A1628;border-radius:10px;padding:1rem 1.5rem;display:flex;justify-content:space-between;align-items:center;color:rgba(255,255,255,0.5);font-size:12px;margin-top:1.5rem}.footer-bar span{color:#F5A623;font-weight:600}@media print{.no-print{display:none!important}.page{margin:0;box-shadow:none}@page{margin:0;size:A4}*{-webkit-print-color-adjust:exact!important;print-color-adjust:exact!important;color-adjust:exact!important}}
  </style></head><body><div class="no-print"><button class="btn-close" onclick="window.close()">Close</button><button class="btn-print" onclick="window.print()">Print / Save PDF</button></div>
  <div class="page cover"><div class="logo-sm">${zengridLogoMarkup(50)}<div class="logo-sm-txt" style="color:#fff;font-size:22px">Zen Grid <span>Solar</span></div></div><h1>Solar Rooftop<br><span>Proposal</span></h1><p>Personalized quotation for ${esc(q.leadName)}</p><div class="cover-meta"><div>${esc(q.phone)}</div><div>${qNum}</div></div></div>
  <div class="page offer-page"><div class="page-header"><div class="logo-sm">${zengridLogoMarkup()}<div class="logo-sm-txt">Zen Grid <span>Solar</span></div></div><div class="qnum"><div>${qNum}</div><div>${dateStr}</div></div></div><h2 class="section-title">Commercial <span>Offer</span></h2><div class="customer-band"><div class="cust-name">${esc(q.leadName)}</div><div class="cust-meta">${esc(q.phone)} | ${esc(q.address || q.area || "Lucknow")} | Monthly Bill: ${rupee(q.monthlyBill)}</div></div><div class="specs-grid"><div class="spec-card"><div class="spec-icon">kW</div><div><div class="spec-label">System Size</div><div class="spec-val">${esc(q.systemSize)}</div></div></div><div class="spec-card"><div class="spec-icon">PV</div><div><div class="spec-label">Solar Panel</div><div class="spec-val">${esc(q.panel)}</div></div></div><div class="spec-card"><div class="spec-icon">INV</div><div><div class="spec-label">Inverter</div><div class="spec-val">${esc(q.inverter)}</div></div></div><div class="spec-card"><div class="spec-icon">ST</div><div><div class="spec-label">Structure / Floor</div><div class="spec-val">${esc(q.structure)} / ${esc(q.floor)}</div></div></div></div><table class="price-table"><thead><tr><th>Description</th><th>Amount</th></tr></thead><tbody><tr><td>Solar Rooftop System Price</td><td>${rupee(price)}</td></tr><tr><td class="disc">Discount</td><td class="disc">-${rupee(discounts)}</td></tr><tr><td>GST @ ${q.gstPercent || 0}%</td><td>${rupee(q.gstAmount)}</td></tr><tr class="net-row"><td>Net Price</td><td>${rupee(netPrice)}</td></tr><tr><td class="disc">Central Govt Subsidy</td><td class="disc">-${rupee(q.subsidy1)}</td></tr><tr><td class="disc">UPNEDA Subsidy</td><td class="disc">-${rupee(q.subsidy2)}</td></tr><tr class="final-row"><td>Net Effective Price</td><td>${rupee(netEff)}</td></tr></tbody></table></div>
  <div class="page comp-page"><div class="page-header"><div class="logo-sm">${zengridLogoMarkup()}<div class="logo-sm-txt">Zen Grid <span>Solar</span></div></div><div class="qnum"><div>${qNum}</div><div>${dateStr}</div></div></div><h2 class="section-title">System <span>Components</span></h2><table class="comp-table"><thead><tr><th>Component</th><th>Specification</th><th>Qty</th></tr></thead><tbody><tr><td><div class="comp-name">Solar Panels</div><div class="comp-sub">High efficiency photovoltaic modules</div></td><td>${esc(q.panel)}</td><td>${panels}</td></tr><tr><td><div class="comp-name">Inverter</div><div class="comp-sub">Grid tied inverter</div></td><td>${esc(q.inverter)}</td><td>1</td></tr><tr><td><div class="comp-name">Mounting Structure</div><div class="comp-sub">Rooftop installation structure</div></td><td>${esc(q.structure)}</td><td>As required</td></tr><tr><td><div class="comp-name">Wiring</div><div class="comp-sub">DC/AC wiring and accessories</div></td><td>${esc(q.wiring || "Standard")}</td><td>Complete</td></tr><tr><td><div class="comp-name">Cleaning</div><div class="comp-sub">Panel cleaning option</div></td><td>${esc(q.cleaning)}</td><td>-</td></tr></tbody></table></div>
  <div class="page warranty-page"><div class="page-header"><div class="logo-sm">${zengridLogoMarkup()}<div class="logo-sm-txt">Zen Grid <span>Solar</span></div></div><div class="qnum"><div>${qNum}</div><div>${dateStr}</div></div></div><h2 class="section-title">Warranty & <span>Terms</span></h2><div class="warranty-grid"><div class="w-card green"><div class="w-card-title">Included</div><p>Solar panels, inverter, mounting structure, wiring, standard installation and commissioning support.</p></div><div class="w-card red"><div class="w-card-title">Not Included</div><p>Any civil work, extra height work, approvals beyond standard scope, and customer-side pending documentation.</p></div></div><table class="warranty-table"><tr><th>Item</th><th>Warranty</th></tr><tr><td>Solar Panels</td><td>As per manufacturer</td></tr><tr><td>Inverter</td><td>As per manufacturer</td></tr><tr><td>Workmanship</td><td>Standard installation warranty</td></tr></table><div class="tnc"><div class="tnc-title">Terms and Conditions</div><ol><li>Subsidy is subject to government approval and documentation.</li><li>Final price may change after site survey if additional work is required.</li><li>Payment terms are applicable as agreed before installation.</li><li>${esc(q.note || "Quotation validity and execution terms as per company policy.")}</li></ol></div></div>
  <div class="page contact-page"><div class="page-header"><div class="logo-sm">${zengridLogoMarkup()}<div class="logo-sm-txt">Zen Grid <span>Solar</span></div></div><div class="qnum"><div>${qNum}</div><div>${dateStr}</div></div></div><h2 class="section-title" style="text-align:center;margin-bottom:1.5rem"><span>Contact</span> Us</h2><div class="contact-band"><h2>ZENGRID SOLAR LLP</h2><div class="contact-grid"><div class="contact-item"><div class="contact-item-label">Phone</div><div class="contact-item-val">+91 91700 09300</div></div><div class="contact-item"><div class="contact-item-label">Website</div><div class="contact-item-val">www.zengridsolar.com</div></div><div class="contact-item"><div class="contact-item-label">Email</div><div class="contact-item-val">info@zengridsolar.com</div></div><div class="contact-item"><div class="contact-item-label">Address</div><div class="contact-item-val">Lucknow, Uttar Pradesh</div></div></div></div><div class="bank-card"><h3>Bank Remittance</h3><div class="bank-grid"><div class="bank-item"><label>Account Name</label><span>ZENGRID SOLAR LLP</span></div><div class="bank-item"><label>Bank Name</label><span>ICICI Bank</span></div><div class="bank-item"><label>Account Number</label><span>696105500279</span></div><div class="bank-item"><label>IFSC Code</label><span>ICIC0006961</span></div><div class="bank-item"><label>Branch</label><span>Lucknow</span></div><div class="bank-item"><label>GSTIN</label><span>09AAEFZ4969R1ZW</span></div></div></div><div class="footer-bar"><div>Â© 2026 Zengrid Solar LLP - All Rights Reserved</div><div>Quote: <span>${qNum}</span> | Generated: ${dateStr}</div></div></div></body></html>`);
}

function viewReceiptPdf(p) {
  const isPaid = Number(p.remainingAmount || 0) === 0;
  openDocument(`<!DOCTYPE html><html><head><meta charset="UTF-8"/><title>Receipt - ${esc(p.leadName)}</title><link href="https://fonts.googleapis.com/css2?family=Plus+Jakarta+Sans:wght@400;500;600;700;800&display=swap" rel="stylesheet"/><style>*{box-sizing:border-box;margin:0;padding:0}body{font-family:"Plus Jakarta Sans",sans-serif;background:#f0f4f8;display:flex;align-items:center;justify-content:center;min-height:100vh;padding:2rem}.receipt{background:#fff;border-radius:16px;width:380px;overflow:hidden;box-shadow:0 8px 40px rgba(0,0,0,0.12)}.receipt-head{background:linear-gradient(135deg,#2D1B69,#6B21A8);padding:1.5rem;text-align:center;color:#fff}.receipt-logo{margin:0 auto .75rem;display:flex;justify-content:center}.receipt-title{font-size:.85rem;opacity:.7;letter-spacing:1px;text-transform:uppercase;margin-bottom:.25rem}.receipt-id{font-size:.75rem;opacity:.5}.receipt-status{margin:.75rem auto 0;display:inline-block;padding:.35rem 1.25rem;border-radius:20px;font-size:.8rem;font-weight:700;letter-spacing:.5px}.status-partial{background:#FFF3CD;color:#856404}.status-full{background:#D1FAE5;color:#065F46}.receipt-cust{padding:1.25rem 1.5rem;border-bottom:1px dashed #E5E7EB}.cust-name{font-size:1rem;font-weight:700;color:#1F2937;margin-bottom:.2rem}.cust-meta{font-size:.8rem;color:#6B7280}.receipt-amounts{padding:1.25rem 1.5rem}.amt-row{display:flex;justify-content:space-between;align-items:center;padding:.5rem 0;border-bottom:1px solid #F3F4F6;font-size:.875rem}.amt-label{color:#6B7280}.amt-val{font-weight:600;color:#1F2937}.amt-row.received .amt-val{color:#059669;font-size:1rem}.amt-row.remaining .amt-val{color:#DC2626;font-size:1rem}.receipt-meta{padding:1rem 1.5rem;background:#F9FAFB;font-size:.78rem;color:#6B7280;display:grid;grid-template-columns:1fr 1fr;gap:.4rem}.meta-item label{display:block;font-size:.7rem;text-transform:uppercase;letter-spacing:.5px;color:#9CA3AF;margin-bottom:.1rem}.meta-item span{font-weight:600;color:#374151}.receipt-foot{padding:1rem 1.5rem;text-align:center;border-top:1px dashed #E5E7EB}.receipt-foot p{font-size:.75rem;color:#9CA3AF;margin-bottom:.5rem}.no-print{position:fixed;top:16px;right:16px;display:flex;gap:8px}.no-print button{padding:.5rem 1rem;border:none;border-radius:8px;font-weight:700;cursor:pointer;font-size:13px}.btn-p{background:#6B21A8;color:#fff}.btn-c{background:#eee;color:#333}@media print{.no-print{display:none!important}body{background:#fff;padding:0}*{-webkit-print-color-adjust:exact!important;print-color-adjust:exact!important}}</style></head><body><div class="no-print"><button class="btn-c" onclick="window.close()">Close</button><button class="btn-p" onclick="window.print()">Print</button></div><div class="receipt"><div class="receipt-head"><div class="receipt-logo">${zengridLogoMarkup(50)}</div><div class="receipt-title">Payment Receipt</div><div class="receipt-id">${esc(p.paymentNo)}</div><div class="receipt-status ${isPaid ? "status-full" : "status-partial"}">${isPaid ? "PAID IN FULL" : "PARTIAL PAYMENT"}</div></div><div class="receipt-cust"><div class="cust-name">${esc(p.leadName)}</div><div class="cust-meta">Phone: ${esc(p.phone || "-")} | ${esc(p.address || "Lucknow, Uttar Pradesh")}</div></div><div class="receipt-amounts"><div class="amt-row"><span class="amt-label">Total Quote Amount</span><span class="amt-val">${rupee(p.totalAmount)}</span></div><div class="amt-row received"><span class="amt-label">Amount Received</span><span class="amt-val">${rupee(p.paidAmount)}</span></div><div class="amt-row remaining"><span class="amt-label">Remaining Balance</span><span class="amt-val">${rupee(p.remainingAmount)}</span></div></div><div class="receipt-meta"><div class="meta-item"><label>Payment Mode</label><span>${esc(p.paymentMode || "Cash")}</span></div><div class="meta-item"><label>Date</label><span>${fmtDocDate(p.paymentDate)}</span></div><div class="meta-item"><label>Received By</label><span>${esc(p.receivedBy || "-")}</span></div>${p.notes ? `<div class="meta-item" style="grid-column:1/-1"><label>Notes</label><span>${esc(p.notes)}</span></div>` : ""}</div><div class="receipt-foot"><p>Zengrid Solar LLP - Lucknow, UP<br>zengridsolar.com</p><div style="font-size:11px;color:#9CA3AF;font-style:italic">Digital Receipt - No Signature Required</div></div></div></body></html>`, 500, 700);
}

function viewGstPdf(g) {
  window.__zgGstInverter = g.inverter || "Not available";
  window.__zgGstInverterSerial = g.inverterSerialNo || "Not available";
  const gstAmount = Number(g.cgst || 0) + Number(g.sgst || 0) + Number(g.igst || 0);
  const total = Number(g.taxableAmount || 0) + gstAmount;
  openDocument(`<!DOCTYPE html><html><head><meta charset="UTF-8"/><title>GST Invoice - ${esc(g.invoiceNo)}</title><link href="https://fonts.googleapis.com/css2?family=Plus+Jakarta+Sans:wght@400;500;600;700;800&display=swap" rel="stylesheet"/><style>*{box-sizing:border-box;margin:0;padding:0}body{font-family:"Plus Jakarta Sans",sans-serif;background:#F4F6F9;display:flex;align-items:flex-start;justify-content:center;padding:2rem;min-height:100vh}.invoice{background:#fff;width:210mm;border-radius:12px;overflow:hidden;box-shadow:0 4px 24px rgba(0,0,0,0.08)}.inv-head{background:#0A1628;padding:1.5rem 2rem;display:flex;justify-content:space-between;align-items:center}.inv-head-right{text-align:right;color:#fff}.inv-head-right h1{font-size:1.6rem;font-weight:800;color:#F5A623;letter-spacing:1px}.inv-head-right p{font-size:12px;color:rgba(255,255,255,0.5);margin-top:2px}.gst-band{background:#185FA5;padding:.6rem 2rem;display:flex;justify-content:space-between;align-items:center}.gst-band span{color:#fff;font-size:12.5px;font-weight:600}.gst-band .gstin{color:#90CAF9;font-size:12px}.inv-body{padding:1.5rem 2rem}.parties{display:grid;grid-template-columns:1fr 1fr;gap:1.5rem;margin-bottom:1.5rem;padding-bottom:1.25rem;border-bottom:1.5px solid #EEF1F6}.party-label{font-size:10px;font-weight:700;color:#9AAABB;text-transform:uppercase;letter-spacing:.8px;margin-bottom:.4rem}.party-name{font-size:14px;font-weight:700;color:#0A0F1A;margin-bottom:.25rem}.party-det{font-size:12px;color:#4A5568;line-height:1.7}.inv-meta{display:grid;grid-template-columns:repeat(3,1fr);gap:1rem;margin-bottom:1.5rem;background:#F9FAFB;border-radius:8px;padding:1rem}.meta-item label{display:block;font-size:10px;color:#9AAABB;font-weight:700;text-transform:uppercase;letter-spacing:.6px;margin-bottom:.2rem}.meta-item span{font-size:13px;font-weight:600;color:#0A0F1A}.inv-table{width:100%;border-collapse:collapse;margin-bottom:1.5rem;border-radius:8px;overflow:hidden;border:1px solid #EEF1F6}.inv-table thead tr{background:#0A1628}.inv-table th{padding:.65rem 1rem;font-size:11px;font-weight:700;color:rgba(255,255,255,0.8);text-transform:uppercase;letter-spacing:.5px;text-align:left}.inv-table th:last-child,.inv-table td:last-child{text-align:right}.inv-table th:nth-child(3),.inv-table td:nth-child(3){text-align:center}.inv-table td{padding:.8rem 1rem;font-size:13px;color:#1E2A3B;border-top:1px solid #EEF1F6}.tax-section{display:grid;grid-template-columns:1fr 280px;gap:1.5rem;margin-bottom:1.5rem}.tax-words{background:#F9FAFB;border-radius:8px;padding:1rem;font-size:12px;color:#4A5568;line-height:1.7}.tax-words strong{color:#0A0F1A;display:block;margin-bottom:.3rem;font-size:11px;text-transform:uppercase;letter-spacing:.5px}.tax-table{width:100%;border-collapse:collapse;border-radius:8px;overflow:hidden;border:1px solid #EEF1F6}.tax-table td{padding:.55rem 1rem;font-size:13px;color:#1E2A3B;border-top:1px solid #EEF1F6}.tax-table td:last-child{text-align:right;font-weight:600}.tax-table tr.total-row td{background:#0A1628;color:#fff;font-weight:700;font-size:14px}.tax-table tr.total-row td:last-child{color:#F5A623;font-size:15px}.inv-notes{background:#FFF8EC;border-left:3px solid #F5A623;border-radius:0 8px 8px 0;padding:.85rem 1rem;margin-bottom:1.5rem;font-size:12px;color:#8C5800}.inv-foot{border-top:1.5px solid #EEF1F6;padding:1.25rem 2rem;display:grid;grid-template-columns:1fr 1fr;gap:1rem}.bank-det{font-size:12px;color:#4A5568;line-height:2}.bank-det strong{color:#0A0F1A;font-size:11px;text-transform:uppercase;letter-spacing:.5px;display:block;margin-bottom:.3rem}.sign-box{text-align:right}.sign-box p{font-size:11px;color:#9AAABB;margin-bottom:2.5rem}.sign-line{border-top:1.5px solid #0A0F1A;padding-top:.4rem;font-size:12px;font-weight:700;color:#0A0F1A}.no-print{position:fixed;top:16px;right:16px;display:flex;gap:8px;z-index:999}.no-print button{padding:.5rem 1rem;border:none;border-radius:8px;font-weight:700;cursor:pointer;font-size:13px}.btn-p{background:#185FA5;color:#fff}.btn-c{background:#eee;color:#333}@media print{.no-print{display:none!important}body{background:#fff;padding:0}.invoice{box-shadow:none;border-radius:0}*{-webkit-print-color-adjust:exact!important;print-color-adjust:exact!important}}</style></head><body><div class="no-print"><button class="btn-c" onclick="window.close()">Close</button><button class="btn-p" onclick="window.print()">Print / PDF</button></div><div class="invoice"><div class="inv-head"><div>${zengridLogoMarkup(55)}</div><div class="inv-head-right"><h1>TAX INVOICE</h1><p>Original for Recipient</p></div></div><div class="gst-band"><span>ZENGRID SOLAR LLP</span><span class="gstin">GSTIN: 09AAEFZ4969R1ZW | SAC/HSN: 9954</span></div><div class="inv-body"><div class="parties"><div><div class="party-label">Supplier (From)</div><div class="party-name">Zengrid Solar LLP</div><div class="party-det">Lucknow, Uttar Pradesh - 226001<br>GSTIN: 09AAEFZ4969R1ZW<br>Email: info@zengridsolar.com<br>Phone: +91 91700 09300</div></div><div><div class="party-label">Buyer (To)</div><div class="party-name">${esc(g.customerName || g.leadName)}</div><div class="party-det">${esc(g.address || "Lucknow, Uttar Pradesh")}<br>Phone: ${esc(g.phone)}${g.customerGSTIN ? `<br>GSTIN: ${esc(g.customerGSTIN)}` : ""}${g.customerPAN ? `<br>PAN: ${esc(g.customerPAN)}` : ""}</div></div></div><div class="inv-meta"><div class="meta-item"><label>Invoice No.</label><span>${esc(g.invoiceNo)}</span></div><div class="meta-item"><label>Invoice Date</label><span>${fmtDocDate(g.createdAt)}</span></div><div class="meta-item"><label>Place of Supply</label><span>Uttar Pradesh (09)</span></div></div><table class="inv-table"><thead><tr><th style="width:40px">#</th><th>Description of Supply</th><th style="width:80px">HSN/SAC</th><th style="width:60px">Qty</th><th style="width:110px">Unit Price</th><th style="width:120px">Taxable Amt</th></tr></thead><tbody><tr><td>1</td><td style="font-weight:600">Solar Rooftop System Installation<br><span style="font-size:11px;color:#6B7A90;font-weight:400">Solar panels, inverter, mounting structure, wiring & complete installation</span></td><td>9954</td><td style="text-align:center">1</td><td>${rupee(g.taxableAmount)}</td><td>${rupee(g.taxableAmount)}</td></tr></tbody></table><div class="tax-section"><div class="tax-words"><strong>Amount in words</strong>${numberWords(total)} Rupees Only<div style="margin-top:.75rem;padding-top:.75rem;border-top:1px solid #EEF1F6;font-size:11px;color:#9AAABB">* CGST & SGST applicable as per GST Act. Subsidy from Govt. is separate and not included in this invoice.</div></div><table class="tax-table"><tr><td>Taxable Amount</td><td>${rupee(g.taxableAmount)}</td></tr><tr><td>CGST</td><td>${rupee(g.cgst)}</td></tr><tr><td>SGST</td><td>${rupee(g.sgst)}</td></tr><tr><td>IGST</td><td>${rupee(g.igst)}</td></tr><tr class="total-row"><td>Total Invoice Amount</td><td>${rupee(total)}</td></tr></table></div>${g.notes ? `<div class="inv-notes"><strong>Terms & Notes:</strong> ${esc(g.notes)}</div>` : ""}</div><div class="inv-foot"><div class="bank-det"><strong>Bank Details</strong>Account Name: ZENGRID SOLAR LLP<br>Bank: ICICI Bank | A/C: 696105500279<br>IFSC: ICIC0006961 | Branch: Lucknow</div><div class="sign-box"><p>For Zengrid Solar LLP</p><div class="sign-line">Authorized Signatory</div></div></div></div></body></html>`);
}

function bind() {
  document.querySelectorAll("[data-reveal-phone]").forEach((button) => button.onclick = () => {
    // Keep only one customer number revealed at a time across the whole page.
    document.querySelectorAll(".masked-phone").forEach((phone) => {
      phone.textContent = phone.dataset.masked || maskPhone(phone.dataset.phone || "");
    });
    document.querySelectorAll("[data-reveal-phone]").forEach((otherButton) => {
      otherButton.hidden = false;
    });
    const value = button.previousElementSibling;
    if (!value) return;
    value.textContent = value.dataset.phone || "-";
    button.hidden = true;
  });
  document.querySelector("#refresh")?.addEventListener("click", loadData);
  const lrmToolbar = document.querySelector('[data-lrm-tab="unassigned"]')?.parentElement;
  if (lrmToolbar && !document.querySelector("#lrmLeadPageSize")) {
    const size = document.createElement("select");
    size.id = "lrmLeadPageSize";
    size.innerHTML = [25, 50, 100].map((n) => `<option value="${n}" ${Number(state.lrmLeadPageSize) === n ? "selected" : ""}>${n} per page</option>`).join("");
    lrmToolbar.append(" ", size);
    size.onchange = async () => { state.lrmLeadPageSize = Number(size.value); state.lrmLeadPage = 1; await loadLrmLeadData(); };
  }
  document.querySelectorAll('[data-dashboard-action="leads"]').forEach((b) => b.addEventListener("click", () => switchView("leads")));
  document.querySelectorAll("[data-dashboard-status]").forEach((b) => b.addEventListener("click", () => { state.leadFilters.leadStatus = b.dataset.dashboardStatus; state.pages.leads = 1; switchView("leads"); }));
  document.querySelector("#dashboardAddLead")?.addEventListener("click", () => modal("Add Lead", leadForm(), (data) => api("/leads", { method: "POST", body: JSON.stringify(data) })));
  document.querySelector("#dashboardViewPayments")?.addEventListener("click", () => switchView("records"));
  document.querySelector("#dashboardViewPerformance")?.addEventListener("click", () => switchView(isAdmin() ? "performance-sc" : "performance"));
  document.querySelectorAll("[data-page]").forEach((b) => b.onclick = () => {
    const [name, rawPage] = b.dataset.page.split(":");
    if (name === "leads") {
      state.pages.leads = Math.max(1, Number(rawPage));
      loadData();
      return;
    }
    const rows = name === "leads" ? state.leads : name === "quote" ? state.quotes : name === "payment" ? state.payments : state.gst;
    state.pages[name] = clampPage(Number(rawPage), rows.length, pageSize[name] || 25);
    render();
  });
  document.querySelectorAll("[data-perf-mode]").forEach((b) => b.onclick = () => { state.perfMode = b.dataset.perfMode; render(); });
  document.querySelector("#searchPerformance")?.addEventListener("click", () => { state.performanceMonth = document.querySelector("#performanceMonth")?.value || new Date().toISOString().slice(0, 7); loadData(); });
  document.querySelectorAll("[data-performance-period]").forEach((b) => b.onclick = () => { const now = new Date(); state.performancePeriod = b.dataset.performancePeriod === "all" ? "all" : "month"; if (b.dataset.performancePeriod === "this") state.performanceMonth = now.toISOString().slice(0, 7); if (b.dataset.performancePeriod === "last") { now.setMonth(now.getMonth() - 1); state.performanceMonth = now.toISOString().slice(0, 7); } loadData(); });
  document.querySelectorAll("[data-set-target]").forEach((b) => b.onclick = () => { const row = (state.performance.lrm || []).find((item) => String(item.userId) === String(b.dataset.setTarget)) || {}; modal("Set Performance Target", `<p class="muted">Set targets for this LRM. Cancel will discard all changes.</p><div class="grid three"><div class="field"><label>Meetings Scheduled</label><input type="number" min="0" name="meetingsScheduled" value="${Number(row.targets?.meetingsScheduled || 0)}" required></div><div class="field"><label>Meetings Done</label><input type="number" min="0" name="meetingsDone" value="${Number(row.targets?.meetingsDone || 0)}" required></div><div class="field"><label>Orders Closed</label><input type="number" min="0" name="ordersClosed" value="${Number(row.targets?.ordersClosed || 0)}" required></div></div>`, async (data) => { await api(`/users/${b.dataset.setTarget}/performance-target`, { method: "PATCH", body: JSON.stringify(data) }); toast("Target saved"); }); });
  document.querySelectorAll("[data-lead-filter]").forEach((el) => {
    const updateLeadFilter = () => { state.leadFilters[el.dataset.leadFilter] = el.value; state.pages.leads = 1; render(); loadData(); };
    el.addEventListener(el.dataset.leadFilter === "q" ? "input" : "change", () => {
      if (el.dataset.leadFilter === "q") {
        const value = el.value.trim();
        state.leadFilters.q = value;
        clearTimeout(window.__zgAdminLeadSearchTimer);
        if (value && value.length < 3) return;
        window.__zgAdminLeadSearchTimer = setTimeout(updateLeadFilter, 500);
      } else updateLeadFilter();
    });
  });
  document.querySelector("#clearLeadFilters")?.addEventListener("click", () => { Object.keys(state.leadFilters).forEach((k) => { state.leadFilters[k] = ""; }); state.pages.leads = 1; render(); loadData(); });
  document.querySelector("#addLead")?.addEventListener("click", () => modal("Add Lead", leadForm(), (data) => api("/leads", { method: "POST", body: JSON.stringify(data) })));
  document.querySelectorAll("[data-lrm-select]").forEach((el) => el.onchange = () => { const id = el.dataset.lrmSelect; state.selectedLrmLeadIds = el.checked ? [...new Set([...state.selectedLrmLeadIds, id])] : state.selectedLrmLeadIds.filter((x) => x !== id); render(); });
  document.querySelector("[data-lrm-select-all]")?.addEventListener("change", (e) => { e.stopPropagation(); const ids = [...document.querySelectorAll("[data-lrm-select]")].map((el) => String(el.dataset.lrmSelect)); state.selectedLrmLeadIds = e.target.checked ? [...new Set([...state.selectedLrmLeadIds.map(String), ...ids])] : state.selectedLrmLeadIds.filter((id) => !ids.includes(String(id))); render(); });
  document.querySelectorAll("[data-lrm-tab]").forEach((b) => b.onclick = async (e) => { e.preventDefault(); e.stopPropagation(); state.lrmLeadFilter = { ...(state.lrmLeadFilter || {}), assignment: b.dataset.lrmTab, status: b.dataset.lrmTabStatus || "", lrmId: "" }; state.lrmLeadPage = 1; await loadLrmLeadData(); });
  document.querySelectorAll("[data-lrm-tab-status]:not([data-lrm-tab])").forEach((b) => b.onclick = async (e) => { e.preventDefault(); e.stopPropagation(); state.lrmLeadFilter = { ...(state.lrmLeadFilter || {}), assignment: "", status: b.dataset.lrmTabStatus || "", lrmId: state.lrmLeadFilter?.lrmId || "" }; state.lrmLeadPage = 1; await loadLrmLeadData(); });
  document.querySelector("#lrmLeadOwner")?.addEventListener("change", async (e) => { state.lrmLeadFilter = { ...(state.lrmLeadFilter || {}), assignment: "", status: "", lrmId: e.target.value }; state.lrmLeadPage = 1; await loadLrmOwnerStatusCounts(e.target.value); await loadLrmLeadData(); });
  document.querySelector("#lrmLeadSearch")?.addEventListener("input", (e) => {
    const value = e.target.value.trim();
    state.lrmLeadFilter = { ...(state.lrmLeadFilter || {}), q: value };
    clearTimeout(window.__zgLrmLeadSearchTimer);
    if (value && value.length < 3) return;
    window.__zgLrmLeadSearchTimer = setTimeout(async () => { state.lrmLeadPage = 1; await loadLrmLeadData(); }, 500);
  });
  document.querySelectorAll("[data-lrm-page]").forEach((b) => b.onclick = async () => { state.lrmLeadPage = Number(b.dataset.lrmPage); await loadLrmLeadData(); });
  document.querySelectorAll("[data-lrm-quality]").forEach((b) => b.onclick = () => { state.lrmLeadFilter = { ...(state.lrmLeadFilter || {}), status: b.dataset.lrmQuality }; render(); });
  document.querySelector("#assignSelectedLrm")?.addEventListener("click", () => {
    if (!state.selectedLrmLeadIds.length) return;
    const options = state.lrms.filter((u) => u.userType === "lrm").map((u) => `<option value="${u._id}">${esc(u.firstName)} ${esc(u.lastName)}</option>`).join("");
    modal("Assign selected leads to LRM", `<div class="field"><label>LRM</label><select name="lrmUserId" required><option value="">Select LRM</option>${options}</select></div>`, async (data) => { const result = await api("/leads/lrm-assign", { method: "PATCH", body: JSON.stringify({ leadIds: state.selectedLrmLeadIds, lrmUserId: data.lrmUserId }) }); state.selectedLrmLeadIds = []; await loadData(); return result; });
  });
  document.querySelector("#downloadLeadSample")?.addEventListener("click", () => {
    const csv = "Name,Phone Number\nRahul Sharma,9876543210\n";
    const a = document.createElement("a"); a.href = URL.createObjectURL(new Blob([csv], { type: "text/csv" })); a.download = "zengrid-leads-sample.csv"; a.click(); URL.revokeObjectURL(a.href);
  });
  document.querySelector("#importLeads")?.addEventListener("click", () => {
    const input = document.createElement("input"); input.type = "file"; input.accept = ".csv,.xlsx,.xls";
    input.onchange = async () => {
      const file = input.files?.[0];
      if (!file) return;
      try {
        const leads = parseLeadImport(await file.arrayBuffer());
        if (!leads.length) throw new Error("No lead rows found. Use Name and Phone Number columns.");
        const result = await api("/leads/import", { method: "POST", body: JSON.stringify({ leads }) });
        toast(`Imported ${result.imported} leads${result.skipped ? `, skipped ${result.skipped} duplicates` : ""}`);
        await loadData();
      } catch (error) {
        toast(`Import failed: ${error.message}`);
      }
    };
    input.click();
  });
  document.querySelectorAll("[data-lead-open]").forEach((row) => {
    const open = () => leadDetailModal(row.dataset.leadOpen);
    row.onclick = (e) => {
      if (e.target.closest("button, a, input, select, textarea")) return;
      open();
    };
    row.onkeydown = (e) => {
      if (e.key === "Enter" || e.key === " ") {
        e.preventDefault();
        open();
      }
    };
  });
  document.querySelectorAll("[data-edit]").forEach((b) => b.onclick = (e) => { e.stopPropagation(); const l = state.leads.find((x) => x._id === b.dataset.edit); modal("Edit Lead", leadForm(l), (data) => api(`/leads/${l._id}`, { method: "PATCH", body: JSON.stringify(data) })); });
  document.querySelectorAll("[data-assign]").forEach((b) => b.onclick = (e) => { e.stopPropagation(); openAssign(b.dataset.assign); });
  document.querySelectorAll("[data-history]").forEach((b) => b.onclick = (e) => { e.stopPropagation(); leadHistory(b.dataset.history); });
  document.querySelectorAll("[data-quote]").forEach((b) => b.onclick = (e) => { e.stopPropagation(); openQuote(b.dataset.quote); });
  document.querySelectorAll("[data-pay]").forEach((b) => b.onclick = (e) => { e.stopPropagation(); openPayment(b.dataset.pay); });
  document.querySelectorAll("[data-gst]").forEach((b) => b.onclick = (e) => { e.stopPropagation(); openGst(b.dataset.gst); });
  bindSendButtons();
  document.querySelector("#addUser")?.addEventListener("click", () => modal("Add Team Member", userForm(), (data) => { if (!data.password) delete data.password; return api("/users", { method: "POST", body: JSON.stringify(data) }); }));
  document.addEventListener("change", (e) => {
    if (!e.target.matches('select[name="userType"]')) return;
    const field = e.target.closest("form, .modal, dialog")?.querySelector("#reportsToField") || document.querySelector("#reportsToField");
    if (field) field.style.display = e.target.value === "lrm" ? "" : "none";
  });
  document.querySelectorAll("[data-user]").forEach((b) => b.onclick = () => { const u = state.users.find((x) => x._id === b.dataset.user); modal("Edit Team Member", userForm(u), (data) => { if (!data.password) delete data.password; return api(`/users/${u._id}`, { method: "PATCH", body: JSON.stringify(data) }); }); });
  document.querySelectorAll("[data-config-page]").forEach((b) => b.onclick = () => { state.configPage = b.dataset.configPage; render(); });
  document.querySelector("#addConfig")?.addEventListener("click", () => {
    const pageKey = state.configPage;
    modal(`Add ${configPages[pageKey].label}`, configForm(pageKey), (data) => api(`/config/${pageKey}`, { method: "POST", body: JSON.stringify(data) }));
  });
  document.querySelectorAll("[data-config]").forEach((b) => b.onclick = () => {
    const pageKey = state.configPage;
    const c = state.configs.find((x) => x._id === b.dataset.config);
    modal(`Edit ${configPages[pageKey].label}`, configForm(pageKey, c), (data) => api(`/config/${pageKey}/${c._id}`, { method: "PATCH", body: JSON.stringify(data) }));
  });
  document.querySelector("#addReport")?.addEventListener("click", () => modal("Day-End Report", reportForm(), (data) => api("/activities/daily-reports", { method: "POST", body: JSON.stringify(data) })));
  document.querySelector("#searchReports")?.addEventListener("click", async () => { state.reportDateFilter = document.querySelector("#reportDateFilter")?.value || new Date().toISOString().slice(0, 10); await loadReportsForDate(); });
  document.querySelector("#addPlant")?.addEventListener("click", () => modal("Add Plant Location", plantForm(), (data) => api("/plants", { method: "POST", body: JSON.stringify(data) })));
  document.querySelectorAll("[data-maint-assign]").forEach((b) => b.onclick = () => modal("Assign Cleaning", `<div class="field"><label>Cleaning date</label><input type="date" name="scheduledDate" required></div>`, async (data) => { await api(`/maintenance/plants/${b.dataset.maintAssign}/tasks`, { method: "POST", body: JSON.stringify(data) }); await loadData(); }));
  document.querySelectorAll("[data-maint-history]").forEach((b) => b.onclick = async () => { const r = await api(`/maintenance/plants/${b.dataset.maintHistory}/history`); infoModal("Cleaning history", r.tasks.map((t) => { const group = (type, label) => { const photos = (t.photos || []).filter((p) => p.type === type); return `<div style="margin-top:10px"><b>${label}</b><div class="toolbar">${photos.map((p) => `<a href="${esc(p.secureUrl)}" target="_blank" rel="noreferrer"><img src="${esc(p.secureUrl)}" alt="${label}" style="width:86px;height:62px;object-fit:cover;border-radius:7px"></a>`).join("") || `<span class="muted">No photographs</span>`}</div></div>`; }; return `<div class="card"><b>${esc(t.status)}</b> · ${new Date(t.scheduledDate).toLocaleDateString()} · ${t.completedAt ? new Date(t.completedAt).toLocaleString() : "Pending"}${group("before", "Before Cleaning")}${group("after", "After Cleaning")}</div>`; }).join("") || "No cleaning history"); });
  document.querySelectorAll("[data-edit-plant]").forEach((b) => b.onclick = () => { const p = state.plants.find((x) => x._id === b.dataset.editPlant); modal("Edit Plant Location", plantForm(p), (data) => api("/plants", { method: "POST", body: JSON.stringify(data) })); });
  document.querySelectorAll("[data-delete-plant]").forEach((b) => b.onclick = async () => { if (!confirm("Delete this plant location?")) return; try { await api(`/plants/${b.dataset.deletePlant}`, { method: "DELETE" }); await loadData(); } catch (e) { toast(e.message); } });
  bindDocumentButtons();
  bindSendButtons();
}

function render() {
  if (!state.accessToken || !state.user) return renderLogin();
  if (isLrm() && ["team", "configuration", "records"].includes(state.view)) state.view = "dashboard";
  if (state.user?.userType === "sc" && ["team", "configuration", "performance", "performance-sc", "performance-lrm", "report"].includes(state.view)) state.view = "dashboard";
  if (!isAdmin() && ["performance-sc", "performance-lrm"].includes(state.view)) state.view = "performance";
  const views = {
    dashboard: dashboardView,
    leads: leadsView,
    "fresh-leads": leadsView,
    "lead-management": leadsView,
    "lrm-management": leadsView,
    plants: plantsView,
    team: teamView,
    configuration: configView,
    performance: performanceView,
    "performance-sc": scPerformanceView,
    "performance-lrm": lrmPerformanceView,
    records: recordsView,
    report: reportView,
    maintenance: maintenanceView,
  };
  renderShell((views[state.view] || dashboardView)());
  if (state.user?.userType === "lrm_tl") document.querySelectorAll(".toolbar .muted").forEach((node) => { if (node.textContent.includes("leads loaded")) node.textContent = `Total ${state.lrmLeadPagination?.total || 0} leads · ${state.selectedLrmLeadIds.length} selected`; });
  bind();
}

if (state.accessToken) loadData(); else renderLogin();
