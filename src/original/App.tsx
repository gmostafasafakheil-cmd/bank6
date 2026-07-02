"use client";
import { useState, useMemo } from "react";
import { fmtR, toN, todayStr, load, save } from "./utils/helpers";
import type { FundData, DailyData, NoteRow, ChequeData, ChequeRecord, SafteRow, SafteType, SafteJeld, Page, Settings, Customer, BranchRecord, BranchDepartment } from "./types";
import { defData, defDaily, normalizeFundData, STORAGE_KEY, DAILY_KEY, STEPS, calcRow, secTotal } from "./data/fundDefaults";
import * as XLSX from "xlsx";
import Tesseract from "tesseract.js";
import { getDocument, GlobalWorkerOptions } from "pdfjs-dist";

GlobalWorkerOptions.workerSrc = new URL("pdfjs-dist/build/pdf.worker.min.mjs", import.meta.url).toString();

const normalizeNationalId = (value: string) =>
  String(value || "")
    .replace(/[۰-۹]/g, (d) => String("۰۱۲۳۴۵۶۷۸۹".indexOf(d)))
    .replace(/[٠-٩]/g, (d) => String("٠١٢٣٤٥٦٧٨٩".indexOf(d)))
    .replace(/\D/g, "")
    .slice(0, 10);

const isNationalIdValid = (value: string) => normalizeNationalId(value).length === 10;

const formatDateTyping = (value: string) => {
  const digits = String(value || "")
    .replace(/[۰-۹]/g, (d) => String("۰۱۲۳۴۵۶۷۸۹".indexOf(d)))
    .replace(/[٠-٩]/g, (d) => String("٠١٢٣٤٥٦٧٨٩".indexOf(d)))
    .replace(/\D/g, "")
    .slice(0, 8);

  if (digits.length <= 4) return digits;
  if (digits.length <= 6) return `${digits.slice(0, 4)}/${digits.slice(4)}`;
  return `${digits.slice(0, 4)}/${digits.slice(4, 6)}/${digits.slice(6)}`;
};

// ══════════════════════════════════════════════════════════════════════════════
// CSS STYLES
// ══════════════════════════════════════════════════════════════════════════════
const CSS = `
/* Base Styles */
*{box-sizing:border-box;margin:0;padding:0;}
input[type="number"]::-webkit-inner-spin-button,
input[type="number"]::-webkit-outer-spin-button{-webkit-appearance:none;margin:0;}
input[type="number"]{-moz-appearance:textfield;}

::-webkit-scrollbar{width:6px;}
::-webkit-scrollbar-track{background:rgba(255,255,255,.03);}
::-webkit-scrollbar-thumb{background:rgba(201,168,76,.3);border-radius:3px;}
::-webkit-scrollbar-thumb:hover{background:rgba(201,168,76,.5);}

/* Navigation */
.nav-btn{
  display:flex;flex-direction:column;align-items:center;gap:12px;
  background:linear-gradient(145deg,rgba(15,35,71,.9),rgba(10,22,40,.95));
  border:1px solid rgba(201,168,76,.2);border-radius:16px;
  padding:28px 20px;cursor:pointer;transition:all .3s;
  font-family:'Vazirmatn',Tahoma,sans-serif;color:#e8d5a3;font-weight:700;
}
.nav-btn:hover{transform:translateY(-4px);border-color:rgba(201,168,76,.5);box-shadow:0 12px 30px rgba(0,0,0,.4);}
.nav-btn .icon{font-size:36px;}

/* Action buttons */
.action-btn{
  padding:10px 20px;border-radius:10px;border:none;cursor:pointer;
  font-family:'Vazirmatn',Tahoma,sans-serif;font-size:13px;font-weight:700;
  transition:all .2s;display:flex;align-items:center;gap:6px;
}
.action-btn:hover{transform:translateY(-2px);}
.btn-enter{background:linear-gradient(135deg,#059669,#047857);color:#fff;box-shadow:0 4px 14px rgba(5,150,105,.3);}
.btn-clear{background:rgba(220,38,38,.15);color:#f87171;border:1px solid rgba(220,38,38,.25);}
.btn-print{background:rgba(96,165,250,.15);color:#60a5fa;border:1px solid rgba(96,165,250,.25);}
.btn-confirm{background:linear-gradient(135deg,#2563eb,#1d4ed8);color:#fff;box-shadow:0 4px 14px rgba(37,99,235,.3);}
.btn-back{background:rgba(255,255,255,.06);color:#9bb5d4;border:1px solid rgba(255,255,255,.1);padding:8px 16px;border-radius:8px;cursor:pointer;font-family:'Vazirmatn',Tahoma,sans-serif;font-size:13px;}
.btn-back:hover{background:rgba(255,255,255,.1);}

/* Balance box */
.balance-box{
  background:linear-gradient(145deg,rgba(201,168,76,.12),rgba(201,168,76,.04));
  border:1px solid rgba(201,168,76,.3);border-radius:16px;
  padding:24px 28px;margin-bottom:20px;text-align:center;
}
.daily-box{
  background:rgba(96,165,250,.08);border:1px solid rgba(96,165,250,.2);
  border-radius:12px;padding:16px 20px;margin-bottom:20px;
}
.st-traz{color:#34d399;font-size:14px;font-weight:700;margin-top:10px;}
.st-kasr{color:#f87171;font-size:14px;font-weight:700;margin-top:10px;}
.st-fozoni{color:#60a5fa;font-size:14px;font-weight:700;margin-top:10px;}

/* Cash table */
.cash-table{width:100%;border-collapse:separate;border-spacing:0;font-size:13px;}
.cash-table th{background:rgba(201,168,76,.15);color:#f0d98a;padding:10px 12px;font-weight:700;border:1px solid rgba(201,168,76,.15);text-align:center;font-size:12px;}
.cash-table td{padding:8px 12px;border:1px solid rgba(255,255,255,.05);text-align:center;vertical-align:middle;}
.cash-table tr.r-note td{background:rgba(15,35,71,.5);}
.cash-table tr.r-ic td{background:rgba(90,50,150,.15);}
.cash-table tr.r-worn td{background:rgba(180,80,30,.1);}
.cash-table tr.r-special td{background:rgba(60,60,30,.2);}
.cash-table tr:hover td{background:rgba(201,168,76,.08)!important;}
.cash-table tr.sec-hdr td{background:linear-gradient(90deg,rgba(201,168,76,.2),rgba(201,168,76,.05));color:#f0d98a;font-weight:800;font-size:13px;text-align:right;padding:8px 16px;border:none;}
.cash-table tr.sub-row td{background:rgba(96,165,250,.08);color:#93c5fd;font-weight:700;font-size:12px;border:1px solid rgba(96,165,250,.15);}
.cash-table tr.grand-row td{background:linear-gradient(90deg,rgba(201,168,76,.25),rgba(201,168,76,.1));color:#f0d98a;font-weight:800;font-size:14px;border:1px solid rgba(201,168,76,.3);}
.vert-lbl{writing-mode:vertical-rl;text-orientation:mixed;font-weight:700;font-size:11px;}

/* Wizard */
.wiz-overlay{position:fixed;top:0;left:0;right:0;bottom:0;background:rgba(0,0,0,.8);display:flex;align-items:center;justify-content:center;z-index:1000;padding:20px;}
.wiz-modal{background:linear-gradient(145deg,#0d1f3c,#111827);border:1px solid rgba(201,168,76,.3);border-radius:20px;width:100%;max-width:600px;max-height:90vh;display:flex;flex-direction:column;box-shadow:0 24px 60px rgba(0,0,0,.6);animation:slideUp .3s ease;}
@keyframes slideUp{from{opacity:0;transform:translateY(20px)}to{opacity:1;transform:translateY(0)}}

.wiz-progress{display:flex;align-items:center;padding:20px 24px;background:rgba(0,0,0,.2);border-bottom:1px solid rgba(255,255,255,.06);overflow-x:auto;}
.wiz-step-dot{width:32px;height:32px;border-radius:50%;display:flex;align-items:center;justify-content:center;font-size:14px;flex-shrink:0;transition:all .3s;}
.wiz-step-dot.done{background:linear-gradient(135deg,#059669,#047857);color:#fff;}
.wiz-step-dot.active{background:linear-gradient(135deg,#c9a84c,#a07830);color:#fff;box-shadow:0 4px 14px rgba(201,168,76,.4);}
.wiz-step-dot.todo{background:rgba(255,255,255,.1);color:#5a7a9a;}
.wiz-step-line{flex:1;height:2px;background:rgba(255,255,255,.1);min-width:20px;}
.wiz-step-line.done{background:#059669;}

.wiz-header{padding:20px 24px;border-bottom:1px solid rgba(255,255,255,.06);}
.wiz-header-title{color:#f0d98a;font-weight:800;font-size:18px;display:flex;align-items:center;gap:10px;animation:blink 1.5s ease-in-out infinite;}
.wiz-header-sub{color:#5a7a9a;font-size:12px;margin-top:4px;}
@keyframes blink{0%,100%{opacity:1;}50%{opacity:0.5;}}

.wiz-body{padding:20px 24px;overflow-y:auto;flex:1;min-height:200px;}

.wiz-table{width:100%;border-collapse:separate;border-spacing:0;font-size:13px;}
.wiz-table th{background:rgba(201,168,76,.15);color:#f0d98a;padding:9px 12px;font-weight:700;border:1px solid rgba(201,168,76,.15);text-align:center;font-size:12px;}
.wiz-table td{padding:8px 12px;border:1px solid rgba(255,255,255,.05);text-align:center;vertical-align:middle;}
.wiz-table tr:nth-child(odd) td{background:rgba(15,35,71,.5);}
.wiz-table tr:nth-child(even) td{background:rgba(20,20,40,.5);}
.wiz-table tr:hover td{background:rgba(201,168,76,.08)!important;}

.wiz-inp{background:rgba(255,255,255,.09);border:1px solid rgba(201,168,76,.3);border-radius:6px;color:#e8d5a3;padding:6px 10px;width:85px;text-align:center;font-family:'Vazirmatn',Tahoma,sans-serif;font-size:13px;}
.wiz-inp:focus{outline:none;border-color:#c9a84c;background:rgba(201,168,76,.15);}
.wiz-inp.wide{width:160px;}

.wiz-subtotal{background:rgba(201,168,76,.1);border:1px solid rgba(201,168,76,.2);border-radius:10px;padding:10px 16px;margin-top:14px;display:flex;justify-content:space-between;align-items:center;}
.wiz-subtotal-lbl{color:#6a8aaa;font-size:13px;}
.wiz-subtotal-val{color:#f0d98a;font-weight:800;font-size:15px;}

.wiz-single{display:flex;flex-direction:column;gap:12px;align-items:center;padding:10px 0;}
.wiz-single label{color:#9bb5d4;font-size:13px;}
.wiz-single-inp{background:rgba(255,255,255,.08);border:1px solid rgba(201,168,76,.3);border-radius:10px;color:#e8d5a3;padding:12px 20px;font-family:'Vazirmatn',Tahoma,sans-serif;font-size:16px;text-align:center;width:240px;}
.wiz-single-inp:focus{outline:none;border-color:#c9a84c;background:rgba(201,168,76,.12);}

.wiz-daily-grid{display:grid;grid-template-columns:1fr 1fr;gap:14px;padding:4px 0;}
.wiz-daily-field label{display:block;font-size:12px;margin-bottom:6px;}
.wiz-daily-field input{background:rgba(255,255,255,.08);border:1px solid rgba(100,160,255,.3);border-radius:8px;color:#e8d5a3;padding:10px 14px;font-family:'Vazirmatn',Tahoma,sans-serif;font-size:14px;width:100%;text-align:center;}
.wiz-daily-field input:focus{outline:none;border-color:#60a5fa;background:rgba(100,160,255,.1);}

.wiz-footer{padding:14px 24px;background:rgba(0,0,0,.2);border-top:1px solid rgba(255,255,255,.06);display:flex;justify-content:space-between;align-items:center;gap:10px;}
.wiz-btn{padding:10px 24px;border-radius:9px;border:none;cursor:pointer;font-family:'Vazirmatn',Tahoma,sans-serif;font-size:13px;font-weight:700;transition:all .2s;}
.wiz-btn:hover{transform:translateY(-1px);}
.wiz-btn-next{background:linear-gradient(135deg,#c9a84c,#a07830);color:#fff;box-shadow:0 4px 14px rgba(201,168,76,.4);}
.wiz-btn-prev{background:rgba(255,255,255,.08);color:#9bb5d4;border:1px solid rgba(255,255,255,.1);}
.wiz-btn-finish{background:linear-gradient(135deg,#059669,#047857);color:#fff;box-shadow:0 4px 14px rgba(5,150,105,.4);}
.wiz-btn-cancel{background:rgba(220,38,38,.15);color:#f87171;border:1px solid rgba(220,38,38,.2);}

.wiz-summary{display:flex;flex-direction:column;gap:8px;}
.wiz-sum-row{display:flex;justify-content:space-between;align-items:center;background:rgba(255,255,255,.04);border-radius:8px;padding:10px 14px;border:1px solid rgba(255,255,255,.06);}
.wiz-sum-lbl{color:#9bb5d4;font-size:13px;display:flex;align-items:center;gap:8px;}
.wiz-sum-val{color:#86efac;font-weight:700;font-size:13px;}
.wiz-sum-grand{background:linear-gradient(135deg,rgba(201,168,76,.2),rgba(201,168,76,.05));border:1px solid rgba(201,168,76,.4);border-radius:10px;padding:14px 18px;display:flex;justify-content:space-between;align-items:center;margin-top:4px;}
.wiz-sum-grand-lbl{color:#f0d98a;font-weight:800;font-size:14px;}
.wiz-sum-grand-val{color:#f0d98a;font-weight:800;font-size:18px;}

/* Confirm dialog */
.confirm-overlay{position:fixed;top:0;left:0;right:0;bottom:0;background:rgba(0,0,0,.75);display:flex;align-items:center;justify-content:center;z-index:9999;}
.confirm-box{background:linear-gradient(145deg,#0d1f3c,#111827);border:1px solid rgba(220,38,38,.4);border-radius:16px;padding:28px 32px;max-width:360px;width:90%;text-align:center;box-shadow:0 20px 50px rgba(0,0,0,.6);}
.confirm-icon{font-size:36px;margin-bottom:12px;}
.confirm-title{color:#f0d98a;font-weight:800;font-size:16px;margin-bottom:8px;}
.confirm-msg{color:#9bb5d4;font-size:13px;margin-bottom:22px;line-height:1.6;}
.confirm-btns{display:flex;gap:10px;justify-content:center;}
.confirm-btn-ok{background:linear-gradient(135deg,#dc2626,#b91c1c);color:#fff;border:none;border-radius:9px;padding:10px 28px;font-family:'Vazirmatn',Tahoma,sans-serif;font-size:13px;font-weight:700;cursor:pointer;}
.confirm-btn-ok:hover{transform:translateY(-1px);}
.confirm-btn-no{background:rgba(255,255,255,.07);color:#9bb5d4;border:1px solid rgba(255,255,255,.12);border-radius:9px;padding:10px 28px;font-family:'Vazirmatn',Tahoma,sans-serif;font-size:13px;font-weight:600;cursor:pointer;}
.confirm-btn-no:hover{background:rgba(255,255,255,.12);}

/* Tooltip */
.tooltip-wrap{position:relative;}
.safte-tooltip{display:none;position:absolute;bottom:calc(100% + 6px);left:50%;transform:translateX(-50%);background:linear-gradient(135deg,#1a3a5f,#0f2347);border:1px solid #c9a84c;border-radius:8px;padding:5px 12px;color:#f0d98a;font-size:12px;font-weight:700;white-space:nowrap;box-shadow:0 4px 14px rgba(0,0,0,.5);z-index:200;pointer-events:none;}
.tooltip-wrap:hover .safte-tooltip{display:block;}
.safte-tooltip::after{content:"";position:absolute;top:100%;left:50%;transform:translateX(-50%);border-left:5px solid transparent;border-right:5px solid transparent;border-top:5px solid #c9a84c;}

/* Page section */
.page-section{animation:fadeIn .35s ease;}
@keyframes fadeIn{from{opacity:0;transform:translateY(10px)}to{opacity:1;transform:translateY(0)}}
.coming-soon{display:flex;flex-direction:column;align-items:center;justify-content:center;min-height:300px;color:rgba(201,168,76,.5);font-size:18px;gap:12px;}

/* Sidebar */
.sidebar-overlay{position:fixed;top:0;left:0;right:0;bottom:0;background:rgba(0,0,0,.6);z-index:80;transition:opacity .3s;}
.sidebar{position:fixed;top:0;right:-280px;width:270px;height:100vh;background:linear-gradient(180deg,#0d1f3c,#0a1628);border-left:1px solid rgba(201,168,76,.25);z-index:90;transition:right .35s cubic-bezier(.4,0,.2,1);display:flex;flex-direction:column;box-shadow:-8px 0 30px rgba(0,0,0,.5);}
.sidebar.open{right:0;}
.sidebar-header{padding:20px 20px 16px;border-bottom:1px solid rgba(201,168,76,.15);display:flex;align-items:center;justify-content:space-between;}
.sidebar-close{background:rgba(255,255,255,.06);border:1px solid rgba(255,255,255,.1);color:#9bb5d4;width:34px;height:34px;border-radius:8px;cursor:pointer;display:flex;align-items:center;justify-content:center;font-size:18px;transition:all .2s;}
.sidebar-close:hover{background:rgba(220,38,38,.2);color:#f87171;border-color:rgba(220,38,38,.3);}
.sidebar-items{flex:1;overflow-y:auto;padding:12px 10px;}
.sidebar-item{display:flex;align-items:center;gap:12px;width:100%;padding:14px 16px;border:none;border-radius:12px;cursor:pointer;font-family:'Vazirmatn',Tahoma,sans-serif;font-size:13px;font-weight:600;color:#9bb5d4;background:transparent;transition:all .2s;margin-bottom:4px;text-align:right;}
.sidebar-item:hover{background:rgba(201,168,76,.1);color:#e8d5a3;transform:translateX(-4px);}
.sidebar-item.active{background:linear-gradient(135deg,rgba(201,168,76,.2),rgba(201,168,76,.08));color:#f0d98a;border:1px solid rgba(201,168,76,.3);}
.sidebar-item .si-icon{font-size:22px;width:32px;text-align:center;flex-shrink:0;}
.sidebar-item .si-badge{margin-right:auto;background:rgba(201,168,76,.2);color:#c9a84c;padding:2px 8px;border-radius:6px;font-size:10px;font-weight:700;}
.sidebar-footer{padding:14px 16px;border-top:1px solid rgba(255,255,255,.06);text-align:center;}
.hamburger{background:rgba(255,255,255,.06);border:1px solid rgba(201,168,76,.2);width:42px;height:42px;border-radius:10px;cursor:pointer;display:flex;flex-direction:column;align-items:center;justify-content:center;gap:5px;transition:all .2s;}
.hamburger:hover{background:rgba(201,168,76,.15);border-color:rgba(201,168,76,.4);}
.hamburger span{display:block;width:20px;height:2px;background:#c9a84c;border-radius:2px;transition:all .3s;}

/* Print */
@media print{
  @page{size:A4 portrait;margin:5mm 6mm;}
  *{-webkit-print-color-adjust:exact!important;print-color-adjust:exact!important;}
  html,body{background:#fff!important;color:#1E3A5F!important;}
  body>div{background:#fff!important;}
  .no-print{display:none!important;}
  .print-view{display:block!important;background:#fff!important;}
  .app-root{background:#fff!important;min-height:auto!important;}

  .p-header{background:#0F2347!important;border-radius:6px;padding:12px 16px;display:flex;align-items:center;justify-content:space-between;margin-bottom:10px;border-right:5px solid #B8860B;}
  .p-hright{display:flex;align-items:center;gap:10px;}
  .p-hicon{width:40px;height:40px;background:linear-gradient(135deg,#B8860B,#8B6508)!important;border-radius:7px;display:flex;align-items:center;justify-content:center;font-size:20px;}
  .p-htitle{color:#F5E6C0!important;font-size:15px;font-weight:800;}
  .p-hsub{color:#6B7C93!important;font-size:9px;margin-top:2px;}
  .p-hdate{color:#F5E6C0!important;font-size:10px;font-weight:600;text-align:left;}
  .p-hbranch{color:#6B7C93!important;font-size:9px;text-align:left;margin-top:3px;}

  .p-cards{display:flex;gap:8px;margin-bottom:10px;}
  .p-bal{flex:1;border:2px solid #B8860B!important;border-radius:6px;overflow:hidden;}
  .p-bal-hdr{background:#0F2347!important;padding:6px 10px;color:#F5E6C0!important;font-weight:800;font-size:10px;}
  .p-bal-body{padding:8px 10px;background:#FFFDF5!important;}
  .p-bal-amt{font-size:18px;font-weight:800;color:#0F2347!important;}
  .p-bal-unit{font-size:11px;color:#B8860B!important;margin-right:4px;}
  .p-bal-st{font-size:10px;font-weight:800;margin-top:4px;}

  .p-daily{flex:1.5;border:1px solid #C5D5E8!important;border-radius:6px;overflow:hidden;}
  .p-daily-hdr{background:#1E3A5F!important;padding:6px 10px;color:#fff!important;font-weight:800;font-size:10px;}
  .p-daily-body{padding:8px 10px;background:#F8FAFD!important;display:flex;}
  .p-dc{flex:1;text-align:center;padding:3px 6px;}
  .p-dc+.p-dc{border-right:1px solid #dde3ea;}
  .p-dlbl{font-size:8px;color:#6B7C93!important;margin-bottom:2px;}
  .p-dval{font-size:12px;font-weight:800;}

  .p-ttitle{font-size:11px;font-weight:800;color:#0F2347!important;margin-bottom:4px;padding-bottom:3px;border-bottom:2px solid #B8860B;display:flex;justify-content:space-between;}
  .p-ttitle span{color:#B8860B!important;font-size:9px;}

  table.p-tbl{width:100%;border-collapse:collapse;font-size:10px;}
  table.p-tbl thead tr{background:#0F2347!important;}
  table.p-tbl thead th{color:#F5E6C0!important;padding:6px 7px;font-weight:700;font-size:9.5px;text-align:center;border:1px solid #1E3A5F;}
  table.p-tbl thead th:first-child{text-align:right;}
  table.p-tbl td{padding:4px 7px;border:1px solid #dde3ea;vertical-align:middle;}
  table.p-tbl .p-sec td{font-weight:800;font-size:10px;padding:5px 8px;text-align:right;color:#F5E6C0!important;border:none;}
  table.p-tbl .p-sub td{background:#D4E6F1!important;font-weight:700;font-size:10px;padding:5px 8px;border:1px solid #85C1E9;color:#1E3A5F!important;}
  table.p-tbl .p-grand td{background:#0F2347!important;color:#F5E6C0!important;font-weight:800;font-size:12px;padding:7px 8px;border-top:2px solid #B8860B!important;}
  table.p-tbl .p-shade td{background:#EDF2F7!important;}

  .p-footer{margin-top:10px;padding-top:7px;border-top:1px solid #B8860B;display:flex;justify-content:space-between;font-size:9px;color:#6B7C93!important;}
  .p-sig{font-size:9.5px;color:#1E3A5F!important;}
  .p-sig-line{display:inline-block;width:110px;border-bottom:1px solid #999;margin-right:5px;}
}
.print-view{display:none;}
`;

// ══════════════════════════════════════════════════════════════════════════════
// CHEQUE CONSTANTS
// ══════════════════════════════════════════════════════════════════════════════
const CHEQUE_KEY = "bank_cheque_v1";
const CHEQUE_SIZES = ["۱۰ برگی", "۲۵ برگی", "۵۰ برگی", "۱۰۰ برگی"];
const SIZE_KEYS: (keyof ChequeData)[] = ["s10", "s25", "s50", "s100"];

const loadCheques = (): ChequeData => load(CHEQUE_KEY, { s10: [], s25: [], s50: [], s100: [] });
const saveCheques = (d: ChequeData) => save(CHEQUE_KEY, d);

// ══════════════════════════════════════════════════════════════════════════════
// SAFTE CONSTANTS
// ══════════════════════════════════════════════════════════════════════════════
const SAFTE_KEY = "bank_safte_v1";
const SAFTE_TYPES_KEY = "bank_safte_types_v1";

const loadSafte = (): SafteRow[] => load(SAFTE_KEY, []);
const loadSafteTypes = (): SafteType[] => load(SAFTE_TYPES_KEY, []);
const saveSafte = (d: SafteRow[]) => save(SAFTE_KEY, d);
const saveSafteTypes = (d: SafteType[]) => save(SAFTE_TYPES_KEY, d);

// ══════════════════════════════════════════════════════════════════════════════
// SETTINGS CONSTANTS
// ══════════════════════════════════════════════════════════════════════════════
const SETTINGS_KEY = "bank_settings_v1";
const defaultSettings: Settings = {
  logo: "",
  branchName: "شعبه مرکزی",
  branchCode: "1234",
  operatorName: "کاربر سیستم",
  bankName: "بانک ملی ایران",
  printHeader: "با تشکر از اعتماد شما",
  printFooter: "این رسید در دو نسخه صادر گردیده است",
  customNotes: [],
  customIranChecks: [],
  stampFeeTazmin: "",
  stampFeeBeinBank: "",
  stampFee10: "",
  stampFee25: "",
  stampFee50: "",
  stampFee100: "",
  chequeIssueFee10: "",
  chequeIssueFee25: "",
  chequeIssueFee50: "",
  chequeIssueFee100: "",
  safteCommission: "",
};

// ══════════════════════════════════════════════════════════════════════════════
// Type for safte sale to customer
// ══════════════════════════════════════════════════════════════════════════════
interface SafteSaleItem {
  rowId: number;
  jeldId: number;
  qty: number;
  label: string;
  serialStart: string;
  serialEnd: string;
  unitValue: number;
  total: number;
}

interface SafteSaleData {
  nationalId: string;
  name: string;
  paymentType: "cash" | "account";
  accountNumber: string;
  items: SafteSaleItem[];
  grandTotal: number;
}

// ══════════════════════════════════════════════════════════════════════════════
// BONDS DATA
// ══════════════════════════════════════════════════════════════════════════════
const BONDS_KEY = "bank_bonds_v1";

interface BondsData {
  tazminQty: string;
  beinBankQty: string;
  taxStampQty: string;
}

const defaultBonds: BondsData = { tazminQty: "", beinBankQty: "", taxStampQty: "" };

// ══════════════════════════════════════════════════════════════════════════════
// CARDS DATA
// ══════════════════════════════════════════════════════════════════════════════
const CARDS_KEY = "bank_cards_v1";

interface CardRow {
  id: number;
  name: string;
  qty: string;
}

// ACCOUNTING DATA keys — defined in AccountingPage section below

// ══════════════════════════════════════════════════════════════════════════════
// BACKUP / RESTORE HELPERS
// ══════════════════════════════════════════════════════════════════════════════
const ALL_KEYS = [
  STORAGE_KEY, DAILY_KEY, "bank_cheque_v1", "bank_safte_v1", "bank_safte_types_v1",
  "bank_settings_v1", "bank_bonds_v1", "bank_accounting_v1", "bank_cards_v1",
  "bank_acc250_v1", "bank_acc_cheque_v1", "bank_acc_cheque_img_v1", "bank_sibaei_v1",
  "bank_sayma_v1", "bank_favorites_v1", "bank_customers_v1", "bank_branch_info_v1"
];

async function collectAllBackupData() {
  const { dbExportAll } = await import("./db");
  const dbData = await dbExportAll();
  const merged: Record<string, unknown> = { ...dbData };

  ALL_KEYS.forEach((key) => {
    if (merged[key] !== undefined) return;
    const raw = localStorage.getItem(key);
    if (!raw) return;
    try {
      merged[key] = JSON.parse(raw);
    } catch {
      merged[key] = raw;
    }
  });

  for (let i = 0; i < localStorage.length; i++) {
    const key = localStorage.key(i);
    if (!key || !key.startsWith("bank_")) continue;
    if (merged[key] !== undefined) continue;
    const raw = localStorage.getItem(key);
    if (!raw) continue;
    try {
      merged[key] = JSON.parse(raw);
    } catch {
      merged[key] = raw;
    }
  }

  return merged;
}

async function buildBackupPayload() {
  const data = await collectAllBackupData();
  return {
    app: "Bank3",
    format: "full-backup",
    version: 2,
    exportedAt: new Date().toISOString(),
    data,
  };
}

function triggerJsonDownload(filename: string, payload: unknown) {
  const blob = new Blob([JSON.stringify(payload, null, 2)], { type: "application/json;charset=utf-8" });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  URL.revokeObjectURL(url);
}

async function restoreBackupPayload(payload: unknown) {
  if (!payload || typeof payload !== "object") return false;
  const root = payload as Record<string, unknown>;
  const allData = root.data && typeof root.data === "object"
    ? (root.data as Record<string, unknown>)
    : root;

  const { dbImportAll } = await import("./db");
  await dbImportAll(allData);
  Object.entries(allData).forEach(([key, value]) => {
    localStorage.setItem(key, JSON.stringify(value));
  });
  return true;
}

async function exportBackupFile() {
  try {
    const payload = await buildBackupPayload();
    const stamp = new Date().toISOString().slice(0, 19).replace(/[:T]/g, "-");
    triggerJsonDownload(`bank-backup-${stamp}.json`, payload);
    return true;
  } catch (e) {
    console.warn("Backup file export error:", e);
    return false;
  }
}

async function importFromBackupFile(file: File) {
  try {
    const text = await file.text();
    const payload = JSON.parse(text);
    return await restoreBackupPayload(payload);
  } catch (e) {
    console.warn("Backup file import error:", e);
    return false;
  }
}

async function exportToFolder() {
  try {
    const dirHandle = await (window as any).showDirectoryPicker({ mode: "readwrite" });
    const payload = await buildBackupPayload();
    const fileHandle = await dirHandle.getFileHandle("bank_data.json", { create: true });
    const writable = await fileHandle.createWritable();
    await writable.write(JSON.stringify(payload, null, 2));
    await writable.close();
    return true;
  } catch (e) {
    console.warn("Export error:", e);
    return false;
  }
}

async function importFromFolder() {
  try {
    const dirHandle = await (window as any).showDirectoryPicker({ mode: "read" });
    const fileHandle = await dirHandle.getFileHandle("bank_data.json");
    const file = await fileHandle.getFile();
    const text = await file.text();
    const payload = JSON.parse(text);
    return await restoreBackupPayload(payload);
  } catch (e) {
    console.warn("Import error:", e);
    return false;
  }
}

// ══════════════════════════════════════════════════════════════════════════════
// CONFIRM DIALOG
// ══════════════════════════════════════════════════════════════════════════════
function ConfirmDialog({ onOk, onCancel }: { onOk: () => void; onCancel: () => void }) {
  return (
    <div className="confirm-overlay" onClick={(e) => { if (e.target === e.currentTarget) onCancel(); }}>
      <div className="confirm-box">
        <div className="confirm-icon">🗑️</div>
        <div className="confirm-title">پاک کردن اطلاعات</div>
        <div className="confirm-msg">تمام اطلاعات صندوق پاک خواهد شد.<br />آیا مطمئنید؟</div>
        <div className="confirm-btns">
          <button className="confirm-btn-no" onClick={onCancel}>انصراف</button>
          <button className="confirm-btn-ok" onClick={onOk}>بله، پاک شود</button>
        </div>
      </div>
    </div>
  );
}

// ══════════════════════════════════════════════════════════════════════════════
// LIVE STATUS BAR
// ══════════════════════════════════════════════════════════════════════════════
function LiveStatus({ draftDaily, currentTotal }: { draftDaily: DailyData; currentTotal: number }) {
  const recv = toN(draftDaily.received);
  const paid = toN(draftDaily.paid);
  const webBal = recv - paid;
  const hasD = recv > 0 || paid > 0;
  if (!hasD) return null;

  const diff = webBal - currentTotal;
  let icon: string, txt: string, col: string, bg: string;
  if (currentTotal === 0) {
    icon = "⏳"; txt = "در انتظار ورود اسکناس‌ها..."; col = "#6a8aaa"; bg = "rgba(100,130,170,.1)";
  } else if (diff === 0) {
    icon = "✅"; txt = "صندوق خوانده شده است"; col = "#34d399"; bg = "rgba(52,211,153,.12)";
  } else if (diff < 0) {
    icon = "⚠️"; txt = `کسری صندوق: ${fmtR(Math.abs(diff))} ریال`; col = "#f87171"; bg = "rgba(248,113,113,.12)";
  } else {
    icon = "📈"; txt = `فزونی صندوق: ${fmtR(diff)} ریال`; col = "#60a5fa"; bg = "rgba(96,165,250,.12)";
  }

  return (
    <div style={{ background: bg, border: `1px solid ${col}44`, borderRadius: 10, padding: "8px 16px", marginBottom: 14, display: "flex", justifyContent: "space-between", alignItems: "center", gap: 10 }}>
      <div style={{ display: "flex", alignItems: "center", gap: 8 }}>
        <span style={{ fontSize: 16 }}>{icon}</span>
        <span style={{ color: col, fontWeight: 700, fontSize: 13 }}>{txt}</span>
      </div>
      <div style={{ display: "flex", gap: 14, fontSize: 11, color: "#6a8aaa" }}>
        <span>وب: <b style={{ color: "#93c5fd" }}>{fmtR(webBal)}</b></span>
        <span>فیزیکی: <b style={{ color: "#c9a84c" }}>{fmtR(currentTotal)}</b></span>
      </div>
    </div>
  );
}

// ══════════════════════════════════════════════════════════════════════════════
// FORMATTED INPUT WITH TOOLTIP
// ══════════════════════════════════════════════════════════════════════════════
function FormattedInput({ value, onChange, placeholder, autoFocus, className, style }: {
  value: string;
  onChange: (v: string) => void;
  placeholder?: string;
  autoFocus?: boolean;
  className?: string;
  style?: React.CSSProperties;
}) {
  const [focused, setFocused] = useState(false);
  const formatted = value ? Number(value).toLocaleString("fa-IR") : "";
  const show = focused && formatted && Number(value) > 0;

  return (
    <div style={{ position: "relative", width: "100%" }}>
      <input
        type="number"
        className={className}
        style={style}
        value={value}
        onChange={(e) => onChange(e.target.value)}
        onFocus={() => setFocused(true)}
        onBlur={() => setFocused(false)}
        placeholder={placeholder}
        autoFocus={autoFocus}
      />
      {show && (
        <div style={{
          position: "absolute", bottom: "calc(100% + 6px)", left: "50%",
          transform: "translateX(-50%)", background: "linear-gradient(135deg,#1a3a5f,#0f2347)",
          border: "1px solid #c9a84c", borderRadius: 8, padding: "5px 14px",
          color: "#f0d98a", fontWeight: 800, fontSize: 14, whiteSpace: "nowrap",
          boxShadow: "0 4px 16px rgba(0,0,0,.5)", zIndex: 100, pointerEvents: "none", direction: "ltr",
        }}>
          {formatted}
          <div style={{
            position: "absolute", top: "100%", left: "50%", transform: "translateX(-50%)",
            width: 0, height: 0, borderLeft: "6px solid transparent",
            borderRight: "6px solid transparent", borderTop: "6px solid #c9a84c",
          }} />
        </div>
      )}
    </div>
  );
}

// ══════════════════════════════════════════════════════════════════════════════
// WIZARD MODAL
// ══════════════════════════════════════════════════════════════════════════════
function WizardModal({ onFinish, onCancel }: { onFinish: (data: FundData, daily: DailyData) => void; onCancel: () => void }) {
  const [step, setStep] = useState(0);
  const [draft, setDraft] = useState<FundData>(defData());
  const [draftDaily, setDraftDaily] = useState<DailyData>(defDaily());

  const cur = step < STEPS.length ? STEPS[step] : null;
  const isSummary = step === STEPS.length;

  const tH = secTotal(draft.healthy);
  const tI = secTotal(draft.iran);
  const tW = secTotal(draft.worn);
  const tT = toN(draft.torn.rial);
  const tN = toN(draft.nickel.rial);
  const grand = tH + tI + tW + tT + tN;
  const recv = toN(draftDaily.received);
  const paid = toN(draftDaily.paid);
  const dayBal = recv - paid;

  const updateRow = (sec: keyof Pick<FundData, 'healthy' | 'iran' | 'worn'>, idx: number, field: keyof NoteRow, val: string) => {
    setDraft((prev) => ({
      ...prev,
      [sec]: prev[sec].map((r, i) => (i === idx ? { ...r, [field]: val } : r)),
    }));
  };

  const updateSpecial = (sec: 'torn' | 'nickel', val: string) =>
    setDraft((prev) => ({ ...prev, [sec]: { rial: val } }));

  const hasDaily = recv > 0 || paid > 0;
  const isTaraz = hasDaily && dayBal === grand && grand > 0;

  const next = () => {
    setStep((s) => {
      const nextStep = s + 1;
      // از مرحله ۲ به بعد (بعد از تراز روزانه)، اگر حساب تراز شد مستقیم به مرحله آخر برو
      if (nextStep >= 1 && isTaraz) {
        return STEPS.length; // مرحله summary
      }
      return nextStep;
    });
  };
  const prev = () => setStep((s) => s - 1);
  const finish = () => onFinish(draft, draftDaily);

  const allSteps = [...STEPS, { id: "summary", title: "تایید نهایی", icon: "✅", type: "summary" as const }];

  return (
    <div className="wiz-overlay" onClick={(e) => { if (e.target === e.currentTarget) onCancel(); }}>
      <div className="wiz-modal">
        <div className="wiz-progress">
          {allSteps.map((s, i) => (
            <div key={s.id} style={{ display: "flex", alignItems: "center", flex: i < allSteps.length - 1 ? 1 : "0 0 auto", gap: 6 }}>
              <div className={`wiz-step-dot ${i < step ? "done" : i === step ? "active" : "todo"}`}>
                {i < step ? "✓" : s.icon}
              </div>
              {i < allSteps.length - 1 && <div className={`wiz-step-line ${i < step ? "done" : ""}`} />}
            </div>
          ))}
        </div>

        <div className="wiz-header">
          <div className="wiz-header-title">
            <span style={{ fontSize: 20 }}>{isSummary ? "✅" : cur?.icon}</span>
            {isSummary ? "تایید نهایی اطلاعات" : cur?.title}
          </div>
          <div className="wiz-header-sub">
            {isSummary ? "لطفاً اطلاعات وارد شده را بررسی و تایید کنید" : `مرحله ${step + 1} از ${STEPS.length + 1}`}
          </div>
        </div>

        <div className="wiz-body" key={step}>
          {!isSummary && cur?.type === "table" && (
            <div>
              <LiveStatus draftDaily={draftDaily} currentTotal={grand} />
              <table className="wiz-table">
                <thead>
                  <tr>
                    <th>نام اسکناس</th><th>بسته</th><th>تعداد</th><th>جمع برگ</th><th>ارزش ریالی</th>
                  </tr>
                </thead>
                <tbody>
                  {(draft[cur.id as keyof Pick<FundData, 'healthy' | 'iran' | 'worn'>] as NoteRow[]).map((r, idx) => {
                    const { sheets, rv } = calcRow(r);
                    return (
                      <tr key={idx}>
                        <td style={{ color: "#c9a84c", fontWeight: 700, textAlign: "right" }}>{r.name}</td>
                        <td><input className="wiz-inp" type="number" defaultValue={r.bundles || ""} placeholder="0" autoFocus={idx === 0} onBlur={(e) => updateRow(cur.id as 'healthy' | 'iran' | 'worn', idx, "bundles", e.target.value)} /></td>
                        <td><input className="wiz-inp" type="number" defaultValue={r.count || ""} placeholder="0" onBlur={(e) => updateRow(cur.id as 'healthy' | 'iran' | 'worn', idx, "count", e.target.value)} /></td>
                        <td style={{ color: "#7dd3fc", fontWeight: 600 }}>{sheets > 0 ? fmtR(sheets) : "—"}</td>
                        <td style={{ color: "#86efac", fontWeight: 700 }}>{rv > 0 ? fmtR(rv) : "—"}</td>
                      </tr>
                    );
                  })}
                </tbody>
              </table>
              <div className="wiz-subtotal">
                <span className="wiz-subtotal-lbl">جمع {cur.title}</span>
                <span className="wiz-subtotal-val">{fmtR(secTotal(draft[cur.id as keyof Pick<FundData, 'healthy' | 'iran' | 'worn'>] as NoteRow[])) || "۰"} ریال</span>
              </div>
            </div>
          )}

          {!isSummary && cur?.type === "single" && (
            <div>
              <LiveStatus draftDaily={draftDaily} currentTotal={grand} />
              <div className="wiz-single">
                <label>{cur.title} — ارزش ریالی را وارد کنید</label>
                <FormattedInput value={(draft[cur.id as 'torn' | 'nickel'] as { rial: string }).rial} onChange={(val) => updateSpecial(cur.id as 'torn' | 'nickel', val)} placeholder="۰" autoFocus className="wiz-single-inp" />
                <div style={{ color: "#5a7a9a", fontSize: 12 }}>محاسباتی ندارد — مبلغ مستقیم وارد شود</div>
              </div>
            </div>
          )}

          {!isSummary && cur?.type === "daily" && (
            <div className="wiz-daily-grid">
              <div className="wiz-daily-field">
                <label style={{ color: "#86efac" }}>دریافتی روز (ریال)</label>
                <FormattedInput value={draftDaily.received} onChange={(val) => setDraftDaily((p) => ({ ...p, received: val }))} placeholder="مبلغ دریافتی" autoFocus style={{ background: "rgba(255,255,255,.08)", border: "1px solid rgba(100,160,255,.3)", borderRadius: 8, color: "#e8d5a3", padding: "10px 14px", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 14, width: "100%", textAlign: "center" }} />
                {toN(draftDaily.received) > 0 && <div style={{ color: "#86efac", fontSize: 12, fontWeight: 700, marginTop: 4, textAlign: "center", direction: "ltr" }}>{fmtR(toN(draftDaily.received))} ریال</div>}
              </div>
              <div className="wiz-daily-field">
                <label style={{ color: "#f87171" }}>پرداختی روز (ریال)</label>
                <FormattedInput value={draftDaily.paid} onChange={(val) => setDraftDaily((p) => ({ ...p, paid: val }))} placeholder="مبلغ پرداختی" style={{ background: "rgba(255,255,255,.08)", border: "1px solid rgba(248,113,113,.3)", borderRadius: 8, color: "#e8d5a3", padding: "10px 14px", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 14, width: "100%", textAlign: "center" }} />
                {toN(draftDaily.paid) > 0 && <div style={{ color: "#f87171", fontSize: 12, fontWeight: 700, marginTop: 4, textAlign: "center", direction: "ltr" }}>{fmtR(toN(draftDaily.paid))} ریال</div>}
              </div>
            </div>
          )}

          {isSummary && (
            <div className="wiz-summary">
              {[{ label: "✅ اسکناس‌های سالم", val: tH }, { label: "🏷️ ایران چک", val: tI }, { label: "🔴 اسکناس‌های فرسوده", val: tW }, { label: "⚠️ اسکناس‌های تکیه و ناقص", val: tT }, { label: "🪙 نیکل", val: tN }].map((r, i) => (
                <div key={i} className="wiz-sum-row"><span className="wiz-sum-lbl">{r.label}</span><span className="wiz-sum-val">{r.val > 0 ? fmtR(r.val) + " ریال" : "—"}</span></div>
              ))}
              <div className="wiz-sum-grand"><span className="wiz-sum-grand-lbl">💰 جمع کل موجودی صندوق</span><span className="wiz-sum-grand-val">{fmtR(grand)} ریال</span></div>

              {(recv > 0 || paid > 0) && (() => {
                const diff = dayBal - grand;
                let icon: string, statusTitle: string, statusDetail: string, col: string;
                if (diff === 0) { icon = "✅"; col = "#34d399"; statusTitle = "صندوق خوانده شده است"; statusDetail = "موجودی فیزیکی با موجودی وب برابر است"; }
                else if (diff < 0) { icon = "⚠️"; col = "#f87171"; statusTitle = "صندوق کسری دارد"; statusDetail = `موجودی فیزیکی ${fmtR(Math.abs(diff))} ریال بیشتر از موجودی وب است`; }
                else { icon = "📈"; col = "#60a5fa"; statusTitle = "صندوق فزونی دارد"; statusDetail = `موجودی فیزیکی ${fmtR(diff)} ریال کمتر از موجودی وب است`; }
                return (
                  <div style={{ border: `1px solid ${col}55`, borderRadius: 12, overflow: "hidden", marginTop: 2 }}>
                    <div style={{ background: `${col}18`, padding: "8px 14px", borderBottom: `1px solid ${col}33` }}><div style={{ color: "#9bb5d4", fontSize: 11, marginBottom: 2 }}>مقایسه موجودی</div></div>
                    <div style={{ padding: "10px 14px", display: "flex", flexDirection: "column", gap: 7 }}>
                      <div style={{ display: "flex", justifyContent: "space-between", fontSize: 12 }}><span style={{ color: "#6a8aaa" }}>دریافتی روز اسناد</span><span style={{ color: "#86efac", fontWeight: 700, direction: "ltr" }}>{fmtR(recv)} ریال</span></div>
                      <div style={{ display: "flex", justifyContent: "space-between", fontSize: 12 }}><span style={{ color: "#6a8aaa" }}>پرداختی روز اسناد</span><span style={{ color: "#f87171", fontWeight: 700, direction: "ltr" }}>{fmtR(paid)} ریال</span></div>
                      <div style={{ display: "flex", justifyContent: "space-between", fontSize: 12, borderTop: "1px solid rgba(255,255,255,.07)", paddingTop: 7 }}><span style={{ color: "#93c5fd", fontWeight: 600 }}>موجودی وب</span><span style={{ color: "#93c5fd", fontWeight: 800, direction: "ltr" }}>{fmtR(dayBal)} ریال</span></div>
                      <div style={{ display: "flex", justifyContent: "space-between", fontSize: 12 }}><span style={{ color: "#c9a84c", fontWeight: 600 }}>موجودی فیزیکی</span><span style={{ color: "#c9a84c", fontWeight: 800, direction: "ltr" }}>{fmtR(grand)} ریال</span></div>
                      {diff !== 0 && <div style={{ display: "flex", justifyContent: "space-between", fontSize: 12, borderTop: "1px solid rgba(255,255,255,.07)", paddingTop: 7 }}><span style={{ color: "#6a8aaa" }}>اختلاف</span><span style={{ color: col, fontWeight: 800, direction: "ltr" }}>{fmtR(Math.abs(diff))} ریال</span></div>}
                    </div>
                    <div style={{ background: `${col}22`, borderTop: `1px solid ${col}44`, padding: "10px 14px", textAlign: "center" }}><div style={{ color: col, fontWeight: 800, fontSize: 15 }}>{icon} {statusTitle}</div><div style={{ color: `${col}bb`, fontSize: 11, marginTop: 3 }}>{statusDetail}</div></div>
                  </div>
                );
              })()}
            </div>
          )}
        </div>

        <div className="wiz-footer">
          <button className="wiz-btn wiz-btn-cancel" onClick={onCancel}>انصراف</button>
          <div style={{ display: "flex", gap: 10 }}>
            {step > 0 && <button className="wiz-btn wiz-btn-prev" onClick={prev}>← قبلی</button>}
            {!isSummary ? <button className="wiz-btn wiz-btn-next" onClick={next}>بعدی ←</button> : <button className="wiz-btn wiz-btn-finish" onClick={finish}>✔ تایید و ذخیره</button>}
          </div>
        </div>
      </div>
    </div>
  );
}

// ══════════════════════════════════════════════════════════════════════════════
// SPLASH SCREEN
// ══════════════════════════════════════════════════════════════════════════════
function SplashScreen({ onFinish }: { onFinish: () => void }) {
  const [step, setStep] = useState(0); // 0=icon, 1=text, 2=ready

  useState(() => {
    setTimeout(() => setStep(1), 600);
    setTimeout(() => setStep(2), 2000);
    setTimeout(() => onFinish(), 4000);
  });

  return (
    <div onClick={step >= 1 ? onFinish : undefined} style={{ position: "fixed", top: 0, left: 0, right: 0, bottom: 0, zIndex: 9999, background: "linear-gradient(135deg, #0a1628 0%, #0f2347 50%, #0a1628 100%)", display: "flex", flexDirection: "column", alignItems: "center", justifyContent: "center", fontFamily: "'Vazirmatn','Tahoma',sans-serif", direction: "rtl", cursor: step >= 1 ? "pointer" : "default", overflow: "hidden" }}>
      <style>{`
        @keyframes splashIconIn{0%{opacity:0;transform:scale(0) rotate(-180deg)}60%{opacity:1;transform:scale(1.2) rotate(10deg)}100%{transform:scale(1) rotate(0deg)}}
        @keyframes splashGlow{0%,100%{box-shadow:0 0 30px rgba(201,168,76,.2), 0 0 60px rgba(201,168,76,.1)}50%{box-shadow:0 0 50px rgba(201,168,76,.5), 0 0 100px rgba(201,168,76,.2)}}
        @keyframes splashTextIn{from{opacity:0;transform:translateY(30px);letter-spacing:20px}to{opacity:1;transform:translateY(0);letter-spacing:2px}}
        @keyframes splashSubIn{from{opacity:0;transform:translateY(15px)}to{opacity:1;transform:translateY(0)}}
        @keyframes splashLineExpand{from{width:0}to{width:200px}}
        @keyframes splashEnterPulse{0%,100%{opacity:.6;transform:scale(1)}50%{opacity:1;transform:scale(1.05)}}
        @keyframes splashParticle{0%{opacity:0;transform:translate(0,0) scale(0)}40%{opacity:.8}100%{opacity:0;transform:translate(var(--tx),var(--ty)) scale(1)}}
        @keyframes splashRing{0%{opacity:.6;transform:scale(.8)}100%{opacity:0;transform:scale(2.5)}}
      `}</style>

      {/* حلقه‌های نورانی پشت آیکون */}
      <div style={{ position: "absolute", width: 200, height: 200, borderRadius: "50%", border: "1px solid rgba(201,168,76,.15)", animation: "splashRing 3s ease-out infinite" }} />
      <div style={{ position: "absolute", width: 200, height: 200, borderRadius: "50%", border: "1px solid rgba(201,168,76,.1)", animation: "splashRing 3s ease-out infinite 1s" }} />

      {/* ذرات تزئینی */}
      {Array.from({ length: 12 }, (_, i) => {
        const angle = (i * 30) * (Math.PI / 180);
        const tx = Math.cos(angle) * 120;
        const ty = Math.sin(angle) * 120;
        return <div key={i} style={{ position: "absolute", width: 4, height: 4, borderRadius: "50%", background: "rgba(201,168,76,.6)", animation: `splashParticle 2.5s ease-out infinite ${i * 0.15}s`, "--tx": `${tx}px`, "--ty": `${ty}px` } as any} />;
      })}

      {/* آیکون اصلی */}
      <div style={{
        width: 100, height: 100, borderRadius: 24,
        background: "linear-gradient(135deg, #c9a84c, #a07830)",
        display: "flex", alignItems: "center", justifyContent: "center",
        fontSize: 50, marginBottom: 30,
        animation: "splashIconIn .8s cubic-bezier(.34,1.56,.64,1) both, splashGlow 2s ease-in-out infinite 1s",
      }}>🏦</div>

      {/* متن خوش‌آمدگویی */}
      {step >= 1 && (
        <div style={{ textAlign: "center" }}>
          <div style={{
            fontSize: 32, fontWeight: 800, color: "transparent",
            background: "linear-gradient(90deg, #f0d98a, #c9a84c, #f0d98a)",
            backgroundSize: "200% 100%",
            WebkitBackgroundClip: "text", backgroundClip: "text",
            animation: "splashTextIn .8s cubic-bezier(.22,1,.36,1) both",
            marginBottom: 12,
          }}>
            به سامانه خدمات بانکی خوش آمدید
          </div>

          {/* خط تزئینی */}
          <div style={{ margin: "0 auto 16px", height: 2, background: "linear-gradient(90deg, transparent, #c9a84c, transparent)", animation: "splashLineExpand 1s ease both .3s", overflow: "hidden" }} />

          <div style={{ color: "#6a8aaa", fontSize: 14, animation: "splashSubIn .6s ease both .5s" }}>
            Bank Services Management System
          </div>
        </div>
      )}

      {/* دکمه ورود */}
      {step >= 2 && (
        <div style={{
          marginTop: 40,
          background: "rgba(201,168,76,.08)", border: "1px solid rgba(201,168,76,.25)",
          borderRadius: 14, padding: "12px 36px",
          color: "#c9a84c", fontSize: 14, fontWeight: 700,
          animation: "splashSubIn .5s ease both, splashEnterPulse 2s ease-in-out infinite 1s",
          cursor: "pointer",
        }}>
          برای ورود کلیک کنید
        </div>
      )}
    </div>
  );
}

// ══════════════════════════════════════════════════════════════════════════════
// HOME PAGE
// ══════════════════════════════════════════════════════════════════════════════
function HomePage({ settings, showCalendar, setShowCalendar, menuItems, goTo, favorites, toggleFavorite }: { settings: Settings; showCalendar: boolean; setShowCalendar: (v: boolean) => void; menuItems: { id: Page; icon: string; title: string }[]; goTo: (p: Page) => void; favorites: string[]; toggleFavorite: (id: string) => void }) {
  const [time, setTime] = useState(new Date());
  const [search, setSearch] = useState("");

  useState(() => {
    const timer = setInterval(() => setTime(new Date()), 1000);
    return () => clearInterval(timer);
  });

  const hours = time.getHours();
  const minutes = time.getMinutes();
  const seconds = time.getSeconds();
  const h12 = hours % 12 || 12;
  const secDeg = seconds * 6;
  const minDeg = minutes * 6 + seconds * 0.1;
  const hrDeg = h12 * 30 + minutes * 0.5;

  // تقویم شمسی آفلاین
  const gregorianToJalali = (gy: number, gm: number, gd: number) => {
    const gDaysInMonth = [0, 31, 59, 90, 120, 151, 181, 212, 243, 273, 304, 334];
    let gy2 = (gm > 2) ? (gy + 1) : gy;
    let days = 355666 + (365 * gy) + Math.floor((gy2 + 3) / 4) - Math.floor((gy2 + 99) / 100) + Math.floor((gy2 + 399) / 400) + gd + gDaysInMonth[gm - 1];
    let jy = -1595 + (33 * Math.floor(days / 12053));
    days %= 12053;
    jy += 4 * Math.floor(days / 1461);
    days %= 1461;
    if (days > 365) { jy += Math.floor((days - 1) / 365); days = (days - 1) % 365; }
    let jm, jd;
    if (days < 186) { jm = 1 + Math.floor(days / 31); jd = 1 + (days % 31); }
    else { days -= 186; jm = 7 + Math.floor(days / 30); jd = 1 + (days % 30); }
    return { jy, jm, jd };
  };

  const jalaliMonthDays = (jy: number, jm: number) => {
    if (jm <= 6) return 31;
    if (jm <= 11) return 30;
    const isLeap = [1, 5, 9, 13, 17, 22, 26, 30].includes(jy % 33);
    return isLeap ? 30 : 29;
  };

  const jalaliToWeekday = (jy: number, jm: number, jd: number) => {
    const jDaysInMonth = [0, 0, 31, 62, 93, 124, 155, 186, 216, 246, 276, 306, 336];
    let totalDays = (jy - 1) * 365 + Math.floor(((jy - 1) * 8 + 21) / 33) + jDaysInMonth[jm] + jd;
    return (totalDays + 4) % 7; // 0=شنبه
  };

  const jalaliMonthNames = ["فروردین", "اردیبهشت", "خرداد", "تیر", "مرداد", "شهریور", "مهر", "آبان", "آذر", "دی", "بهمن", "اسفند"];
  const weekDayNames = ["ش", "ی", "د", "س", "چ", "پ", "ج"];

  const now = new Date();
  const { jy, jm, jd } = gregorianToJalali(now.getFullYear(), now.getMonth() + 1, now.getDate());
  const daysInMonth = jalaliMonthDays(jy, jm);
  const firstDayWeekday = jalaliToWeekday(jy, jm, 1);
  const calendarCells: (number | null)[] = [];
  for (let i = 0; i < firstDayWeekday; i++) calendarCells.push(null);
  for (let d = 1; d <= daysInMonth; d++) calendarCells.push(d);
  while (calendarCells.length % 7 !== 0) calendarCells.push(null);

  const calendarView = (
    <div style={{ background: "linear-gradient(145deg,rgba(15,35,71,.97),rgba(10,22,40,.99))", border: "2px solid rgba(201,168,76,.3)", borderRadius: 18, padding: "16px 18px", minWidth: 320, boxShadow: "0 8px 30px rgba(0,0,0,.45)" }}>
      <div style={{ display: "flex", justifyContent: "center", alignItems: "center", gap: 12, marginBottom: 14 }}>
        <div style={{ color: "#f0d98a", fontWeight: 800, fontSize: 18 }}>{jalaliMonthNames[jm - 1]} {jy.toLocaleString("fa-IR")}</div>
      </div>
      <div style={{ display: "grid", gridTemplateColumns: "repeat(7,1fr)", gap: 4, marginBottom: 6 }}>
        {weekDayNames.map((d, i) => (
          <div key={i} style={{ textAlign: "center", color: i === 6 ? "#f87171" : "#6a8aaa", fontSize: 11, fontWeight: 700, padding: "4px 0" }}>{d}</div>
        ))}
      </div>
      <div style={{ display: "grid", gridTemplateColumns: "repeat(7,1fr)", gap: 3 }}>
        {calendarCells.map((day, i) => {
          const isToday = day === jd;
          const isFriday = i % 7 === 6;
          return (
            <div key={i} style={{
              textAlign: "center", padding: "8px 0", borderRadius: 8, fontSize: 13, fontWeight: isToday ? 800 : 600,
              color: isToday ? "#fff" : isFriday ? "#f87171" : "#e8d5a3",
              background: isToday ? "linear-gradient(135deg,#c9a84c,#a07830)" : day ? "rgba(255,255,255,.04)" : "transparent",
              boxShadow: isToday ? "0 2px 10px rgba(201,168,76,.4)" : "none",
              minHeight: 34, display: "flex", alignItems: "center", justifyContent: "center",
            }}>
              {day ? day.toLocaleString("fa-IR") : ""}
            </div>
          );
        })}
      </div>
    </div>
  );

  // آیتم‌های قابل جستجو — منوهای اصلی + زیرمنوها + درخواست‌ها
  const allSearchItems: { id: string; icon: string; title: string; sub?: string; page?: Page }[] = [
    ...menuItems.filter(m => m.id !== "home").map(m => ({ ...m, id: m.id as string })),
    { id: "fund", icon: "💰", title: "مدیریت صندوق", sub: "شمارش و تراز وجوه نقد" },
    { id: "cheque", icon: "📄", title: "مدیریت چک", sub: "ورود و تحویل دسته چک" },
    { id: "safte", icon: "📜", title: "مدیریت سفته", sub: "ورود و فروش سفته" },
    { id: "bonds", icon: "📊", title: "مدیریت اوراق", sub: "اوراق بهادار و مشارکتی" },
    { id: "cards", icon: "💳", title: "مدیریت کارت‌ها", sub: "کارت‌های بانکی مشتریان" },
    { id: "situation", icon: "🖨️", title: "چاپ سیتواسیون شعبه", sub: "گزارش کامل نقدی و غیرنقدی" },
    // درخواست‌ها
    { id: "req_reqEbtal", icon: "❌", title: "درخواست ابطال لاشه چک", sub: "درخواست‌ها", page: "reqEbtal" as Page },
    { id: "req_rafeso", icon: "✅", title: "درخواست رفع سوء اثر", sub: "درخواست‌ها", page: "rafeso" as Page },
    { id: "req_reqSafte", icon: "📋", title: "درخواست سفته", sub: "درخواست‌ها", page: "reqSafte" as Page },
    { id: "req_soratHesab", icon: "📊", title: "درخواست صورت حساب", sub: "درخواست‌ها", page: "soratHesab" as Page },
    { id: "req_sahmeErs", icon: "📜", title: "سهم ارث", sub: "درخواست‌ها", page: "sahmeErs" as Page },
    { id: "req_sanad", icon: "📋", title: "صدور سند", sub: "درخواست‌ها", page: "sanad" as Page },
  ];

  const q = search.trim();
  const searchResults = q
    ? allSearchItems.filter(item =>
        item.title.includes(q) || (item.sub && item.sub.includes(q))
      )
    : [];

  return (
    <div className="page-section" style={{ display: "flex", flexDirection: "column", minHeight: "70vh", position: "relative" }}>
      {showCalendar && (
        <div className="wiz-overlay" onClick={(e) => { if (e.target === e.currentTarget) setShowCalendar(false); }}>
          <div className="wiz-modal" style={{ maxWidth: 420, background: "transparent", border: "none", boxShadow: "none" }} onClick={e => e.stopPropagation()}>
            <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 12, padding: "0 8px" }}>
              <div style={{ color: "#f0d98a", fontWeight: 800, fontSize: 16 }}>📅 تقویم ماه</div>
              <button onClick={() => setShowCalendar(false)} style={{ background: "rgba(255,255,255,.06)", border: "1px solid rgba(255,255,255,.12)", color: "#9bb5d4", borderRadius: 8, padding: "6px 12px", cursor: "pointer", fontFamily: "'Vazirmatn',Tahoma,sans-serif" }}>بستن</button>
            </div>
            {calendarView}
          </div>
        </div>
      )}

      {/* جستجوی منوها */}
      <div style={{ maxWidth: 500, width: "100%", margin: "0 auto", paddingTop: 40 }}>
        <div style={{ position: "relative" }}>
          <input
            type="text"
            value={search}
            onChange={(e) => setSearch(e.target.value)}
            placeholder="🔍  جستجوی منوها... (مثلاً: صندوق، چک، سفته، حسابداری)"
            style={{
              width: "100%",
              background: "rgba(255,255,255,.07)",
              border: "1px solid rgba(201,168,76,.3)",
              borderRadius: 14,
              color: "#e8d5a3",
              padding: "14px 20px",
              paddingLeft: search ? "40px" : "20px",
              fontFamily: "'Vazirmatn',Tahoma,sans-serif",
              fontSize: 14,
              outline: "none",
              transition: "all .3s",
            }}
            onFocus={(e) => { (e.target as HTMLInputElement).style.borderColor = "rgba(201,168,76,.6)"; (e.target as HTMLInputElement).style.boxShadow = "0 0 20px rgba(201,168,76,.15)"; }}
            onBlur={(e) => { (e.target as HTMLInputElement).style.borderColor = "rgba(201,168,76,.3)"; (e.target as HTMLInputElement).style.boxShadow = "none"; }}
          />
          {search && (
            <button
              onClick={() => setSearch("")}
              style={{ position: "absolute", left: 14, top: "50%", transform: "translateY(-50%)", background: "none", border: "none", color: "#9bb5d4", cursor: "pointer", fontSize: 18, fontFamily: "'Vazirmatn',Tahoma,sans-serif" }}
            >×</button>
          )}
        </div>

        {/* نتایج جستجو */}
        {q && (
          <div style={{ marginTop: 12, background: "rgba(10,22,40,.8)", border: "1px solid rgba(201,168,76,.2)", borderRadius: 14, overflow: "hidden" }}>
            {searchResults.length === 0 ? (
              <div style={{ padding: "24px 20px", textAlign: "center", color: "#5a7a9a", fontSize: 13 }}>
                نتیجه‌ای برای «{q}» یافت نشد
              </div>
            ) : (
              searchResults.map((item, idx) => (
                <button
                  key={`${item.id}-${idx}`}
                   onClick={() => { goTo((item.page || item.id) as Page); setSearch(""); }}
                   style={{
                     width: "100%",
                     display: "flex",
                    alignItems: "center",
                    gap: 14,
                    padding: "14px 20px",
                    background: "transparent",
                    border: "none",
                    borderBottom: idx < searchResults.length - 1 ? "1px solid rgba(255,255,255,.06)" : "none",
                    cursor: "pointer",
                    fontFamily: "'Vazirmatn',Tahoma,sans-serif",
                    textAlign: "right",
                    transition: "all .15s",
                  }}
                  onMouseEnter={e => { (e.currentTarget as HTMLElement).style.background = "rgba(201,168,76,.08)"; }}
                  onMouseLeave={e => { (e.currentTarget as HTMLElement).style.background = "transparent"; }}
                >
                  <div style={{ width: 42, height: 42, background: "linear-gradient(135deg,rgba(201,168,76,.15),rgba(201,168,76,.05))", border: "1px solid rgba(201,168,76,.2)", borderRadius: 10, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 22, flexShrink: 0 }}>{item.icon}</div>
                  <div>
                    <div style={{ color: "#e8d5a3", fontWeight: 700, fontSize: 14 }}>{item.title}</div>
                    {item.sub && <div style={{ color: "#5a7a9a", fontSize: 11, marginTop: 2 }}>{item.sub}</div>}
                  </div>
                </button>
              ))
            )}
          </div>
        )}
      </div>

      {/* میانبرهای ستاره‌دار */}
      {favorites.length > 0 && !q && (
        <div style={{ maxWidth: 600, width: "100%", margin: "0 auto", marginTop: 28 }}>
          <div style={{ display: "flex", alignItems: "center", gap: 8, marginBottom: 14 }}>
            <span style={{ fontSize: 18 }}>⭐</span>
            <span style={{ color: "#f0d98a", fontWeight: 800, fontSize: 15 }}>میانبرهای شما</span>
            <span style={{ color: "#5a7a9a", fontSize: 11 }}>({favorites.length} مورد)</span>
          </div>
          <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fill,minmax(160px,1fr))", gap: 12 }}>
            {favorites.map(favId => {
              const item = allSearchItems.find(s => s.id === favId) || menuItems.find(m => m.id === favId);
              if (!item) return null;
              return (
                <div key={favId} style={{ position: "relative" }}>
                  <button
                    onClick={(e) => { e.stopPropagation(); toggleFavorite(favId); }}
                    title="حذف از میانبرها"
                    style={{ position: "absolute", top: 6, left: 6, zIndex: 10, background: "none", border: "none", cursor: "pointer", fontSize: 14, filter: "drop-shadow(0 0 4px rgba(250,204,21,.5))" }}
                  >⭐</button>
                  <button
                    onClick={() => { goTo(((item as any).page || item.id) as Page); setSearch(""); }}
                    style={{
                      width: "100%",
                      background: "linear-gradient(145deg,rgba(15,35,71,.9),rgba(10,22,40,.95))",
                      border: "1px solid rgba(250,204,21,.25)",
                      borderRadius: 14,
                      padding: "20px 16px",
                      cursor: "pointer",
                      display: "flex",
                      flexDirection: "column",
                      alignItems: "center",
                      gap: 10,
                      textAlign: "center",
                      fontFamily: "'Vazirmatn',Tahoma,sans-serif",
                      transition: "all .2s",
                    }}
                    onMouseEnter={e => { (e.currentTarget as HTMLElement).style.transform = "translateY(-4px)"; (e.currentTarget as HTMLElement).style.borderColor = "rgba(250,204,21,.5)"; (e.currentTarget as HTMLElement).style.boxShadow = "0 8px 24px rgba(0,0,0,.3)"; }}
                    onMouseLeave={e => { (e.currentTarget as HTMLElement).style.transform = "translateY(0)"; (e.currentTarget as HTMLElement).style.borderColor = "rgba(250,204,21,.25)"; (e.currentTarget as HTMLElement).style.boxShadow = "none"; }}
                  >
                    <div style={{ width: 44, height: 44, background: "linear-gradient(135deg,rgba(250,204,21,.12),rgba(250,204,21,.04))", border: "1px solid rgba(250,204,21,.2)", borderRadius: 12, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 22 }}>{item.icon}</div>
                    <div style={{ color: "#e8d5a3", fontWeight: 700, fontSize: 13 }}>{item.title}</div>
                  </button>
                </div>
              );
            })}
          </div>
        </div>
      )}

      <div style={{ flex: 1 }} />

      {/* ساعت — پایین سمت چپ */}
      <div style={{ position: "absolute", bottom: 60, left: 0 }}>
        <div style={{ width: 150, height: 150, borderRadius: "50%", background: "linear-gradient(145deg,rgba(15,35,71,.95),rgba(10,22,40,.98))", border: "3px solid rgba(201,168,76,.4)", boxShadow: "0 8px 40px rgba(0,0,0,.5), inset 0 0 30px rgba(201,168,76,.05)", position: "relative", display: "flex", alignItems: "center", justifyContent: "center", flexShrink: 0 }}>
          {[12,1,2,3,4,5,6,7,8,9,10,11].map((n, i) => {
            const angle = (i * 30 - 90) * (Math.PI / 180);
            const x = 50 + 40 * Math.cos(angle);
            const y = 50 + 40 * Math.sin(angle);
            return <span key={n} style={{ position: "absolute", left: `${x}%`, top: `${y}%`, transform: "translate(-50%,-50%)", color: n % 3 === 0 ? "#c9a84c" : "#5a7a9a", fontSize: n % 3 === 0 ? 13 : 9, fontWeight: n % 3 === 0 ? 800 : 600 }}>{n}</span>;
          })}
          {Array.from({ length: 60 }, (_, i) => {
            const isMajor = i % 5 === 0;
            return <div key={i} style={{ position: "absolute", width: isMajor ? 2 : 1, height: isMajor ? 7 : 3, background: isMajor ? "rgba(201,168,76,.6)" : "rgba(201,168,76,.2)", top: isMajor ? 5 : 7, left: "50%", transformOrigin: `0 ${75 - (isMajor ? 5 : 7)}px`, transform: `translateX(-50%) rotate(${i * 6}deg)` }} />;
          })}
          <div style={{ position: "absolute", width: 3, height: 36, background: "linear-gradient(to top, #c9a84c, #f0d98a)", borderRadius: 4, bottom: "50%", left: "calc(50% - 1.5px)", transformOrigin: "bottom center", transform: `rotate(${hrDeg}deg)`, zIndex: 3 }} />
          <div style={{ position: "absolute", width: 2, height: 48, background: "linear-gradient(to top, #93c5fd, #60a5fa)", borderRadius: 3, bottom: "50%", left: "calc(50% - 1px)", transformOrigin: "bottom center", transform: `rotate(${minDeg}deg)`, zIndex: 4 }} />
          <div style={{ position: "absolute", width: 1.5, height: 54, background: "linear-gradient(to top, #f87171, #ef4444)", borderRadius: 2, bottom: "50%", left: "calc(50% - 0.75px)", transformOrigin: "bottom center", transform: `rotate(${secDeg}deg)`, zIndex: 5 }} />
          <div style={{ position: "absolute", width: 7, height: 7, borderRadius: "50%", background: "radial-gradient(circle, #c9a84c, #a07830)", boxShadow: "0 0 8px rgba(201,168,76,.5)", zIndex: 6 }} />
        </div>
      </div>

      <div style={{ marginTop: "auto", paddingTop: 30, paddingBottom: 10, textAlign: "center", width: "100%" }}>
        <div style={{ height: 1, background: "linear-gradient(90deg, transparent, rgba(201,168,76,.3), transparent)", marginBottom: 16 }} />
        <p style={{ color: "#5a7a9a", fontSize: 12 }}>طراحی و توسعه: <span style={{ color: "#c9a84c", fontWeight: 700 }}>مصطفی صفاخیل</span></p>
      </div>
    </div>
  );
}

// ══════════════════════════════════════════════════════════════════════════════
// FUND PAGE
// ══════════════════════════════════════════════════════════════════════════════
function FundPage({ fundData, setFundData, fundDaily, setFundDaily }: { fundData: FundData; setFundData: React.Dispatch<React.SetStateAction<FundData>>; fundDaily: DailyData; setFundDaily: React.Dispatch<React.SetStateAction<DailyData>>; }) {
  const data = fundData;
  const daily = fundDaily;
  const [showWiz, setShowWiz] = useState(false);
  const [showConfirm, setShowConfirm] = useState(false);
  const [saved, setSaved] = useState(false);

  const tH = secTotal(data.healthy), tI = secTotal(data.iran), tW = secTotal(data.worn);
  const tT = toN(data.torn.rial), tN = toN(data.nickel.rial);
  const grand = tH + tI + tW + tT + tN;
  const recv = toN(daily.received), paid = toN(daily.paid);
  const dayBal = recv - paid, diff = dayBal - grand, hasD = recv > 0 || paid > 0;

  const status = () => {
    if (!hasD) return null;
    if (diff === 0) return { txt: "✅ حساب تراز می‌باشد", cls: "st-traz" };
    if (diff < 0) return { txt: `⚠️ کسر صندوق دارید  (${fmtR(Math.abs(diff))} ریال)`, cls: "st-kasr" };
    return { txt: `📈 فزونی صندوق دارید  (${fmtR(diff)} ریال)`, cls: "st-fozoni" };
  };
  const st = status();

  const handleWizFinish = (newData: FundData, newDaily: DailyData) => {
    save(STORAGE_KEY, newData); setFundData(newData);
    save(DAILY_KEY, newDaily); setFundDaily(newDaily);
    setShowWiz(false); setSaved(true);
    setTimeout(() => setSaved(false), 3000);
  };

  const handleClear = () => setShowConfirm(true);
  const doClear = () => {
    const d = defData(), dl = defDaily();
    save(STORAGE_KEY, d); save(DAILY_KEY, dl);
    setFundData(d); setFundDaily(dl);
    setSaved(false); setShowConfirm(false);
  };

  const SecHdr = ({ icon, label }: { icon: string; label: string }) => <tr className="sec-hdr"><td colSpan={6}>{icon} {label}</td></tr>;
  const SubRow = ({ label, total }: { label: string; total: number }) => <tr className="sub-row"><td colSpan={5} style={{ textAlign: "right", paddingRight: 20 }}>جمع {label}</td><td style={{ fontWeight: 800 }}>{total > 0 ? fmtR(total) : "—"}</td></tr>;
  const StdRows = ({ sec, rowCls, nameColor }: { sec: 'healthy' | 'worn'; rowCls: string; nameColor: string }) => data[sec].map((r, i) => { const { sheets, rv } = calcRow(r); return (<tr key={i} className={rowCls}><td style={{ color: "#5a7a9a", fontSize: 12 }}>{i + 1}</td><td style={{ color: nameColor, fontWeight: 700 }}>{r.name}</td><td style={{ color: "#9bb5d4" }}>{r.bundles || "—"}</td><td style={{ color: "#9bb5d4" }}>{r.count || "—"}</td><td style={{ color: "#7dd3fc", fontWeight: 600 }}>{sheets > 0 ? fmtR(sheets) : "—"}</td><td style={{ color: "#86efac", fontWeight: 700 }}>{rv > 0 ? fmtR(rv) : "—"}</td></tr>); });
  const IranRows = () => data.iran.map((r, i) => { const { sheets, rv } = calcRow(r); return (<tr key={i} className="r-ic">{i === 0 && <td rowSpan={data.iran.length} style={{ background: "linear-gradient(180deg,rgba(120,60,200,.15),rgba(120,60,200,.05))", borderLeft: "2px solid rgba(167,139,250,.4)", width: 40, padding: 4 }}><div className="vert-lbl" style={{ color: "#a78bfa" }}>ایران چک</div></td>}<td style={{ color: "#c084fc", fontWeight: 700 }}>{r.name}</td><td style={{ color: "#9bb5d4" }}>{r.bundles || "—"}</td><td style={{ color: "#9bb5d4" }}>{r.count || "—"}</td><td style={{ color: "#7dd3fc", fontWeight: 600 }}>{sheets > 0 ? fmtR(sheets) : "—"}</td><td style={{ color: "#86efac", fontWeight: 700 }}>{rv > 0 ? fmtR(rv) : "—"}</td></tr>); });

  return (
    <div className="page-section">
      {showWiz && <WizardModal onFinish={handleWizFinish} onCancel={() => setShowWiz(false)} />}
      {showConfirm && <ConfirmDialog onOk={doClear} onCancel={() => setShowConfirm(false)} />}

      <div style={{ display: "flex", alignItems: "center", gap: 12, marginBottom: 24 }}>
        <div style={{ width: 38, height: 38, background: "linear-gradient(135deg,#c9a84c,#a07830)", borderRadius: 10, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 20 }}>💰</div>
        <div><h2 style={{ color: "#f0d98a", fontSize: 20, fontWeight: 800 }}>مدیریت صندوق وجوه نقد</h2><p style={{ color: "#5a7a9a", fontSize: 12 }}>Cash Fund Management</p></div>
      </div>

      <div className="balance-box">
        <div style={{ color: "#6a8aaa", fontSize: 13, marginBottom: 6 }}>موجودی کل صندوق</div>
        <div style={{ color: "#f0d98a", fontSize: 34, fontWeight: 800 }}>{fmtR(grand) || "۰"}<span style={{ fontSize: 16, color: "#c9a84c", marginRight: 8 }}>ریال</span></div>
        {st && <div className={st.cls}>{st.txt}</div>}
        {saved && <div style={{ color: "#34d399", fontSize: 12, marginTop: 8 }}>✓ اطلاعات با موفقیت ذخیره شد</div>}
      </div>

      {hasD && (
        <div className="daily-box">
          <div style={{ color: "#93c5fd", fontWeight: 700, fontSize: 14, marginBottom: 12 }}>📅 تراز روزانه صندوق</div>
          <div style={{ display: "flex", gap: 20, flexWrap: "wrap" }}>
            <div><div style={{ color: "#86efac", fontSize: 11, marginBottom: 3 }}>دریافتی</div><div style={{ color: "#86efac", fontWeight: 700, fontSize: 16 }}>{fmtR(recv)} ریال</div></div>
            <div><div style={{ color: "#f87171", fontSize: 11, marginBottom: 3 }}>پرداختی</div><div style={{ color: "#f87171", fontWeight: 700, fontSize: 16 }}>{fmtR(paid)} ریال</div></div>
            <div><div style={{ color: "#93c5fd", fontSize: 11, marginBottom: 3 }}>مانده روز</div><div style={{ color: dayBal >= 0 ? "#86efac" : "#f87171", fontWeight: 700, fontSize: 16 }}>{fmtR(dayBal)} ریال</div></div>
          </div>
        </div>
      )}

      <div style={{ display: "flex", gap: 10, marginBottom: 24, flexWrap: "wrap", alignItems: "center" }}>
        <button className="action-btn btn-enter" onClick={() => setShowWiz(true)}>➕ وارد کردن</button>
        <button className="action-btn btn-clear" onClick={handleClear}>🗑 پاک کردن</button>
        <div style={{ flex: 1 }} />
        <button className="action-btn btn-print" onClick={() => window.print()}>🖨️ چاپ / ذخیره PDF</button>
      </div>

      <div style={{ background: "rgba(10,22,40,.7)", border: "1px solid rgba(201,168,76,.2)", borderRadius: 16, overflow: "hidden" }}>
        <div style={{ background: "linear-gradient(90deg,rgba(201,168,76,.2),rgba(201,168,76,.05))", borderBottom: "1px solid rgba(201,168,76,.2)", padding: "12px 20px", color: "#f0d98a", fontWeight: 800, fontSize: 15 }}>📋 وضعیت صندوق وجوه نقد</div>
        <div style={{ overflowX: "auto" }}>
          <table className="cash-table">
            <thead><tr><th style={{ width: 44 }}>#</th><th>نام اسکناس</th><th style={{ width: 90 }}>بسته</th><th style={{ width: 90 }}>تعداد</th><th style={{ width: 115 }}>جمع برگ</th><th style={{ width: 165 }}>ارزش ریالی</th></tr></thead>
            <tbody>
              <SecHdr icon="✅" label="اسکناس‌های سالم" />
              <StdRows sec="healthy" rowCls="r-note" nameColor="#c9a84c" />
              <SecHdr icon="🏷️" label="ایران چک" />
              <IranRows />
              <SubRow label="اسکناس سالم + ایران چک" total={tH + tI} />
              <SecHdr icon="🔴" label="اسکناس‌های فرسوده" />
              <StdRows sec="worn" rowCls="r-worn" nameColor="#fb923c" />
              <SubRow label="اسکناس‌های فرسوده" total={tW} />
              <SecHdr icon="⚠️" label="اسکناس‌های تکیه و ناقص" />
              <tr className="r-special"><td style={{ color: "#5a7a9a", fontSize: 12 }}>۱</td><td style={{ color: "#fbbf24", fontWeight: 700 }}>تکیه و ناقص</td><td colSpan={3} style={{ color: "#4a6a8a", fontSize: 12 }}>— فقط ارزش ریالی —</td><td style={{ color: "#86efac", fontWeight: 700 }}>{tT > 0 ? fmtR(tT) : "—"}</td></tr>
              <SecHdr icon="🪙" label="نیکل" />
              <tr className="r-special"><td style={{ color: "#5a7a9a", fontSize: 12 }}>۱</td><td style={{ color: "#a3e635", fontWeight: 700 }}>نیکل</td><td colSpan={3} style={{ color: "#4a6a8a", fontSize: 12 }}>— فقط ارزش ریالی —</td><td style={{ color: "#86efac", fontWeight: 700 }}>{tN > 0 ? fmtR(tN) : "—"}</td></tr>
              <tr className="grand-row"><td colSpan={5} style={{ textAlign: "right", paddingRight: 20 }}>💰 جمع کل موجودی صندوق</td><td>{fmtR(grand) || "—"}</td></tr>
            </tbody>
          </table>
        </div>
      </div>

      <div style={{ marginTop: 16, display: "flex", gap: 20, fontSize: 12, color: "#5a7a9a", flexWrap: "wrap" }}><span>💡 برای ورود اطلاعات دکمه «وارد کردن» را بزنید</span></div>
    </div>
  );
}

// ══════════════════════════════════════════════════════════════════════════════
// PRINT VIEW
// ══════════════════════════════════════════════════════════════════════════════
function PrintView({ data, daily }: { data: FundData; daily: DailyData }) {
  const tH = secTotal(data.healthy), tI = secTotal(data.iran), tW = secTotal(data.worn);
  const tT = toN(data.torn.rial), tN = toN(data.nickel.rial);
  const grand = tH + tI + tW + tT + tN;
  const recv = toN(daily.received), paid = toN(daily.paid);
  const dayBal = recv - paid, diff = dayBal - grand, hasD = recv > 0 || paid > 0;

  let sTxt = "", sCol = "#1A7A4A";
  if (hasD) {
    if (diff === 0) { sTxt = "✓ حساب تراز می‌باشد"; sCol = "#1A7A4A"; }
    else if (diff < 0) { sTxt = `⚠ کسر صندوق (${fmtR(Math.abs(diff))} ریال)`; sCol = "#C0392B"; }
    else { sTxt = `↑ فزونی صندوق (${fmtR(diff)} ریال)`; sCol = "#1A4A8A"; }
  }

  const PR = ({ r, shade, nc }: { r: NoteRow; shade: boolean; nc: string }) => { const { sheets, rv } = calcRow(r); return (<tr className={shade ? "p-shade" : ""}><td style={{ textAlign: "right", fontWeight: 700, color: nc }}>{r.name}</td><td style={{ textAlign: "center" }}>{r.bundles || "—"}</td><td style={{ textAlign: "center" }}>{r.count || "—"}</td><td style={{ textAlign: "center", color: "#1E3A5F" }}>{sheets > 0 ? fmtR(sheets) : "—"}</td><td style={{ textAlign: "center", fontWeight: 700, color: "#1E3A5F" }}>{rv > 0 ? fmtR(rv) : "—"}</td></tr>); };
  const RR = ({ name, rial, shade }: { name: string; rial: number; shade: boolean }) => (<tr className={shade ? "p-shade" : ""}><td style={{ textAlign: "right", fontWeight: 700 }}>{name}</td><td colSpan={3} style={{ textAlign: "center", color: "#999", fontSize: "9px" }}>فقط ارزش ریالی</td><td style={{ textAlign: "center", fontWeight: 700, color: "#1E3A5F" }}>{rial > 0 ? fmtR(rial) : "—"}</td></tr>);
  const PS = ({ label, bg }: { label: string; bg: string }) => (<tr className="p-sec"><td colSpan={5} style={{ background: bg }}>{label}</td></tr>);
  const PB = ({ label, total }: { label: string; total: number }) => (<tr className="p-sub"><td colSpan={4} style={{ textAlign: "right" }}>جمع {label}</td><td style={{ textAlign: "center" }}>{total > 0 ? fmtR(total) : "—"}</td></tr>);

  return (
    <div style={{ fontFamily: "'Vazirmatn','Tahoma',sans-serif", direction: "rtl", background: "#fff", color: "#1E3A5F", padding: 4 }}>
      <div className="p-header"><div className="p-hright"><div className="p-hicon">🏦</div><div><div className="p-htitle">گزارش صندوق وجوه نقد</div><div className="p-hsub">Cash Fund Daily Report</div></div></div><div><div className="p-hdate">تاریخ: {todayStr()}</div><div className="p-hbranch">شعبه: مرکزی</div></div></div>
      <div className="p-cards"><div className="p-bal"><div className="p-bal-hdr">💰 موجودی کل صندوق</div><div className="p-bal-body"><div className="p-bal-amt">{fmtR(grand)} <span className="p-bal-unit">ریال</span></div>{sTxt && <div className="p-bal-st" style={{ color: sCol }}>{sTxt}</div>}</div></div><div className="p-daily"><div className="p-daily-hdr">📅 تراز روزانه صندوق</div><div className="p-daily-body"><div className="p-dc"><div className="p-dlbl">دریافتی روز</div><div className="p-dval" style={{ color: "#1A7A4A" }}>{recv > 0 ? fmtR(recv) : "—"}</div></div><div className="p-dc"><div className="p-dlbl">پرداختی روز</div><div className="p-dval" style={{ color: "#C0392B" }}>{paid > 0 ? fmtR(paid) : "—"}</div></div><div className="p-dc"><div className="p-dlbl">مانده روز</div><div className="p-dval" style={{ color: "#1E3A5F" }}>{hasD ? fmtR(dayBal) : "—"}</div></div><div className="p-dc"><div className="p-dlbl">اختلاف</div><div className="p-dval" style={{ color: diff === 0 ? "#1A7A4A" : diff > 0 ? "#1A4A8A" : "#C0392B" }}>{hasD ? (diff === 0 ? "تراز" : (diff > 0 ? "+" : "") + fmtR(diff)) : "—"}</div></div></div></div></div>
      <div className="p-ttitle">جدول وضعیت صندوق وجوه نقد<span>هر بسته = ۱۰۰ برگ اسکناس</span></div>
      <table className="p-tbl"><thead><tr><th style={{ textAlign: "right", width: "22%" }}>نام اسکناس</th><th style={{ width: "13%" }}>بسته</th><th style={{ width: "13%" }}>تعداد</th><th style={{ width: "17%" }}>جمع برگ</th><th style={{ width: "25%" }}>ارزش ریالی (ریال)</th></tr></thead><tbody><PS label="✓  اسکناس‌های سالم" bg="#1A3A5F" />{data.healthy.map((r, i) => <PR key={`h${i}`} r={r} shade={i % 2 === 1} nc="#7A5C00" />)}<PS label="★  ایران چک" bg="#2D1450" />{data.iran.map((r, i) => <PR key={`i${i}`} r={r} shade={i % 2 === 1} nc="#4A0080" />)}<PB label="اسکناس سالم + ایران چک" total={tH + tI} /><PS label="○  اسکناس‌های فرسوده" bg="#4A1A00" />{data.worn.map((r, i) => <PR key={`w${i}`} r={r} shade={i % 2 === 1} nc="#8B3A00" />)}<PB label="اسکناس‌های فرسوده" total={tW} /><PS label="△  اسکناس‌های تکیه و ناقص" bg="#3A3000" /><RR name="تکیه و ناقص" rial={tT} shade={false} /><PS label="◇  نیکل" bg="#0F3020" /><RR name="نیکل" rial={tN} shade={true} /><tr className="p-grand"><td colSpan={4} style={{ textAlign: "right" }}>💰 جمع کل موجودی صندوق</td><td style={{ textAlign: "center" }}>{fmtR(grand)}</td></tr></tbody></table>
      <div className="p-footer"><div className="p-sig">امضای مسئول صندوق: <span className="p-sig-line">&nbsp;</span></div><div>سامانه مدیریت خدمات بانکی</div><div>تاریخ چاپ: {todayStr()}</div></div>
    </div>
  );
}

// ══════════════════════════════════════════════════════════════════════════════
// MENU DASHBOARD
// ══════════════════════════════════════════════════════════════════════════════
function MenuDashboard({ title, icon, sub, items, setPage, favorites, toggleFavorite }: { title: string; icon: string; sub: string; items: { id: Page; icon: string; title: string; sub: string }[]; setPage: (p: Page) => void; favorites: string[]; toggleFavorite: (id: string) => void }) {
  return (
    <div className="page-section">
      <div style={{ display: "flex", alignItems: "center", gap: 12, marginBottom: 32 }}>
        <div style={{ width: 48, height: 48, background: "linear-gradient(135deg,#c9a84c,#a07830)", borderRadius: 12, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 26 }}>{icon}</div>
        <div><h2 style={{ color: "#f0d98a", fontSize: 24, fontWeight: 800 }}>{title}</h2><p style={{ color: "#5a7a9a", fontSize: 13 }}>{sub}</p></div>
      </div>
      <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fill,minmax(220px,1fr))", gap: 20 }}>
        {items.map((item, idx) => {
          const isFav = favorites.includes(item.id);
          return (
          <div key={idx} style={{ position: "relative" }}>
            <button
              onClick={(e) => { e.stopPropagation(); toggleFavorite(item.id); }}
              title={isFav ? "حذف از میانبرها" : "افزودن به میانبرها"}
              style={{ position: "absolute", top: 8, left: 8, zIndex: 10, background: "none", border: "none", cursor: "pointer", fontSize: 20, transition: "all .2s", filter: isFav ? "drop-shadow(0 0 6px rgba(250,204,21,.6))" : "none", transform: isFav ? "scale(1.2)" : "scale(1)" }}
            >{isFav ? "⭐" : "☆"}</button>
            <button onClick={() => setPage(item.id)} style={{ width: "100%", background: "linear-gradient(145deg,rgba(15,35,71,.9),rgba(10,22,40,.95))", border: `1px solid ${isFav ? "rgba(250,204,21,.35)" : "rgba(201,168,76,.15)"}`, borderRadius: 16, padding: "28px 22px", cursor: "pointer", transition: "all .3s", display: "flex", flexDirection: "column", alignItems: "center", gap: 14, textAlign: "center", fontFamily: "'Vazirmatn',Tahoma,sans-serif" }} onMouseEnter={e => { (e.currentTarget as HTMLElement).style.transform = "translateY(-6px)"; (e.currentTarget as HTMLElement).style.borderColor = "rgba(201,168,76,.5)"; (e.currentTarget as HTMLElement).style.boxShadow = "0 12px 30px rgba(0,0,0,.4)"; }} onMouseLeave={e => { (e.currentTarget as HTMLElement).style.transform = "translateY(0)"; (e.currentTarget as HTMLElement).style.borderColor = isFav ? "rgba(250,204,21,.35)" : "rgba(201,168,76,.15)"; (e.currentTarget as HTMLElement).style.boxShadow = "none"; }}>
              <div style={{ width: 56, height: 56, background: "linear-gradient(135deg,rgba(201,168,76,.15),rgba(201,168,76,.05))", border: "1px solid rgba(201,168,76,.2)", borderRadius: 14, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 28 }}>{item.icon}</div>
              <div><div style={{ color: "#e8d5a3", fontWeight: 700, fontSize: 15, marginBottom: 4 }}>{item.title}</div><div style={{ color: "#5a7a9a", fontSize: 11, lineHeight: 1.5 }}>{item.sub}</div></div>
            </button>
          </div>
          );
        })}
      </div>
    </div>
  );
}

// ══════════════════════════════════════════════════════════════════════════════
// CHEQUE PAGE
// ══════════════════════════════════════════════════════════════════════════════
function ChequePage({ onSetPrint }: { onSetPrint: (r: ChequeRecord | null) => void }) {
  const [cheques, setCheques] = useState<ChequeData>(loadCheques);
  const [showEnter, setShowEnter] = useState(false);
  const [showDeliver, setShowDeliver] = useState(false);
  const [search, setSearch] = useState("");
  const [showConfirm, setShowConfirm] = useState<{ id: number; sizeKey: keyof ChequeData } | null>(null);
  const [savedMsg, setSavedMsg] = useState("");

  const handleSave = (record: ChequeRecord) => {
    const key = record.sizeKey as keyof ChequeData;
    const updated = { ...cheques, [key]: [record, ...cheques[key]] };
    saveCheques(updated);
    setCheques(updated);
    setShowEnter(false);
    setSavedMsg("✓ دسته چک با موفقیت ثبت شد");
    setTimeout(() => setSavedMsg(""), 3000);
  };

  const handleDeliver = (sizeKey: keyof ChequeData, id: number) => {
    const updated = { ...cheques, [sizeKey]: cheques[sizeKey].filter((r) => r.id !== id) };
    saveCheques(updated);
    setCheques(updated);
  };

  const handleDelete = (sizeKey: keyof ChequeData, id: number) => {
    const updated = { ...cheques, [sizeKey]: cheques[sizeKey].filter((r) => r.id !== id) };
    saveCheques(updated);
    setCheques(updated);
    setShowConfirm(null);
  };

  const allRecords = SIZE_KEYS.flatMap((k) => cheques[k]);
  const filtered = search.trim()
    ? allRecords.filter((r) =>
      r.name?.includes(search) || r.nationalId?.includes(search) ||
      r.account?.includes(search) || r.serial?.includes(search)
    )
    : null;

  return (
    <div className="page-section">
      {showEnter && <ChequeModal onSave={handleSave} onCancel={() => setShowEnter(false)} />}
      {showDeliver && <DeliverModal cheques={cheques} onDeliver={handleDeliver} onCancel={() => setShowDeliver(false)} onSetPrint={onSetPrint} />}
      {showConfirm && <ConfirmDialog onOk={() => handleDelete(showConfirm.sizeKey, showConfirm.id)} onCancel={() => setShowConfirm(null)} />}

      <div style={{ display: "flex", alignItems: "center", gap: 12, marginBottom: 24 }}>
        <div style={{ width: 38, height: 38, background: "linear-gradient(135deg,#c9a84c,#a07830)", borderRadius: 10, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 20 }}>📄</div>
        <div><h2 style={{ color: "#f0d98a", fontSize: 20, fontWeight: 800 }}>مدیریت دسته چک</h2><p style={{ color: "#5a7a9a", fontSize: 12 }}>Cheque Book Management</p></div>
      </div>

      <div style={{ display: "flex", gap: 10, marginBottom: 20, flexWrap: "wrap", alignItems: "center" }}>
        <button className="action-btn btn-enter" onClick={() => setShowEnter(true)}>➕ ورود دسته چک</button>
        <button className="action-btn btn-confirm" onClick={() => setShowDeliver(true)}>📋 تحویل دسته چک به مشتری</button>
        <div style={{ flex: 1 }} />
        <div style={{ position: "relative" }}>
          <input type="text" value={search} onChange={(e) => setSearch(e.target.value)} placeholder="🔍  جستجو: نام، کد ملی، حساب، سریال..." style={{ background: "rgba(255,255,255,.07)", border: "1px solid rgba(201,168,76,.25)", borderRadius: 8, color: "#e8d5a3", padding: "9px 16px", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 13, width: 290 }} />
          {search && <button onClick={() => setSearch("")} style={{ position: "absolute", left: 10, top: "50%", transform: "translateY(-50%)", background: "none", border: "none", color: "#9bb5d4", cursor: "pointer", fontSize: 16 }}>×</button>}
        </div>
      </div>

      {savedMsg && <div style={{ color: "#34d399", fontSize: 13, marginBottom: 12, fontWeight: 700 }}>{savedMsg}</div>}

      {filtered && (
        <div style={{ marginBottom: 24 }}>
          <div style={{ color: "#f0d98a", fontWeight: 700, fontSize: 14, marginBottom: 10 }}>نتایج جستجو ({filtered.length} مورد)</div>
          {filtered.length === 0 ? <div style={{ color: "#5a7a9a", fontSize: 13 }}>نتیجه‌ای یافت نشد.</div> : (
            <div style={{ overflowX: "auto" }}>
              <table className="cash-table">
                <thead><tr><th>نوع</th><th>کد ملی</th><th>نام و نام خانوادگی</th><th>شماره حساب</th><th>سری و سریال</th><th>تعداد برگ</th><th>تاریخ</th><th>نوع عملیات</th></tr></thead>
                <tbody>
                  {filtered.map((r) => (
                    <tr key={r.id} className="r-note">
                      <td style={{ color: "#c9a84c", fontWeight: 700 }}>{r.sizeLabel}</td>
                      <td>{r.nationalId}</td>
                      <td style={{ fontWeight: 600 }}>{r.name}</td>
                      <td>{r.account}</td>
                      <td style={{ direction: "ltr" }}>{r.serial}</td>
                      <td>{r.sizeLabel}</td>
                      <td style={{ color: "#7dd3fc" }}>{r.date}</td>
                      <td><span style={{ background: r.type === "enter" ? "rgba(5,150,105,.2)" : "rgba(220,38,38,.2)", color: r.type === "enter" ? "#34d399" : "#f87171", padding: "2px 10px", borderRadius: 6, fontSize: 12, fontWeight: 700 }}>{r.type === "enter" ? "ورود" : "خروج"}</span></td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          )}
        </div>
      )}

      {!filtered && (
        <div style={{ display: "flex", gap: 16, overflowX: "auto", paddingBottom: 16, alignItems: "flex-start" }}>
          {SIZE_KEYS.map((key, ki) => (
            <div key={key} style={{ minWidth: 300, flex: "0 0 300px", background: "rgba(10,22,40,.7)", border: "1px solid rgba(201,168,76,.2)", borderRadius: 14, overflow: "hidden" }}>
              <div style={{ background: `linear-gradient(90deg,${["rgba(37,99,235,.3)", "rgba(124,58,237,.3)", "rgba(5,150,105,.3)", "rgba(217,119,6,.3)"][ki]},rgba(0,0,0,.1))`, borderBottom: "1px solid rgba(201,168,76,.15)", padding: "11px 16px", display: "flex", justifyContent: "space-between", alignItems: "center" }}>
                <span style={{ color: "#f0d98a", fontWeight: 800, fontSize: 14 }}>{["📘", "📙", "📗", "📕"][ki]} {CHEQUE_SIZES[ki]}</span>
                <span style={{ background: "rgba(201,168,76,.15)", color: "#c9a84c", borderRadius: 12, padding: "2px 10px", fontSize: 12, fontWeight: 700 }}>{cheques[key].length} دسته</span>
              </div>
              {cheques[key].length === 0 ? <div style={{ padding: 24, textAlign: "center", color: "#3a5a7a", fontSize: 13 }}>هیچ دسته چکی ثبت نشده</div> : (
                <div style={{ maxHeight: 420, overflowY: "auto" }}>
                  {cheques[key].map((r) => (
                    <div key={r.id} style={{ padding: "10px 14px", borderBottom: "1px solid rgba(255,255,255,.05)", background: r.type === "exit" ? "rgba(220,38,38,.05)" : "rgba(5,150,105,.03)" }}>
                      <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 5 }}>
                        <span style={{ color: "#e8d5a3", fontWeight: 700, fontSize: 13 }}>{r.name}</span>
                        <div style={{ display: "flex", gap: 6, alignItems: "center" }}>
                          <span style={{ background: r.type === "enter" ? "rgba(5,150,105,.2)" : "rgba(220,38,38,.2)", color: r.type === "enter" ? "#34d399" : "#f87171", padding: "1px 8px", borderRadius: 5, fontSize: 11, fontWeight: 700 }}>{r.type === "enter" ? "ورود" : "خروج"}</span>
                          <button onClick={() => setShowConfirm({ id: r.id, sizeKey: key })} style={{ background: "rgba(220,38,38,.15)", border: "1px solid rgba(220,38,38,.2)", color: "#f87171", borderRadius: 5, padding: "1px 7px", cursor: "pointer", fontSize: 12 }}>×</button>
                        </div>
                      </div>
                      <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 3, fontSize: 11, color: "#6a8aaa" }}>
                        <span>ک.م: <b style={{ color: "#9bb5d4" }}>{r.nationalId}</b></span>
                        <span>حساب: <b style={{ color: "#9bb5d4", direction: "ltr" }}>{r.account}</b></span>
                        <span>سریال: <b style={{ color: "#9bb5d4", direction: "ltr" }}>{r.serial}</b></span>
                        <span>تاریخ: <b style={{ color: "#7dd3fc" }}>{r.date}</b></span>
                      </div>
                    </div>
                  ))}
                </div>
              )}
            </div>
          ))}
        </div>
      )}
    </div>
  );
}

// ══════════════════════════════════════════════════════════════════════════════
// CHEQUE MODAL
// ══════════════════════════════════════════════════════════════════════════════
function ChequeModal({ onSave, onCancel }: { onSave: (r: ChequeRecord) => void; onCancel: () => void }) {
  const [form, setForm] = useState({ nationalId: "", name: "", account: "", serial: "", sizeKey: "s10" });
  const [errors, setErrors] = useState<Record<string, string>>({});

  const upd = (k: string, v: string) => {
    const nextValue = k === "nationalId" ? normalizeNationalId(v) : v;
    setForm((p) => ({ ...p, [k]: nextValue }));
    setErrors((p) => ({ ...p, [k]: "" }));
    // جستجوی خودکار مشتری با کد ملی
    if (k === "nationalId") {
      const normalized = normalizeNationalId(v);
      if (normalized.length === 10) {
        const c = findCustomer(normalized);
        if (c) {
          setForm((p) => ({
            ...p,
            nationalId: normalized,
            name: c.name || p.name,
            account: c.accountNo || p.account,
          }));
        }
      }
    }
  };

  const validate = () => {
    const e: Record<string, string> = {};
    if (!isNationalIdValid(form.nationalId)) e.nationalId = "کد ملی باید دقیقاً ۱۰ رقم باشد";
    if (!form.name.trim()) e.name = "نام الزامی است";
    if (!form.account.trim()) e.account = "شماره حساب الزامی است";
    if (!form.serial.trim()) e.serial = "سری و سریال الزامی است";
    setErrors(e);
    return Object.keys(e).length === 0;
  };

  const handleSubmit = () => {
    if (!validate()) return;
    const sizeIdx = SIZE_KEYS.indexOf(form.sizeKey as keyof ChequeData);
    const record: ChequeRecord = { id: Date.now(), type: "enter", nationalId: form.nationalId.trim(), name: form.name.trim(), account: form.account.trim(), serial: form.serial.trim(), sizeKey: form.sizeKey, sizeLabel: CHEQUE_SIZES[sizeIdx], date: todayStr() };
    onSave(record);
  };

  const renderField = (label: string, fkey: string, placeholder: string, dir?: string, readOnly?: boolean) => (
    <div style={{ display: "flex", flexDirection: "column", gap: 5 }}>
      <label style={{ color: "#9bb5d4", fontSize: 12 }}>{label}</label>
      <input
        type="text"
        value={String(form[fkey as keyof typeof form] ?? "")}
        onChange={(e) => upd(fkey, e.target.value)}
        placeholder={placeholder}
        dir={dir || "rtl"}
        readOnly={readOnly}
        inputMode={fkey === "nationalId" ? "numeric" : undefined}
        maxLength={fkey === "nationalId" ? 10 : undefined}
        style={{
          background: readOnly ? "rgba(255,255,255,.04)" : errors[fkey] ? "rgba(220,38,38,.1)" : "rgba(255,255,255,.07)",
          border: `1px solid ${errors[fkey] ? "rgba(220,38,38,.5)" : "rgba(201,168,76,.25)"}`,
          borderRadius: 8,
          color: "#e8d5a3",
          padding: "9px 14px",
          fontFamily: "'Vazirmatn',Tahoma,sans-serif",
          fontSize: 13,
          opacity: readOnly ? 0.9 : 1,
        }}
      />
      {errors[fkey] && <span style={{ color: "#f87171", fontSize: 11 }}>{errors[fkey]}</span>}
    </div>
  );

  return (
    <div className="confirm-overlay" onClick={(e) => { if (e.target === e.currentTarget) onCancel(); }}>
      <div style={{ background: "linear-gradient(145deg,#0d1f3c,#111827)", border: "1px solid rgba(201,168,76,.3)", borderRadius: 20, width: "94%", maxWidth: 480, boxShadow: "0 24px 60px rgba(0,0,0,.6)", overflow: "hidden", animation: "slideUp .25s ease" }}>
        <div style={{ background: "linear-gradient(90deg,rgba(5,150,105,.3),rgba(0,0,0,.1))", padding: "16px 22px", borderBottom: "1px solid rgba(255,255,255,.06)", display: "flex", alignItems: "center", gap: 10 }}>
          <span style={{ fontSize: 22 }}>➕</span>
          <div><div style={{ color: "#f0d98a", fontWeight: 800, fontSize: 16 }}>ورود دسته چک</div><div style={{ color: "#5a7a9a", fontSize: 11, marginTop: 2 }}>تاریخ: {todayStr()}</div></div>
        </div>
        <div style={{ padding: "20px 22px", display: "flex", flexDirection: "column", gap: 14 }}>
          <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 14 }}>
            {renderField("کد ملی", "nationalId", "0123456789", "ltr")}
            {renderField("نام و نام خانوادگی", "name", "نام کامل")}
          </div>
          <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 14 }}>
            {renderField("شماره حساب", "account", "شماره حساب", "ltr")}
            {renderField("سری و سریال", "serial", "مثال: الف ۱۲۳۴۵۶", "ltr")}
          </div>
          <div style={{ display: "flex", flexDirection: "column", gap: 5 }}>
            <label style={{ color: "#9bb5d4", fontSize: 12 }}>تعداد برگ دسته چک</label>
            <select value={form.sizeKey} onChange={(e) => upd("sizeKey", e.target.value)} style={{ background: "rgba(15,35,71,.9)", border: "1px solid rgba(201,168,76,.3)", borderRadius: 8, color: "#e8d5a3", padding: "9px 14px", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 13, cursor: "pointer" }}>
              {SIZE_KEYS.map((k, i) => <option key={k} value={k}>{CHEQUE_SIZES[i]}</option>)}
            </select>
          </div>
        </div>
        <div style={{ padding: "14px 22px", background: "rgba(0,0,0,.2)", borderTop: "1px solid rgba(255,255,255,.06)", display: "flex", justifyContent: "space-between", gap: 10 }}>
          <button className="wiz-btn wiz-btn-cancel" onClick={onCancel}>انصراف</button>
          <button className="wiz-btn" onClick={handleSubmit} style={{ background: "linear-gradient(135deg,#059669,#047857)", color: "#fff", boxShadow: "0 4px 14px rgba(0,0,0,.3)" }}>✔ ثبت ورود</button>
        </div>
      </div>
    </div>
  );
}

// ══════════════════════════════════════════════════════════════════════════════
// DELIVER MODAL
// ══════════════════════════════════════════════════════════════════════════════
function DeliverModal({ cheques, onDeliver, onCancel, onSetPrint }: { cheques: ChequeData; onDeliver: (sizeKey: keyof ChequeData, id: number) => void; onCancel: () => void; onSetPrint: (r: ChequeRecord | null) => void; }) {
  const [search, setSearch] = useState("");
  const [selected, setSelected] = useState<ChequeRecord | null>(null);
  const [delivered, setDelivered] = useState(false);

  const allRecords = SIZE_KEYS.flatMap((k) => cheques[k].filter((r) => r.type === "enter"));
  const results = search.trim() ? allRecords.filter((r) => r.name?.includes(search) || r.nationalId?.includes(search) || r.account?.includes(search) || r.serial?.includes(search)) : [];

  const handleDeliver = () => {
    if (!selected) return;
    onDeliver(selected.sizeKey as keyof ChequeData, selected.id);
    setDelivered(true);
  };

  return (
    <div className="confirm-overlay" onClick={(e) => { if (e.target === e.currentTarget && !delivered) onCancel(); }}>
      <div style={{ background: "linear-gradient(145deg,#0d1f3c,#111827)", border: "1px solid rgba(201,168,76,.3)", borderRadius: 20, width: "94%", maxWidth: 560, boxShadow: "0 24px 60px rgba(0,0,0,.6)", overflow: "hidden", animation: "slideUp .25s ease", maxHeight: "90vh", display: "flex", flexDirection: "column" }}>
        <div style={{ background: "linear-gradient(90deg,rgba(5,150,105,.25),rgba(0,0,0,.1))", padding: "16px 22px", borderBottom: "1px solid rgba(255,255,255,.06)", display: "flex", alignItems: "center", justifyContent: "space-between" }}>
          <div style={{ display: "flex", alignItems: "center", gap: 10 }}>
            <span style={{ fontSize: 22 }}>📋</span>
            <div><div style={{ color: "#f0d98a", fontWeight: 800, fontSize: 16 }}>تحویل دسته چک به مشتری</div><div style={{ color: "#5a7a9a", fontSize: 11, marginTop: 2 }}>جستجو کنید و دسته چک را تحویل دهید</div></div>
          </div>
          {!delivered && <button onClick={onCancel} style={{ background: "rgba(255,255,255,.06)", border: "1px solid rgba(255,255,255,.12)", color: "#9bb5d4", borderRadius: 8, padding: "6px 14px", cursor: "pointer", fontFamily: "'Vazirmatn',Tahoma", fontSize: 13 }}>بستن</button>}
        </div>

        <div style={{ padding: "18px 22px", overflowY: "auto", flex: 1, display: "flex", flexDirection: "column", gap: 14 }}>
          {!delivered ? (
            <>
              <div style={{ position: "relative" }}>
                <input type="text" autoFocus value={search} onChange={(e) => { setSearch(e.target.value); setSelected(null); }} placeholder="🔍  نام، کد ملی، شماره حساب یا سریال..." style={{ background: "rgba(255,255,255,.08)", border: "1px solid rgba(201,168,76,.3)", borderRadius: 10, color: "#e8d5a3", padding: "11px 16px", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 13, width: "100%" }} />
                {search && <button onClick={() => { setSearch(""); setSelected(null); }} style={{ position: "absolute", left: 12, top: "50%", transform: "translateY(-50%)", background: "none", border: "none", color: "#9bb5d4", cursor: "pointer", fontSize: 18 }}>×</button>}
              </div>

              {search.trim() && (
                <div style={{ display: "flex", flexDirection: "column", gap: 8 }}>
                  {results.length === 0 ? <div style={{ color: "#5a7a9a", fontSize: 13, textAlign: "center", padding: 16 }}>نتیجه‌ای یافت نشد</div> : results.map((r) => (
                    <div key={r.id} onClick={() => setSelected(r)} style={{ background: selected?.id === r.id ? "linear-gradient(135deg,rgba(5,150,105,.25),rgba(5,150,105,.1))" : "rgba(255,255,255,.04)", border: `1px solid ${selected?.id === r.id ? "rgba(5,150,105,.5)" : "rgba(255,255,255,.08)"}`, borderRadius: 10, padding: "12px 16px", cursor: "pointer", transition: "all .2s" }}>
                      <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 6 }}>
                        <span style={{ color: "#e8d5a3", fontWeight: 700, fontSize: 14 }}>{r.name}</span>
                        <span style={{ background: "rgba(201,168,76,.15)", color: "#c9a84c", borderRadius: 8, padding: "2px 10px", fontSize: 12, fontWeight: 700 }}>{r.sizeLabel}</span>
                      </div>
                      <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr 1fr", gap: 4, fontSize: 11, color: "#6a8aaa" }}>
                        <span>ک.م: <b style={{ color: "#9bb5d4" }}>{r.nationalId}</b></span>
                        <span>حساب: <b style={{ color: "#9bb5d4", direction: "ltr" }}>{r.account}</b></span>
                        <span>سریال: <b style={{ color: "#9bb5d4", direction: "ltr" }}>{r.serial}</b></span>
                      </div>
                      {selected?.id === r.id && <div style={{ marginTop: 6, color: "#34d399", fontSize: 12, fontWeight: 700 }}>✓ انتخاب شده</div>}
                    </div>
                  ))}
                </div>
              )}

              {selected && (
                <div style={{ background: "rgba(201,168,76,.08)", border: "1px solid rgba(201,168,76,.25)", borderRadius: 10, padding: "12px 16px" }}>
                  <div style={{ color: "#c9a84c", fontSize: 12, fontWeight: 700, marginBottom: 8 }}>دسته چک انتخاب‌شده برای تحویل:</div>
                  <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 6, fontSize: 13 }}>
                    <div><span style={{ color: "#6a8aaa" }}>نام: </span><b style={{ color: "#e8d5a3" }}>{selected.name}</b></div>
                    <div><span style={{ color: "#6a8aaa" }}>تعداد: </span><b style={{ color: "#c9a84c" }}>{selected.sizeLabel}</b></div>
                    <div><span style={{ color: "#6a8aaa" }}>سریال: </span><b style={{ color: "#9bb5d4", direction: "ltr" }}>{selected.serial}</b></div>
                    <div><span style={{ color: "#6a8aaa" }}>تاریخ ورود: </span><b style={{ color: "#7dd3fc" }}>{selected.date}</b></div>
                  </div>
                </div>
              )}
            </>
          ) : (
            <div style={{ padding: "10px 0" }}>
              <div style={{ background: "linear-gradient(145deg, rgba(5,150,105,.1), rgba(5,150,105,.02))", border: "1px solid rgba(5,150,105,.3)", borderRadius: 12, padding: "20px", marginBottom: 16 }}>
                <div style={{ textAlign: "center", marginBottom: 16 }}>
                  <div style={{ fontSize: 40, marginBottom: 8 }}>✅</div>
                  <div style={{ color: "#34d399", fontWeight: 800, fontSize: 16 }}>رسید تحویل دسته چک</div>
                </div>
                <div style={{ background: "rgba(255,255,255,.05)", border: "1px solid rgba(255,255,255,.1)", borderRadius: 10, padding: "16px 18px", lineHeight: 2, fontSize: 13, color: "#c5d5e8", textAlign: "justify" }}>
                  دسته چک <b style={{ color: "#f0d98a" }}>{selected?.sizeLabel}</b> به شماره سریال <b style={{ color: "#60a5fa", direction: "ltr", display: "inline-block" }}>{selected?.serial}</b> از شماره حساب جاری <b style={{ color: "#60a5fa", direction: "ltr", display: "inline-block" }}>{selected?.account}</b> به نام آقای/خانم <b style={{ color: "#f0d98a" }}>{selected?.name}</b> به کد ملی <b style={{ color: "#60a5fa", direction: "ltr", display: "inline-block" }}>{selected?.nationalId}</b> در تاریخ <b style={{ color: "#86efac" }}>{todayStr()}</b> تحویل گردید.
                </div>
                <div style={{ display: "flex", justifyContent: "space-between", marginTop: 24, paddingTop: 16, borderTop: "1px dashed rgba(255,255,255,.15)" }}>
                  <div style={{ textAlign: "center", flex: 1 }}><div style={{ color: "#6a8aaa", fontSize: 11, marginBottom: 8 }}>امضای تحویل گیرنده</div><div style={{ borderBottom: "1px solid rgba(255,255,255,.3)", width: "80%", margin: "0 auto", height: 40 }} /><div style={{ color: "#9bb5d4", fontSize: 10, marginTop: 6 }}>{selected?.name}</div></div>
                  <div style={{ textAlign: "center", flex: 1 }}><div style={{ color: "#6a8aaa", fontSize: 11, marginBottom: 8 }}>امضای متصدی بانک (تحویل دهنده)</div><div style={{ borderBottom: "1px solid rgba(255,255,255,.3)", width: "80%", margin: "0 auto", height: 40 }} /><div style={{ color: "#9bb5d4", fontSize: 10, marginTop: 6 }}>مهر و امضا</div></div>
                </div>
              </div>
              <div style={{ display: "flex", gap: 10, justifyContent: "center" }}>
                <button onClick={() => { if (selected) onSetPrint(selected); setTimeout(() => window.print(), 150); }} className="wiz-btn wiz-btn-next" style={{ display: "flex", alignItems: "center", gap: 6 }}>🖨️ چاپ رسید</button>
                <button onClick={() => { onSetPrint(null); onCancel(); }} className="wiz-btn wiz-btn-prev">بستن</button>
              </div>
            </div>
          )}
        </div>

        {!delivered && (
          <div style={{ padding: "12px 22px", background: "rgba(0,0,0,.2)", borderTop: "1px solid rgba(255,255,255,.06)", display: "flex", justifyContent: "space-between", alignItems: "center" }}>
            <span style={{ color: "#5a7a9a", fontSize: 12 }}>{selected ? "دسته چک انتخاب شده — تأیید کنید" : "ابتدا دسته چک مورد نظر را انتخاب کنید"}</span>
            <button onClick={handleDeliver} disabled={!selected} className="wiz-btn" style={{ background: selected ? "linear-gradient(135deg,#059669,#047857)" : "rgba(255,255,255,.05)", color: selected ? "#fff" : "#3a5a7a", cursor: selected ? "pointer" : "not-allowed", boxShadow: selected ? "0 4px 14px rgba(5,150,105,.4)" : "none" }}>📋 تحویل دسته چک</button>
          </div>
        )}
      </div>
    </div>
  );
}

// ══════════════════════════════════════════════════════════════════════════════
// CHEQUE RECEIPT PRINT VIEW
// ══════════════════════════════════════════════════════════════════════════════
function ChequeReceiptPrint({ record }: { record: ChequeRecord }) {
  return (
    <div style={{ fontFamily: "'Vazirmatn','Tahoma',sans-serif", direction: "rtl", background: "#fff", color: "#1E3A5F", padding: "10px 8px", width: "100%", maxWidth: "100%", margin: 0 }}>
      <div style={{ background: "#0F2347", borderRadius: 8, padding: "14px 20px", display: "flex", alignItems: "center", justifyContent: "space-between", marginBottom: 20, borderRight: "5px solid #B8860B" }}>
        <div style={{ display: "flex", alignItems: "center", gap: 10 }}>
          <div style={{ width: 40, height: 40, background: "linear-gradient(135deg,#B8860B,#8B6508)", borderRadius: 8, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 20 }}>🏦</div>
          <div><div style={{ color: "#F5E6C0", fontSize: 15, fontWeight: 800 }}>رسید تحویل دسته چک</div><div style={{ color: "#6B7C93", fontSize: 9, marginTop: 2 }}>Cheque Book Delivery Receipt</div></div>
        </div>
        <div style={{ textAlign: "left" }}><div style={{ color: "#F5E6C0", fontSize: 10, fontWeight: 600 }}>تاریخ: {todayStr()}</div></div>
      </div>
      <div style={{ border: "2px solid #B8860B", borderRadius: 8, padding: "20px 22px", marginBottom: 24, lineHeight: 2.4, fontSize: 13, color: "#1E3A5F", textAlign: "justify" }}>
        دسته چک <b style={{ color: "#0F2347", borderBottom: "1px solid #B8860B", padding: "0 4px" }}>{record.sizeLabel}</b> به شماره سریال <b style={{ color: "#0F2347", borderBottom: "1px solid #B8860B", padding: "0 4px", direction: "ltr", display: "inline-block" }}>{record.serial}</b> از شماره حساب جاری <b style={{ color: "#0F2347", borderBottom: "1px solid #B8860B", padding: "0 4px", direction: "ltr", display: "inline-block" }}>{record.account}</b> به نام آقای/خانم <b style={{ color: "#0F2347", borderBottom: "1px solid #B8860B", padding: "0 4px" }}>{record.name}</b> به کد ملی <b style={{ color: "#0F2347", borderBottom: "1px solid #B8860B", padding: "0 4px", direction: "ltr", display: "inline-block" }}>{record.nationalId}</b> در تاریخ <b style={{ color: "#0F2347", borderBottom: "1px solid #B8860B", padding: "0 4px" }}>{todayStr()}</b> تحویل گردید.
      </div>
      <div style={{ display: "flex", justifyContent: "space-between", gap: 40, marginTop: 40, paddingTop: 10 }}>
        <div style={{ flex: 1, textAlign: "center" }}><div style={{ fontSize: 11, color: "#6B7C93", fontWeight: 700, marginBottom: 40 }}>امضای تحویل‌گیرنده</div><div style={{ borderTop: "1px solid #333", paddingTop: 6, fontSize: 10, color: "#1E3A5F", fontWeight: 600 }}>{record.name}</div></div>
        <div style={{ flex: 1, textAlign: "center" }}><div style={{ fontSize: 11, color: "#6B7C93", fontWeight: 700, marginBottom: 40 }}>امضای متصدی بانک (تحویل‌دهنده)</div><div style={{ borderTop: "1px solid #333", paddingTop: 6, fontSize: 10, color: "#1E3A5F", fontWeight: 600 }}>مهر و امضا</div></div>
      </div>
      <div style={{ marginTop: 30, paddingTop: 8, borderTop: "1px solid #B8860B", display: "flex", justifyContent: "space-between", fontSize: 9, color: "#6B7C93" }}><span>این رسید پس از امضای طرفین معتبر می‌باشد</span><span>سامانه مدیریت خدمات بانکی</span></div>
    </div>
  );
}

// ══════════════════════════════════════════════════════════════════════════════
// SAFTE PAGE
// ══════════════════════════════════════════════════════════════════════════════
function SaftePage({ onSetPrint }: { onSetPrint: (data: SafteSaleData | null) => void }) {
  const [rows, setRows] = useState<SafteRow[]>(loadSafte);
  const [types, setTypes] = useState<SafteType[]>(loadSafteTypes);
  const [showEnter, setShowEnter] = useState(false);
  const [showSell, setShowSell] = useState<number | null>(null);
  const [showSellToCustomer, setShowSellToCustomer] = useState(false);
  const [savedMsg, setSavedMsg] = useState("");
  const LOW_SAFTE_THRESHOLD = 100;
  const lowSafteRows = rows.filter((r) => (r.stock || 0) <= LOW_SAFTE_THRESHOLD);
  const msg = (t: string) => { setSavedMsg(t); setTimeout(() => setSavedMsg(""), 3000); };

  const handleAddType = (rawValue: string): number => {
    const num = Number(rawValue) || 0;
    const label = num > 0 ? fmtR(num) + " ریالی" : rawValue;
    const newType: SafteType = { id: Date.now(), label, value: num };
    const updated = [...types, newType];
    setTypes(updated); saveSafteTypes(updated);
    return newType.id;
  };

  const handleEnter = (typeId: number, _jeldCount: number, serialStart: string, serialEnd: string) => {
    const jeld: SafteJeld = { id: Date.now(), serialStart, serialEnd, total: 100, used: 0, date: todayStr() };
    const t = types.find((t) => t.id === typeId);
    const typeValue = t?.value || 0;
    setRows((prev) => {
      const exists = prev.find((r) => r.id === typeId);
      let updated: SafteRow[];
      if (exists) {
        updated = prev.map((r) => r.id === typeId ? { ...r, jeldList: [...(r.jeldList || []), jeld], stock: (r.stock || 0) + jeld.total, activeJeldId: r.activeJeldId || jeld.id } : r);
      } else {
        const newRow: SafteRow = { id: typeId, label: t ? t.label : "سفته", value: typeValue, stock: jeld.total, jeldList: [jeld], activeJeldId: jeld.id };
        updated = [...prev, newRow];
      }
      saveSafte(updated);
      return updated;
    });
    setShowEnter(false);
    msg("✓ سفته با موفقیت ثبت شد");
  };

  const handleSell = (typeId: number, jeldId: number, count: number) => {
    setRows((prev) => {
      const updated = prev.map((r) => {
        if (r.id !== typeId) return r;
        let jeldList = (r.jeldList || []).map((j) => j.id === jeldId ? { ...j, used: j.used + Number(count) } : j);
        jeldList = jeldList.filter((j) => (j.total - j.used) > 0);
        const activeJeldId = jeldList.find((j) => j.id === r.activeJeldId) ? r.activeJeldId : (jeldList[0]?.id || null);
        return { ...r, jeldList, activeJeldId, stock: (r.stock || 0) - Number(count) };
      });
      saveSafte(updated);
      return updated;
    });
    setShowSell(null);
    msg("✓ فروش ثبت شد");
  };

  const setActiveJeld = (rowId: number, jeldId: number) => {
    const updated = rows.map((r) => r.id === rowId ? { ...r, activeJeldId: jeldId } : r);
    setRows(updated); saveSafte(updated);
  };

  return (
    <div className="page-section">
      {showEnter && <SafteEnterModal types={types} onAddType={handleAddType} onEnter={handleEnter} onCancel={() => setShowEnter(false)} />}
      {showSell !== null && <SafteSellModal row={rows.find((r) => r.id === showSell)!} onSell={handleSell} onCancel={() => setShowSell(null)} />}
      {showSellToCustomer && <SafteSellToCustomerModal rows={rows} onSell={handleSell} onConfirm={(data: SafteSaleData) => { onSetPrint(data); setShowSellToCustomer(false); setTimeout(() => window.print(), 150); }} onCancel={() => setShowSellToCustomer(false)} />}

      <div style={{ display: "flex", alignItems: "center", gap: 12, marginBottom: 24 }}>
        <div style={{ width: 38, height: 38, background: "linear-gradient(135deg,#c9a84c,#a07830)", borderRadius: 10, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 20 }}>📜</div>
        <div><h2 style={{ color: "#f0d98a", fontSize: 20, fontWeight: 800 }}>مدیریت سفته</h2><p style={{ color: "#5a7a9a", fontSize: 12 }}>Promissory Note Management</p></div>
      </div>

      <div style={{ display: "flex", gap: 10, marginBottom: 20, alignItems: "center" }}>
        <button className="action-btn btn-enter" onClick={() => setShowEnter(true)}>➕ ورود سفته</button>
        <button className="action-btn btn-confirm" onClick={() => setShowSellToCustomer(true)}>💰 فروش سفته به مشتری</button>
      </div>
      {savedMsg && <div style={{ color: "#34d399", fontSize: 13, marginBottom: 12, fontWeight: 700 }}>{savedMsg}</div>}

      {lowSafteRows.length > 0 && (
        <div style={{ background: "rgba(248,113,113,.1)", border: "1px solid rgba(248,113,113,.25)", borderRadius: 12, padding: "12px 16px", marginBottom: 16 }}>
          <div style={{ color: "#f87171", fontWeight: 800, fontSize: 13, marginBottom: 6 }}>⚠️ هشدار کمبود موجودی سفته</div>
          <div style={{ color: "#fca5a5", fontSize: 12, lineHeight: 1.9 }}>
            {lowSafteRows.map((r, i) => <span key={r.id}>{r.label} ({fmtR(r.stock || 0)} برگ{(r.stock || 0) === 0 ? " — اتمام موجودی" : ""}){i < lowSafteRows.length - 1 ? "، " : ""}</span>)}
          </div>
        </div>
      )}

      <div style={{ background: "rgba(10,22,40,.7)", border: "1px solid rgba(201,168,76,.2)", borderRadius: 16, overflow: "hidden" }}>
        <div style={{ background: "linear-gradient(90deg,rgba(201,168,76,.2),rgba(201,168,76,.05))", borderBottom: "1px solid rgba(201,168,76,.2)", padding: "12px 20px", color: "#f0d98a", fontWeight: 800, fontSize: 15 }}>📋 موجودی سفته‌های صندوق</div>
        <div style={{ overflowX: "auto" }}>
          <table className="cash-table">
            <thead><tr><th style={{ width: 40 }}>ردیف</th><th style={{ minWidth: 120 }}>سفته</th><th style={{ minWidth: 130 }}>موجودی در صندوق</th><th style={{ minWidth: 160 }}>جلد در حال استفاده</th><th style={{ minWidth: 130 }}>برگ در حال استفاده</th><th style={{ minWidth: 140 }}>ارزش کل (ریال)</th><th style={{ minWidth: 100 }}>عملیات</th></tr></thead>
            <tbody>
              {rows.length === 0 ? (
                <tr><td colSpan={7} style={{ textAlign: "center", color: "#3a5a7a", padding: 32, fontSize: 13 }}>هیچ سفته‌ای ثبت نشده — ابتدا سفته وارد کنید</td></tr>
              ) : rows.map((r, idx) => {
                const activeJeld = r.jeldList?.find((j) => j.id === r.activeJeldId);
                const activeStock = activeJeld ? (activeJeld.total - activeJeld.used) : 0;
                const totalStock = r.stock || 0;
                const jeld = Math.floor(totalStock / 100);
                const barg = totalStock % 100;
                const tooltipTxt = `${jeld} جلد${barg > 0 ? " و " + barg + " برگ" : ""}`;
                const isLowStock = totalStock <= LOW_SAFTE_THRESHOLD;
                return (
                  <tr key={r.id} className="r-note" style={isLowStock ? { boxShadow: "inset 0 0 0 1px rgba(248,113,113,.35)" } : undefined}>
                    <td style={{ color: "#5a7a9a" }}>{idx + 1}</td>
                    <td style={{ color: "#c9a84c", fontWeight: 700 }}>{r.label}</td>
                    <td><div style={{ position: "relative", display: "inline-block" }} className="tooltip-wrap"><span style={{ color: "#86efac", fontWeight: 700, cursor: "default" }}>{fmtR(totalStock)} برگ</span><div className="safte-tooltip">{tooltipTxt}</div></div></td>
                    <td>{r.jeldList?.length > 0 ? (<select value={r.activeJeldId || ""} onChange={(e) => setActiveJeld(r.id, Number(e.target.value))} style={{ background: "rgba(15,35,71,.9)", border: "1px solid rgba(201,168,76,.25)", borderRadius: 6, color: "#e8d5a3", padding: "4px 8px", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 12, maxWidth: 150 }}><option value="">انتخاب جلد...</option>{r.jeldList.map((j) => <option key={j.id} value={j.id}>{j.serialStart}←{j.serialEnd} ({j.total - j.used} برگ)</option>)}</select>) : <span style={{ color: "#3a5a7a", fontSize: 12 }}>—</span>}</td>
                    <td style={{ color: "#f0d98a", fontWeight: 700 }}>{activeJeld ? <span>{fmtR(activeStock)} <span style={{ color: "#5a7a9a", fontSize: 11 }}>برگ</span></span> : <span style={{ color: "#3a5a7a" }}>—</span>}</td>
                    <td style={{ color: "#f0d98a", fontWeight: 700 }}>{r.value > 0 && totalStock > 0 ? fmtR(r.value * totalStock) : <span style={{ color: "#3a5a7a", fontSize: 11 }}>مبلغ تعریف نشده</span>}</td>
                    <td><button onClick={() => setShowSell(r.id)} style={{ background: "linear-gradient(135deg,#dc2626,#b91c1c)", color: "#fff", border: "none", borderRadius: 7, padding: "5px 10px", cursor: "pointer", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 11, fontWeight: 700 }}>💰 فروش</button></td>
                  </tr>
                );
              })}
            </tbody>
          </table>
        </div>
      </div>
    </div>
  );
}

// ══════════════════════════════════════════════════════════════════════════════
// SAFTE ENTER MODAL
// ══════════════════════════════════════════════════════════════════════════════
function SafteEnterModal({ types, onAddType, onEnter, onCancel }: { types: SafteType[]; onAddType: (v: string) => number; onEnter: (typeId: number, jeldCount: number, serialStart: string, serialEnd: string) => void; onCancel: () => void; }) {
  const [selectedType, setSelectedType] = useState("");
  const [newTypeLabel, setNewTypeLabel] = useState("");
  const [showAddType, setShowAddType] = useState(false);
  const [jeldCount, setJeldCount] = useState("");
  const [serials, setSerials] = useState<{ start: string }[]>([]);
  const [errors, setErrors] = useState<Record<string, string>>({});

  const handleJeldChange = (val: string) => {
    setJeldCount(val);
    setErrors((p) => ({ ...p, jeld: "" }));
    const n = parseInt(val) || 0;
    setSerials((prev) => { const arr = [...prev]; while (arr.length < n) arr.push({ start: "" }); while (arr.length > n) arr.pop(); return arr; });
  };

  const updateSerial = (idx: number, val: string) => { setSerials((prev) => prev.map((s, i) => i === idx ? { start: val } : s)); setErrors((p) => ({ ...p, [`serial_${idx}`]: "" })); };
  const serialEnd = (start: string) => start ? String(Number(start) + 99) : "";

  const handleAddTypeSubmit = () => {
    if (!newTypeLabel) return;
    const newId = onAddType(newTypeLabel);
    setSelectedType(String(newId));
    setShowAddType(false);
    setNewTypeLabel("");
  };

  const validate = () => {
    const e: Record<string, string> = {};
    if (!selectedType) e.type = "نوع سفته را انتخاب کنید";
    if (!jeldCount || Number(jeldCount) < 1) e.jeld = "تعداد جلد الزامی است";
    serials.forEach((s, i) => { if (!s.start) e[`serial_${i}`] = "سریال الزامی است"; });
    setErrors(e);
    return Object.keys(e).length === 0;
  };

  const handleSubmit = () => {
    if (!validate()) return;
    serials.forEach((s) => { onEnter(Number(selectedType), 1, s.start, serialEnd(s.start)); });
  };

  return (
    <div className="confirm-overlay" onClick={(e) => { if (e.target === e.currentTarget) onCancel(); }}>
      <div style={{ background: "linear-gradient(145deg,#0d1f3c,#111827)", border: "1px solid rgba(201,168,76,.3)", borderRadius: 20, width: "94%", maxWidth: 480, boxShadow: "0 24px 60px rgba(0,0,0,.6)", overflow: "hidden", animation: "slideUp .25s ease", maxHeight: "90vh", display: "flex", flexDirection: "column" }}>
        <div style={{ background: "linear-gradient(90deg,rgba(37,99,235,.25),rgba(0,0,0,.1))", padding: "16px 22px", borderBottom: "1px solid rgba(255,255,255,.06)", display: "flex", alignItems: "center", gap: 10 }}>
          <span style={{ fontSize: 22 }}>📜</span>
          <div><div style={{ color: "#f0d98a", fontWeight: 800, fontSize: 16 }}>ورود سفته</div><div style={{ color: "#5a7a9a", fontSize: 11, marginTop: 2 }}>ثبت جلد جدید سفته در صندوق</div></div>
        </div>
        <div style={{ padding: "20px 22px", display: "flex", flexDirection: "column", gap: 14, overflowY: "auto", flex: 1 }}>
          <div style={{ display: "flex", flexDirection: "column", gap: 5 }}>
            <label style={{ color: "#9bb5d4", fontSize: 12 }}>نوع سفته</label>
            <select value={selectedType} onChange={(e) => { if (e.target.value === "__new__") { setShowAddType(true); } else { setSelectedType(e.target.value); setErrors((p) => ({ ...p, type: "" })); } }} style={{ background: "rgba(15,35,71,.9)", border: `1px solid ${errors.type ? "rgba(220,38,38,.5)" : "rgba(201,168,76,.3)"}`, borderRadius: 8, color: "#e8d5a3", padding: "10px 14px", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 13 }}>
              <option value="">انتخاب نوع سفته...</option>
              {types.map((t) => <option key={t.id} value={t.id}>{t.label}</option>)}
              <option value="__new__">➕ اضافه کردن نوع جدید سفته...</option>
            </select>
            {errors.type && <span style={{ color: "#f87171", fontSize: 11 }}>{errors.type}</span>}
          </div>
          {showAddType && (
            <div style={{ background: "rgba(201,168,76,.08)", border: "1px solid rgba(201,168,76,.2)", borderRadius: 10, padding: "12px 16px", display: "flex", gap: 8, alignItems: "flex-end" }}>
              <div style={{ flex: 1, display: "flex", flexDirection: "column", gap: 5 }}>
                <label style={{ color: "#c9a84c", fontSize: 12 }}>مبلغ سفته (ریال)</label>
                <input type="number" autoFocus value={newTypeLabel} onChange={(e) => setNewTypeLabel(e.target.value)} onKeyDown={(e) => e.key === "Enter" && handleAddTypeSubmit()} placeholder="مثال: 100000" dir="ltr" style={{ background: "rgba(255,255,255,.08)", border: "1px solid rgba(201,168,76,.3)", borderRadius: 7, color: "#e8d5a3", padding: "8px 12px", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 13, textAlign: "left" }} />
                {newTypeLabel && <span style={{ color: "#c9a84c", fontSize: 12, direction: "ltr" }}>{Number(newTypeLabel).toLocaleString("fa-IR")} ریال</span>}
              </div>
              <button onClick={handleAddTypeSubmit} style={{ background: "linear-gradient(135deg,#059669,#047857)", color: "#fff", border: "none", borderRadius: 7, padding: "8px 16px", cursor: "pointer", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 13, fontWeight: 700, whiteSpace: "nowrap" }}>ثبت</button>
              <button onClick={() => setShowAddType(false)} style={{ background: "rgba(255,255,255,.06)", border: "1px solid rgba(255,255,255,.1)", color: "#9bb5d4", borderRadius: 7, padding: "8px 12px", cursor: "pointer", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 13 }}>×</button>
            </div>
          )}
          <div style={{ display: "flex", flexDirection: "column", gap: 5 }}>
            <label style={{ color: "#9bb5d4", fontSize: 12 }}>تعداد جلد (هر جلد = ۱۰۰ برگ)</label>
            <input type="number" value={jeldCount} min={1} max={20} onChange={(e) => handleJeldChange(e.target.value)} placeholder="مثال: ۲" style={{ background: "rgba(255,255,255,.07)", border: `1px solid ${errors.jeld ? "rgba(220,38,38,.5)" : "rgba(201,168,76,.25)"}`, borderRadius: 8, color: "#e8d5a3", padding: "10px 14px", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 13 }} />
            {Number(jeldCount) > 0 && <span style={{ color: "#86efac", fontSize: 12 }}>= {fmtR(Number(jeldCount) * 100)} برگ — {jeldCount} جلد</span>}
            {errors.jeld && <span style={{ color: "#f87171", fontSize: 11 }}>{errors.jeld}</span>}
          </div>
          {serials.length > 0 && (
            <div style={{ display: "flex", flexDirection: "column", gap: 10 }}>
              <label style={{ color: "#9bb5d4", fontSize: 12 }}>شماره سریال ابتدای هر جلد</label>
              {serials.map((s, idx) => (
                <div key={idx} style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 10, alignItems: "center" }}>
                  <div style={{ display: "flex", flexDirection: "column", gap: 4 }}>
                    <span style={{ color: "#6a8aaa", fontSize: 11 }}>جلد {idx + 1} — ابتدا</span>
                    <input type="text" defaultValue={s.start} onBlur={(e) => updateSerial(idx, e.target.value)} placeholder={`سریال جلد ${idx + 1}`} dir="ltr" autoFocus={idx === 0} style={{ background: "rgba(255,255,255,.07)", border: `1px solid ${errors[`serial_${idx}`] ? "rgba(220,38,38,.5)" : "rgba(201,168,76,.25)"}`, borderRadius: 8, color: "#e8d5a3", padding: "8px 12px", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 13, textAlign: "left" }} />
                    {errors[`serial_${idx}`] && <span style={{ color: "#f87171", fontSize: 10 }}>{errors[`serial_${idx}`]}</span>}
                  </div>
                  <div style={{ display: "flex", flexDirection: "column", gap: 4 }}>
                    <span style={{ color: "#6a8aaa", fontSize: 11 }}>جلد {idx + 1} — انتها (اتوماتیک)</span>
                    <div style={{ background: "rgba(5,150,105,.08)", border: "1px solid rgba(5,150,105,.2)", borderRadius: 8, color: s.start ? "#86efac" : "#3a5a7a", padding: "8px 12px", fontSize: 13, direction: "ltr", textAlign: "left" }}>{s.start ? serialEnd(s.start) : "—"}</div>
                  </div>
                </div>
              ))}
            </div>
          )}
        </div>
        <div style={{ padding: "14px 22px", background: "rgba(0,0,0,.2)", borderTop: "1px solid rgba(255,255,255,.06)", display: "flex", justifyContent: "space-between", gap: 10 }}>
          <button className="wiz-btn wiz-btn-cancel" onClick={onCancel}>انصراف</button>
          <button className="wiz-btn wiz-btn-finish" onClick={handleSubmit}>✔ تایید و ثبت</button>
        </div>
      </div>
    </div>
  );
}

// ══════════════════════════════════════════════════════════════════════════════
// SAFTE SELL MODAL
// ══════════════════════════════════════════════════════════════════════════════
function SafteSellModal({ row, onSell, onCancel }: { row: SafteRow; onSell: (typeId: number, jeldId: number, count: number) => void; onCancel: () => void; }) {
  const defaultJeldId = row?.activeJeldId || row?.jeldList?.[0]?.id || 0;
  const defaultJeld = row?.jeldList?.find((j) => j.id === defaultJeldId);
  const defaultAvail = defaultJeld ? defaultJeld.total - defaultJeld.used : 0;
  const [jeldId, setJeldId] = useState(String(defaultJeldId));
  const [count, setCount] = useState(defaultAvail ? String(defaultAvail) : "");
  const [error, setError] = useState("");
  const activeJeld = row?.jeldList?.find((j) => j.id === Number(jeldId));
  const available = activeJeld ? activeJeld.total - activeJeld.used : 0;

  const handleJeldChange = (val: string) => { setJeldId(val); setError(""); const j = row?.jeldList?.find((j) => j.id === Number(val)); if (j) setCount(String(j.total - j.used)); };

  const validate = () => {
    if (!jeldId) { setError("جلد مورد نظر را انتخاب کنید"); return false; }
    if (!count || Number(count) < 1) { setError("تعداد فروش الزامی است"); return false; }
    if (Number(count) > available) { setError(`حداکثر ${available} برگ موجود است`); return false; }
    return true;
  };

  const handleSubmit = () => { if (!validate()) return; onSell(row.id, Number(jeldId), Number(count)); };

  return (
    <div className="confirm-overlay" onClick={(e) => { if (e.target === e.currentTarget) onCancel(); }}>
      <div style={{ background: "linear-gradient(145deg,#0d1f3c,#111827)", border: "1px solid rgba(220,38,38,.3)", borderRadius: 20, width: "94%", maxWidth: 440, boxShadow: "0 24px 60px rgba(0,0,0,.6)", overflow: "hidden", animation: "slideUp .25s ease" }}>
        <div style={{ background: "linear-gradient(90deg,rgba(220,38,38,.2),rgba(0,0,0,.1))", padding: "16px 22px", borderBottom: "1px solid rgba(255,255,255,.06)", display: "flex", alignItems: "center", gap: 10 }}>
          <span style={{ fontSize: 22 }}>💰</span>
          <div><div style={{ color: "#f0d98a", fontWeight: 800, fontSize: 16 }}>فروش سفته</div><div style={{ color: "#5a7a9a", fontSize: 11, marginTop: 2 }}>{row?.label}</div></div>
        </div>
        <div style={{ padding: "20px 22px", display: "flex", flexDirection: "column", gap: 14 }}>
          <div style={{ display: "flex", flexDirection: "column", gap: 5 }}>
            <label style={{ color: "#9bb5d4", fontSize: 12 }}>انتخاب جلد</label>
            <select value={jeldId} onChange={(e) => handleJeldChange(e.target.value)} style={{ background: "rgba(15,35,71,.9)", border: "1px solid rgba(201,168,76,.3)", borderRadius: 8, color: "#e8d5a3", padding: "10px 14px", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 13 }}>
              <option value="">انتخاب جلد...</option>
              {row?.jeldList?.map((j) => <option key={j.id} value={j.id}>سریال {j.serialStart}←{j.serialEnd} | {j.total - j.used} برگ موجود</option>)}
            </select>
          </div>
          {activeJeld && <div style={{ background: "rgba(201,168,76,.08)", border: "1px solid rgba(201,168,76,.2)", borderRadius: 8, padding: "10px 14px", display: "flex", justifyContent: "space-between", fontSize: 13 }}><span style={{ color: "#6a8aaa" }}>موجودی این جلد</span><span style={{ color: "#86efac", fontWeight: 700 }}>{fmtR(available)} برگ</span></div>}
          <div style={{ display: "flex", flexDirection: "column", gap: 5 }}>
            <label style={{ color: "#9bb5d4", fontSize: 12 }}>تعداد برگ فروش رفته</label>
            <input type="number" autoFocus value={count} onChange={(e) => { setCount(e.target.value); setError(""); }} placeholder="تعداد برگ" min={1} max={available} style={{ background: "rgba(255,255,255,.07)", border: `1px solid ${error ? "rgba(220,38,38,.5)" : "rgba(201,168,76,.25)"}`, borderRadius: 8, color: "#e8d5a3", padding: "10px 14px", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 13 }} />
            {error && <span style={{ color: "#f87171", fontSize: 11 }}>{error}</span>}
            {Number(count) > 0 && !error && activeJeld && <span style={{ color: "#7dd3fc", fontSize: 12 }}>موجودی بعد از فروش: {fmtR(available - Number(count))} برگ</span>}
          </div>
        </div>
        <div style={{ padding: "14px 22px", background: "rgba(0,0,0,.2)", borderTop: "1px solid rgba(255,255,255,.06)", display: "flex", justifyContent: "space-between", gap: 10 }}>
          <button className="wiz-btn wiz-btn-cancel" onClick={onCancel}>انصراف</button>
          <button onClick={handleSubmit} className="wiz-btn" style={{ background: "linear-gradient(135deg,#dc2626,#b91c1c)", color: "#fff", boxShadow: "0 4px 14px rgba(220,38,38,.3)" }}>✔ ثبت فروش</button>
        </div>
      </div>
    </div>
  );
}

// ══════════════════════════════════════════════════════════════════════════════
// SAFTE SELL TO CUSTOMER MODAL
// ══════════════════════════════════════════════════════════════════════════════
function SafteSellToCustomerModal({ rows, onSell, onConfirm, onCancel }: { rows: SafteRow[]; onSell: (typeId: number, jeldId: number, count: number) => void; onConfirm: (data: SafteSaleData) => void; onCancel: () => void; }) {
  const [nationalId, setNationalId] = useState("");
  const [name, setName] = useState("");
  const [paymentType, setPaymentType] = useState<"cash" | "account">("cash");
  const [accountNumber, setAccountNumber] = useState("");
  const [errors, setErrors] = useState<Record<string, string>>({});
  const [selections, setSelections] = useState<Record<number, { jeldId: number; qty: string }>>({});

  const updateSelection = (rowId: number, field: "jeldId" | "qty", value: string | number) => { setSelections(prev => ({ ...prev, [rowId]: { ...prev[rowId], [field]: field === "jeldId" ? Number(value) : value } })); };

  const items: SafteSaleItem[] = [];
  let grandTotal = 0;
  rows.forEach(row => {
    const sel = selections[row.id];
    if (sel && sel.jeldId && sel.qty && Number(sel.qty) > 0) {
      const jeld = row.jeldList?.find(j => j.id === sel.jeldId);
      if (jeld) {
        const qty = Number(sel.qty);
        const total = qty * row.value;
        items.push({ rowId: row.id, jeldId: sel.jeldId, qty, label: row.label, serialStart: jeld.serialStart, serialEnd: jeld.serialEnd, unitValue: row.value, total });
        grandTotal += total;
      }
    }
  });

  const validate = () => {
    const e: Record<string, string> = {};
    if (!nationalId.trim()) e.nationalId = "کد ملی الزامی است";
    if (!name.trim()) e.name = "نام الزامی است";
    if (paymentType === "account" && !accountNumber.trim()) e.accountNumber = "شماره حساب/کارت الزامی است";
    if (items.length === 0) e.items = "حداقل یک سفته انتخاب کنید";
    setErrors(e);
    return Object.keys(e).length === 0;
  };

  const handleConfirm = () => { if (!validate()) return; items.forEach(item => { onSell(item.rowId, item.jeldId, item.qty); }); onConfirm({ nationalId: nationalId.trim(), name: name.trim(), paymentType, accountNumber: accountNumber.trim(), items, grandTotal }); };

  return (
    <div className="confirm-overlay" onClick={(e) => { if (e.target === e.currentTarget) onCancel(); }} style={{ padding: 10 }}>
      <div style={{ background: "linear-gradient(145deg,#0d1f3c,#111827)", border: "1px solid rgba(201,168,76,.3)", borderRadius: 20, width: "96%", maxWidth: 700, boxShadow: "0 24px 60px rgba(0,0,0,.6)", overflow: "hidden", animation: "slideUp .25s ease", maxHeight: "95vh", display: "flex", flexDirection: "column" }}>
        <div style={{ background: "linear-gradient(90deg,rgba(5,150,105,.25),rgba(0,0,0,.1))", padding: "16px 22px", borderBottom: "1px solid rgba(255,255,255,.06)", display: "flex", alignItems: "center", gap: 10 }}>
          <span style={{ fontSize: 22 }}>💰</span>
          <div><div style={{ color: "#f0d98a", fontWeight: 800, fontSize: 16 }}>فروش سفته به مشتری</div><div style={{ color: "#5a7a9a", fontSize: 11, marginTop: 2 }}>Promissory Note Sale to Customer</div></div>
        </div>
        <div style={{ padding: "16px 20px", overflowY: "auto", flex: 1, display: "flex", flexDirection: "column", gap: 14, minHeight: 0 }}>
          {/* مشخصات مشتری */}
          <div style={{ background: "rgba(201,168,76,.08)", border: "1px solid rgba(201,168,76,.2)", borderRadius: 10, padding: "12px 14px" }}>
            <div style={{ color: "#f0d98a", fontSize: 12, fontWeight: 700, marginBottom: 10 }}>📝 مشخصات مشتری</div>
            <div style={{ display: "flex", gap: 12 }}>
              <div style={{ flex: 1, display: "flex", flexDirection: "column", gap: 4 }}>
                <label style={{ color: "#9bb5d4", fontSize: 11 }}>کد ملی</label>
                <input type="text" value={nationalId} onChange={(e) => { setNationalId(normalizeNationalId(e.target.value)); setErrors(p => ({ ...p, nationalId: "" })); }} placeholder="۰۱۲۳۴۵۶۷۸۹" dir="ltr" inputMode="numeric" maxLength={10} style={{ background: errors.nationalId ? "rgba(220,38,38,.1)" : "rgba(255,255,255,.07)", border: `1px solid ${errors.nationalId ? "rgba(220,38,38,.5)" : "rgba(201,168,76,.25)"}`, borderRadius: 8, color: "#e8d5a3", padding: "9px 12px", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 13, textAlign: "center", width: "100%", boxSizing: "border-box" }} />
                {errors.nationalId && <span style={{ color: "#f87171", fontSize: 10 }}>{errors.nationalId}</span>}
              </div>
              <div style={{ flex: 1, display: "flex", flexDirection: "column", gap: 4 }}>
                <label style={{ color: "#9bb5d4", fontSize: 11 }}>نام و نام خانوادگی</label>
                <input type="text" value={name} onChange={(e) => { setName(e.target.value); setErrors(p => ({ ...p, name: "" })); }} placeholder="نام کامل مشتری" style={{ background: errors.name ? "rgba(220,38,38,.1)" : "rgba(255,255,255,.07)", border: `1px solid ${errors.name ? "rgba(220,38,38,.5)" : "rgba(201,168,76,.25)"}`, borderRadius: 8, color: "#e8d5a3", padding: "9px 12px", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 13, width: "100%", boxSizing: "border-box" }} />
                {errors.name && <span style={{ color: "#f87171", fontSize: 10 }}>{errors.name}</span>}
              </div>
            </div>
          </div>
          {/* نوع پرداخت */}
          <div style={{ background: "rgba(96,165,250,.08)", border: "1px solid rgba(96,165,250,.2)", borderRadius: 10, padding: "12px 14px" }}>
            <div style={{ color: "#60a5fa", fontSize: 12, fontWeight: 700, marginBottom: 10 }}>💳 نوع پرداخت</div>
            <div style={{ display: "flex", gap: 10, marginBottom: paymentType === "account" ? 10 : 0 }}>
              <button onClick={() => setPaymentType("cash")} style={{ flex: 1, padding: "8px 12px", borderRadius: 8, cursor: "pointer", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 12, fontWeight: 600, background: paymentType === "cash" ? "linear-gradient(135deg,#059669,#047857)" : "rgba(255,255,255,.05)", color: paymentType === "cash" ? "#fff" : "#9bb5d4", border: paymentType === "cash" ? "none" : "1px solid rgba(255,255,255,.1)" }}>💵 نقدی</button>
              <button onClick={() => setPaymentType("account")} style={{ flex: 1, padding: "8px 12px", borderRadius: 8, cursor: "pointer", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 12, fontWeight: 600, background: paymentType === "account" ? "linear-gradient(135deg,#2563eb,#1d4ed8)" : "rgba(255,255,255,.05)", color: paymentType === "account" ? "#fff" : "#9bb5d4", border: paymentType === "account" ? "none" : "1px solid rgba(255,255,255,.1)" }}>🏦 از حساب</button>
            </div>
            {paymentType === "account" && (
              <div style={{ display: "flex", flexDirection: "column", gap: 4 }}>
                <label style={{ color: "#9bb5d4", fontSize: 11 }}>شماره کارت یا حساب برداشت</label>
                <input type="text" value={accountNumber} onChange={(e) => { setAccountNumber(e.target.value); setErrors(p => ({ ...p, accountNumber: "" })); }} placeholder="شماره کارت یا حساب" dir="ltr" style={{ background: errors.accountNumber ? "rgba(220,38,38,.1)" : "rgba(255,255,255,.07)", border: `1px solid ${errors.accountNumber ? "rgba(220,38,38,.5)" : "rgba(96,165,250,.25)"}`, borderRadius: 8, color: "#e8d5a3", padding: "9px 12px", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 13, textAlign: "center" }} />
                {errors.accountNumber && <span style={{ color: "#f87171", fontSize: 10 }}>{errors.accountNumber}</span>}
              </div>
            )}
          </div>
          {/* انتخاب سفته‌ها */}
          <div style={{ background: "rgba(255,255,255,.03)", border: "1px solid rgba(255,255,255,.08)", borderRadius: 12, overflow: "hidden" }}>
            <div style={{ background: "rgba(201,168,76,.1)", padding: "10px 16px", borderBottom: "1px solid rgba(201,168,76,.15)", color: "#f0d98a", fontSize: 13, fontWeight: 700 }}>📋 انتخاب سفته‌ها{errors.items && <span style={{ color: "#f87171", fontSize: 11, marginRight: 10 }}>— {errors.items}</span>}</div>
            <div style={{ overflowX: "auto", maxHeight: 250, overflowY: "auto" }}>
              <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 12 }}>
                <thead style={{ position: "sticky", top: 0, zIndex: 2 }}>
                  <tr style={{ background: "rgba(15,35,71,.95)" }}>
                    <th style={{ padding: "10px 12px", textAlign: "right", color: "#9bb5d4", fontWeight: 600 }}>سفته</th>
                    <th style={{ padding: "10px 12px", textAlign: "center", color: "#9bb5d4", fontWeight: 600, minWidth: 150 }}>انتخاب جلد</th>
                    <th style={{ padding: "10px 12px", textAlign: "center", color: "#9bb5d4", fontWeight: 600, width: 80 }}>تعداد</th>
                    <th style={{ padding: "10px 12px", textAlign: "center", color: "#9bb5d4", fontWeight: 600, minWidth: 120 }}>ارزش کل</th>
                  </tr>
                </thead>
                <tbody>
                  {rows.length === 0 ? (<tr><td colSpan={4} style={{ padding: 24, textAlign: "center", color: "#5a7a9a", fontSize: 13 }}>سفته‌ای در سیستم ثبت نشده است.</td></tr>) : rows.map((row, idx) => {
                    const sel = selections[row.id] || { jeldId: 0, qty: "" };
                    const availableJelds = row.jeldList?.filter(j => j.total - j.used > 0) || [];
                    const selectedJeld = row.jeldList?.find(j => j.id === sel.jeldId);
                    const avail = selectedJeld ? selectedJeld.total - selectedJeld.used : 0;
                    const qty = Number(sel.qty) || 0;
                    const rowTotal = qty * row.value;
                    const hasStock = row.stock > 0 && availableJelds.length > 0;
                    return (
                      <tr key={row.id} style={{ background: idx % 2 === 0 ? "rgba(255,255,255,.02)" : "rgba(255,255,255,.04)", opacity: hasStock ? 1 : 0.5 }}>
                        <td style={{ padding: "10px 12px", color: "#c9a84c", fontWeight: 700 }}>{row.label}{!hasStock && <span style={{ color: "#f87171", fontSize: 10, marginRight: 6 }}>(ناموجود)</span>}</td>
                        <td style={{ padding: "8px 10px", textAlign: "center" }}>{hasStock ? (<select value={sel.jeldId || ""} onChange={(e) => updateSelection(row.id, "jeldId", e.target.value)} style={{ background: "rgba(15,35,71,.9)", border: "1px solid rgba(201,168,76,.25)", borderRadius: 6, color: "#e8d5a3", padding: "6px 10px", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 11, width: "100%" }}><option value="">انتخاب جلد...</option>{availableJelds.map(j => <option key={j.id} value={j.id}>{j.serialStart}←{j.serialEnd} ({j.total - j.used} برگ)</option>)}</select>) : <span style={{ color: "#5a7a9a", fontSize: 11 }}>—</span>}</td>
                        <td style={{ padding: "8px 10px", textAlign: "center" }}>{hasStock ? (<><input type="number" value={sel.qty || ""} onChange={(e) => updateSelection(row.id, "qty", e.target.value)} min={0} max={avail} placeholder="۰" disabled={!sel.jeldId} style={{ background: "rgba(255,255,255,.07)", border: "1px solid rgba(201,168,76,.25)", borderRadius: 6, color: "#e8d5a3", padding: "6px 8px", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 12, width: 60, textAlign: "center", opacity: sel.jeldId ? 1 : 0.5 }} />{sel.jeldId && avail > 0 && <div style={{ color: "#5a7a9a", fontSize: 9, marginTop: 2 }}>حداکثر: {avail}</div>}</>) : <span style={{ color: "#5a7a9a", fontSize: 11 }}>—</span>}</td>
                        <td style={{ padding: "10px 12px", textAlign: "center", color: rowTotal > 0 ? "#86efac" : "#5a7a9a", fontWeight: 700 }}>{rowTotal > 0 ? fmtR(rowTotal) + " ریال" : "—"}</td>
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>
            {grandTotal > 0 && <div style={{ background: "linear-gradient(90deg,rgba(201,168,76,.2),rgba(201,168,76,.05))", padding: "12px 18px", display: "flex", justifyContent: "space-between", alignItems: "center", borderTop: "1px solid rgba(201,168,76,.2)" }}><span style={{ color: "#f0d98a", fontWeight: 800, fontSize: 14 }}>جمع کل قابل پرداخت</span><span style={{ color: "#f0d98a", fontWeight: 800, fontSize: 18, direction: "ltr" }}>{fmtR(grandTotal)} ریال</span></div>}
          </div>
        </div>
        <div style={{ padding: "14px 22px", background: "rgba(0,0,0,.2)", borderTop: "1px solid rgba(255,255,255,.06)", display: "flex", justifyContent: "space-between", gap: 10 }}>
          <button className="wiz-btn wiz-btn-cancel" onClick={onCancel}>انصراف</button>
          <button className="wiz-btn wiz-btn-finish" onClick={handleConfirm} style={{ opacity: items.length === 0 ? 0.5 : 1 }}>✔ تأیید و چاپ رسید</button>
        </div>
      </div>
    </div>
  );
}

// ══════════════════════════════════════════════════════════════════════════════
// SAFTE RECEIPT PRINT VIEW
// ══════════════════════════════════════════════════════════════════════════════
function SafteReceiptPrint({ data }: { data: SafteSaleData }) {
  return (
    <div style={{ fontFamily: "'Vazirmatn','Tahoma',sans-serif", direction: "rtl", background: "#fff", color: "#1E3A5F", padding: "10px 8px", width: "100%", maxWidth: "100%", margin: 0 }}>
      <div style={{ background: "#0F2347", borderRadius: 8, padding: "14px 20px", display: "flex", alignItems: "center", justifyContent: "space-between", marginBottom: 20, borderRight: "5px solid #B8860B" }}><div style={{ display: "flex", alignItems: "center", gap: 10 }}><div style={{ width: 40, height: 40, background: "linear-gradient(135deg,#B8860B,#8B6508)", borderRadius: 8, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 20 }}>📜</div><div><div style={{ color: "#F5E6C0", fontSize: 15, fontWeight: 800 }}>رسید فروش سفته</div><div style={{ color: "#6B7C93", fontSize: 9, marginTop: 2 }}>Promissory Note Sale Receipt</div></div></div><div style={{ textAlign: "left" }}><div style={{ color: "#F5E6C0", fontSize: 10, fontWeight: 600 }}>تاریخ: {todayStr()}</div><div style={{ color: "#6B7C93", fontSize: 9, marginTop: 2 }}>شعبه بانک ملی ایران</div></div></div>
      <div style={{ border: "2px solid #B8860B", borderRadius: 8, padding: "18px 22px", marginBottom: 16, lineHeight: 2.2, fontSize: 13, color: "#1E3A5F", textAlign: "justify" }}>اینجانب{" "}<b style={{ color: "#0F2347", borderBottom: "1px solid #B8860B", padding: "0 4px" }}>{data.name}</b>{" "}به کد ملی{" "}<b style={{ color: "#0F2347", borderBottom: "1px solid #B8860B", padding: "0 4px", direction: "ltr", display: "inline-block" }}>{data.nationalId}</b>{" "}با حضور در شعبه بانک ملی ایران، تقاضای خرید سفته به مشخصات مندرج در جدول ذیل را نموده‌ام.</div>
      <div style={{ background: "#F8FAFD", border: "1px solid #C5D5E8", borderRadius: 6, padding: "10px 16px", marginBottom: 16, display: "flex", justifyContent: "space-between", fontSize: 12 }}><span style={{ color: "#6B7C93" }}>نوع پرداخت:</span><span style={{ color: "#1E3A5F", fontWeight: 700 }}>{data.paymentType === "cash" ? "💵 نقدی" : `🏦 برداشت از حساب ${data.accountNumber}`}</span></div>
      <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 11, marginBottom: 16 }}><thead><tr style={{ background: "#0F2347" }}><th style={{ padding: "8px 10px", color: "#F5E6C0", fontWeight: 700, border: "1px solid #1E3A5F", textAlign: "center" }}>ردیف</th><th style={{ padding: "8px 10px", color: "#F5E6C0", fontWeight: 700, border: "1px solid #1E3A5F", textAlign: "right" }}>نوع سفته</th><th style={{ padding: "8px 10px", color: "#F5E6C0", fontWeight: 700, border: "1px solid #1E3A5F", textAlign: "center" }}>سریال</th><th style={{ padding: "8px 10px", color: "#F5E6C0", fontWeight: 700, border: "1px solid #1E3A5F", textAlign: "center" }}>تعداد</th><th style={{ padding: "8px 10px", color: "#F5E6C0", fontWeight: 700, border: "1px solid #1E3A5F", textAlign: "center" }}>مبلغ واحد</th><th style={{ padding: "8px 10px", color: "#F5E6C0", fontWeight: 700, border: "1px solid #1E3A5F", textAlign: "center" }}>جمع (ریال)</th></tr></thead><tbody>{data.items.map((item, idx) => (<tr key={idx} style={{ background: idx % 2 === 0 ? "#fff" : "#F8FAFD" }}><td style={{ padding: "6px 10px", border: "1px solid #dde3ea", textAlign: "center", color: "#6B7C93" }}>{idx + 1}</td><td style={{ padding: "6px 10px", border: "1px solid #dde3ea", textAlign: "right", fontWeight: 700, color: "#1E3A5F" }}>{item.label}</td><td style={{ padding: "6px 10px", border: "1px solid #dde3ea", textAlign: "center", direction: "ltr", color: "#1E3A5F" }}>{item.serialStart}←{item.serialEnd}</td><td style={{ padding: "6px 10px", border: "1px solid #dde3ea", textAlign: "center", fontWeight: 700, color: "#1E3A5F" }}>{item.qty}</td><td style={{ padding: "6px 10px", border: "1px solid #dde3ea", textAlign: "center", color: "#1E3A5F" }}>{fmtR(item.unitValue)}</td><td style={{ padding: "6px 10px", border: "1px solid #dde3ea", textAlign: "center", fontWeight: 700, color: "#1E3A5F" }}>{fmtR(item.total)}</td></tr>))}<tr style={{ background: "#0F2347" }}><td colSpan={5} style={{ padding: "8px 12px", color: "#F5E6C0", fontWeight: 800, textAlign: "right", border: "1px solid #1E3A5F" }}>جمع کل</td><td style={{ padding: "8px 12px", color: "#F5E6C0", fontWeight: 800, textAlign: "center", border: "1px solid #1E3A5F", fontSize: 13 }}>{fmtR(data.grandTotal)}</td></tr></tbody></table>
      <div style={{ background: "#FFFDF5", border: "2px solid #B8860B", borderRadius: 8, padding: "16px 20px", marginBottom: 30, lineHeight: 2, fontSize: 12, color: "#1E3A5F", textAlign: "justify" }}>اینجانب تأیید می‌نمایم سفته‌های موجود در جدول بالا را تمام و کمال دریافت نموده‌ام.</div>
      <div style={{ display: "flex", justifyContent: "space-between", gap: 50 }}><div style={{ flex: 1, textAlign: "center" }}><div style={{ fontSize: 11, color: "#6B7C93", fontWeight: 700, marginBottom: 45 }}>امضای تحویل‌گیرنده (مشتری)</div><div style={{ borderTop: "1px solid #333", paddingTop: 6, fontSize: 10, color: "#1E3A5F", fontWeight: 600 }}>{data.name}</div></div><div style={{ flex: 1, textAlign: "center" }}><div style={{ fontSize: 11, color: "#6B7C93", fontWeight: 700, marginBottom: 45 }}>امضای متصدی بانک (تحویل‌دهنده)</div><div style={{ borderTop: "1px solid #333", paddingTop: 6, fontSize: 10, color: "#1E3A5F", fontWeight: 600 }}>مهر و امضا</div></div></div>
      <div style={{ marginTop: 25, paddingTop: 8, borderTop: "1px solid #B8860B", display: "flex", justifyContent: "space-between", fontSize: 9, color: "#6B7C93" }}><span>این رسید در دو نسخه تنظیم گردیده است</span><span>سامانه مدیریت خدمات بانکی</span></div>
    </div>
  );
}

// ══════════════════════════════════════════════════════════════════════════════
// BONDS PAGE — مدیریت اوراق بهادار (تمبر)
// ══════════════════════════════════════════════════════════════════════════════
function BondsPage() {
  const [data, setData] = useState<BondsData>(() => load(BONDS_KEY, defaultBonds));
  const [saved, setSaved] = useState(false);
  const settings: Settings = load(SETTINGS_KEY, defaultSettings);
  const cheques = loadCheques();

  const tazminFee = toN(settings.stampFeeTazmin);
  const beinBankFee = toN(settings.stampFeeBeinBank);
  const stampFee10 = toN(settings.stampFee10);
  const stampFee25 = toN(settings.stampFee25);
  const stampFee50 = toN(settings.stampFee50);
  const stampFee100 = toN(settings.stampFee100);

  const tazminQty = toN(data.tazminQty);
  const totalTazminCost = tazminQty * tazminFee;

  const beinBankQty = toN(data.beinBankQty);
  const totalBeinBankCost = beinBankQty * beinBankFee;

  const books10 = cheques.s10.length;
  const books25 = cheques.s25.length;
  const books50 = cheques.s50.length;
  const books100 = cheques.s100.length;

  const total10 = books10 * stampFee10;
  const total25 = books25 * stampFee25;
  const total50 = books50 * stampFee50;
  const total100 = books100 * stampFee100;

  const grandStampCost = totalTazminCost + totalBeinBankCost + total10 + total25 + total50 + total100;

  const TAX_STAMP_VALUE = 750000;
  const taxQty = toN(data.taxStampQty);
  const taxTotal = taxQty * TAX_STAMP_VALUE;

  const upd = (key: keyof BondsData, val: string) => {
    const nd = { ...data, [key]: val };
    setData(nd);
    save(BONDS_KEY, nd);
    setSaved(false);
  };

  const handleSave = () => {
    save(BONDS_KEY, data);
    setSaved(true);
    setTimeout(() => setSaved(false), 3000);
  };

  const inputStyle: React.CSSProperties = {
    background: "rgba(255,255,255,.09)", border: "1px solid rgba(201,168,76,.3)",
    borderRadius: 6, color: "#e8d5a3", padding: "8px 12px", width: 120, textAlign: "center",
    fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 13,
  };

  const noFeeSet = tazminFee === 0 && beinBankFee === 0 && stampFee10 === 0 && stampFee25 === 0 && stampFee50 === 0 && stampFee100 === 0;

  return (
    <div className="page-section">
      <div style={{ display: "flex", alignItems: "center", gap: 12, marginBottom: 28 }}>
        <div style={{ width: 42, height: 42, background: "linear-gradient(135deg,#c9a84c,#a07830)", borderRadius: 10, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 22 }}>📊</div>
        <div>
          <h2 style={{ color: "#f0d98a", fontSize: 22, fontWeight: 800 }}>مدیریت اوراق بهادار</h2>
          <p style={{ color: "#5a7a9a", fontSize: 12 }}>تمبر دسته چک و تمبر مالیاتی</p>
        </div>
      </div>

      {noFeeSet && (
        <div style={{ background: "rgba(251,191,36,.1)", border: "1px solid rgba(251,191,36,.3)", borderRadius: 10, padding: "12px 18px", marginBottom: 20, display: "flex", alignItems: "center", gap: 10 }}>
          <span style={{ fontSize: 18 }}>⚠️</span>
          <span style={{ color: "#fbbf24", fontSize: 13, fontWeight: 600 }}>هزینه تمبر در تنظیمات ثبت نشده — لطفاً ابتدا از قسمت ⚙️ تنظیمات » هزینه‌ها، مبلغ تمبر را وارد کنید.</span>
        </div>
      )}

      <div style={{ background: "rgba(10,22,40,.7)", border: "1px solid rgba(201,168,76,.2)", borderRadius: 16, overflow: "hidden", marginBottom: 24 }}>
        <div style={{ background: "linear-gradient(90deg,rgba(201,168,76,.2),rgba(201,168,76,.05))", borderBottom: "1px solid rgba(201,168,76,.2)", padding: "14px 20px", color: "#f0d98a", fontWeight: 800, fontSize: 16 }}>
          📄 تمبر دسته چک
        </div>
        <div style={{ overflowX: "auto" }}>
          <table className="cash-table">
            <thead>
              <tr>
                <th style={{ width: 50 }}>ردیف</th>
                <th>نوع دسته چک</th>
                <th>تعداد</th>
                <th>هزینه تمبر (ریال)</th>
                <th>جمع کل تمبر (ریال)</th>
              </tr>
            </thead>
            <tbody>
              <tr className="r-note">
                <td style={{ color: "#5a7a9a" }}>۱</td>
                <td style={{ color: "#c9a84c", fontWeight: 700 }}>تضمینی</td>
                <td>
                  <input type="number" value={data.tazminQty} onChange={e => upd("tazminQty", e.target.value)} placeholder="تعداد برگ" style={inputStyle} />
                </td>
                <td style={{ color: tazminFee > 0 ? "#86efac" : "#5a7a9a", fontWeight: 600 }}>
                  {tazminFee > 0 ? fmtR(tazminFee) : <span style={{ fontSize: 11 }}>تنظیم نشده</span>}
                </td>
                <td style={{ color: "#86efac", fontWeight: 700, fontSize: 14 }}>
                  {totalTazminCost > 0 ? fmtR(totalTazminCost) : "—"}
                </td>
              </tr>
              <tr className="r-note">
                <td style={{ color: "#5a7a9a" }}>۲</td>
                <td style={{ color: "#c9a84c", fontWeight: 700 }}>بین بانکی</td>
                <td>
                  <input type="number" value={data.beinBankQty} onChange={e => upd("beinBankQty", e.target.value)} placeholder="تعداد برگ" style={inputStyle} />
                </td>
                <td style={{ color: beinBankFee > 0 ? "#86efac" : "#5a7a9a", fontWeight: 600 }}>
                  {beinBankFee > 0 ? fmtR(beinBankFee) : <span style={{ fontSize: 11 }}>تنظیم نشده</span>}
                </td>
                <td style={{ color: "#86efac", fontWeight: 700, fontSize: 14 }}>
                  {totalBeinBankCost > 0 ? fmtR(totalBeinBankCost) : "—"}
                </td>
              </tr>

              <tr className="r-ic">
                <td style={{ color: "#5a7a9a" }}>۳</td>
                <td style={{ color: "#93c5fd", fontWeight: 700 }}>دسته چک ۱۰ برگی</td>
                <td style={{ color: "#93c5fd", fontWeight: 700 }}>{books10 > 0 ? `${books10} دسته` : "—"}</td>
                <td style={{ color: stampFee10 > 0 ? "#86efac" : "#5a7a9a", fontWeight: 600 }}>
                  {stampFee10 > 0 ? fmtR(stampFee10) : <span style={{ fontSize: 11 }}>تنظیم نشده</span>}
                </td>
                <td style={{ color: "#86efac", fontWeight: 700, fontSize: 14 }}>{total10 > 0 ? fmtR(total10) : "—"}</td>
              </tr>
              <tr className="r-ic">
                <td style={{ color: "#5a7a9a" }}>۴</td>
                <td style={{ color: "#93c5fd", fontWeight: 700 }}>دسته چک ۲۵ برگی</td>
                <td style={{ color: "#93c5fd", fontWeight: 700 }}>{books25 > 0 ? `${books25} دسته` : "—"}</td>
                <td style={{ color: stampFee25 > 0 ? "#86efac" : "#5a7a9a", fontWeight: 600 }}>
                  {stampFee25 > 0 ? fmtR(stampFee25) : <span style={{ fontSize: 11 }}>تنظیم نشده</span>}
                </td>
                <td style={{ color: "#86efac", fontWeight: 700, fontSize: 14 }}>{total25 > 0 ? fmtR(total25) : "—"}</td>
              </tr>
              <tr className="r-ic">
                <td style={{ color: "#5a7a9a" }}>۵</td>
                <td style={{ color: "#93c5fd", fontWeight: 700 }}>دسته چک ۵۰ برگی</td>
                <td style={{ color: "#93c5fd", fontWeight: 700 }}>{books50 > 0 ? `${books50} دسته` : "—"}</td>
                <td style={{ color: stampFee50 > 0 ? "#86efac" : "#5a7a9a", fontWeight: 600 }}>
                  {stampFee50 > 0 ? fmtR(stampFee50) : <span style={{ fontSize: 11 }}>تنظیم نشده</span>}
                </td>
                <td style={{ color: "#86efac", fontWeight: 700, fontSize: 14 }}>{total50 > 0 ? fmtR(total50) : "—"}</td>
              </tr>
              <tr className="r-ic">
                <td style={{ color: "#5a7a9a" }}>۶</td>
                <td style={{ color: "#93c5fd", fontWeight: 700 }}>دسته چک ۱۰۰ برگی</td>
                <td style={{ color: "#93c5fd", fontWeight: 700 }}>{books100 > 0 ? `${books100} دسته` : "—"}</td>
                <td style={{ color: stampFee100 > 0 ? "#86efac" : "#5a7a9a", fontWeight: 600 }}>
                  {stampFee100 > 0 ? fmtR(stampFee100) : <span style={{ fontSize: 11 }}>تنظیم نشده</span>}
                </td>
                <td style={{ color: "#86efac", fontWeight: 700, fontSize: 14 }}>{total100 > 0 ? fmtR(total100) : "—"}</td>
              </tr>
              <tr className="grand-row">
                <td colSpan={4} style={{ textAlign: "right", paddingRight: 20 }}>💰 جمع کل هزینه تمبر دسته چک</td>
                <td style={{ fontSize: 15 }}>{grandStampCost > 0 ? fmtR(grandStampCost) : "—"}</td>
              </tr>
            </tbody>
          </table>
        </div>
        <div style={{ padding: "10px 20px", borderTop: "1px solid rgba(255,255,255,.05)", fontSize: 11, color: "#5a7a9a" }}>
          💡 هزینه‌های تمبر از قسمت تنظیمات » هزینه‌ها خوانده می‌شود. برای تضمینی و بین‌بانکی فقط تعداد برگ را وارد کنید و برای دسته‌چک‌های ۱۰/۲۵/۵۰/۱۰۰ تعداد دسته‌ها از بخش چک به‌صورت خودکار خوانده می‌شود.
        </div>
      </div>

      {/* ═══ جدول تمبر مالیاتی ═══ */}
      <div style={{ background: "rgba(10,22,40,.7)", border: "1px solid rgba(96,165,250,.2)", borderRadius: 16, overflow: "hidden", marginBottom: 24 }}>
        <div style={{ background: "linear-gradient(90deg,rgba(96,165,250,.2),rgba(96,165,250,.05))", borderBottom: "1px solid rgba(96,165,250,.2)", padding: "14px 20px", color: "#93c5fd", fontWeight: 800, fontSize: 16 }}>
          🏷️ تمبر مالیاتی
        </div>
        <div style={{ overflowX: "auto" }}>
          <table className="cash-table">
            <thead>
              <tr>
                <th style={{ width: 50 }}>ردیف</th>
                <th>نوع تمبر</th>
                <th>ارزش واحد (ریال)</th>
                <th>تعداد</th>
                <th>جمع ارزش ریالی</th>
              </tr>
            </thead>
            <tbody>
              <tr className="r-note">
                <td style={{ color: "#5a7a9a" }}>۱</td>
                <td style={{ color: "#60a5fa", fontWeight: 700 }}>تمبر مالیاتی</td>
                <td style={{ color: "#c9a84c", fontWeight: 700 }}>{fmtR(TAX_STAMP_VALUE)}</td>
                <td>
                  <input
                    type="number"
                    value={data.taxStampQty}
                    onChange={e => upd("taxStampQty", e.target.value)}
                    placeholder="تعداد"
                    style={inputStyle}
                  />
                </td>
                <td style={{ color: "#86efac", fontWeight: 700, fontSize: 14 }}>
                  {taxTotal > 0 ? fmtR(taxTotal) : "—"}
                </td>
              </tr>
              <tr className="grand-row">
                <td colSpan={4} style={{ textAlign: "right", paddingRight: 20 }}>💰 جمع کل تمبر مالیاتی</td>
                <td style={{ fontSize: 15 }}>{taxTotal > 0 ? fmtR(taxTotal) + " ریال" : "—"}</td>
              </tr>
            </tbody>
          </table>
        </div>
      </div>

      <div style={{ display: "flex", alignItems: "center", gap: 16, marginBottom: 16 }}>
        <button onClick={handleSave} className="action-btn btn-enter" style={{ padding: "12px 32px" }}>✔ ذخیره اطلاعات</button>
        {saved && <span style={{ color: "#34d399", fontSize: 13, fontWeight: 700 }}>✓ ذخیره شد</span>}
      </div>
      <div style={{ fontSize: 12, color: "#5a7a9a" }}>
        💡 تعداد برگ‌های دسته چک به صورت اتوماتیک از بخش مدیریت چک دریافت می‌شود. فقط هزینه تمبر هر برگ را وارد کنید.
      </div>
    </div>
  );
}

// ══════════════════════════════════════════════════════════════════════════════
// CARDS PAGE — مدیریت کارت‌ها
// ══════════════════════════════════════════════════════════════════════════════
function CardsPage() {
  const [cards, setCards] = useState<CardRow[]>(() => load(CARDS_KEY, []));
  const [newName, setNewName] = useState("");
  const [saved, setSaved] = useState(false);
  const [showConfirm, setShowConfirm] = useState<number | null>(null);

  const LOW_CARD_THRESHOLD = 10;
  const lowCards = cards.filter((c) => toN(c.qty) <= LOW_CARD_THRESHOLD);

  const saveCards = (data: CardRow[]) => { setCards(data); save(CARDS_KEY, data); };

  const addCard = () => {
    if (!newName.trim()) return;
    const newCard: CardRow = { id: Date.now(), name: newName.trim(), qty: "" };
    saveCards([...cards, newCard]);
    setNewName("");
    setSaved(true);
    setTimeout(() => setSaved(false), 2000);
  };

  const updateQty = (id: number, val: string) => { saveCards(cards.map(c => c.id === id ? { ...c, qty: val } : c)); };
  const removeCard = (id: number) => { saveCards(cards.filter(c => c.id !== id)); setShowConfirm(null); };

  return (
    <div className="page-section">
      {showConfirm !== null && (
        <div className="confirm-overlay" onClick={() => setShowConfirm(null)}>
          <div className="confirm-box" onClick={e => e.stopPropagation()}>
            <div className="confirm-icon">🗑️</div>
            <div className="confirm-title">حذف کارت</div>
            <div className="confirm-msg">آیا از حذف این نوع کارت مطمئنید؟</div>
            <div className="confirm-btns">
              <button className="confirm-btn-no" onClick={() => setShowConfirm(null)}>انصراف</button>
              <button className="confirm-btn-ok" onClick={() => removeCard(showConfirm)}>بله، حذف شود</button>
            </div>
          </div>
        </div>
      )}

      <div style={{ display: "flex", alignItems: "center", gap: 12, marginBottom: 28 }}>
        <div style={{ width: 42, height: 42, background: "linear-gradient(135deg,#c9a84c,#a07830)", borderRadius: 10, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 22 }}>💳</div>
        <div>
          <h2 style={{ color: "#f0d98a", fontSize: 22, fontWeight: 800 }}>مدیریت کارت‌های شعبه</h2>
          <p style={{ color: "#5a7a9a", fontSize: 12 }}>ثبت انواع کارت و موجودی آنها در صندوق</p>
        </div>
      </div>

      <div style={{ background: "rgba(10,22,40,.7)", border: "1px solid rgba(201,168,76,.2)", borderRadius: 16, padding: 20, marginBottom: 24 }}>
        <div style={{ color: "#f0d98a", fontWeight: 700, fontSize: 14, marginBottom: 14 }}>➕ ایجاد عنوان کارت جدید</div>
        <div style={{ display: "flex", gap: 10, alignItems: "center" }}>
          <input type="text" value={newName} onChange={e => setNewName(e.target.value)} onKeyDown={e => e.key === "Enter" && addCard()} placeholder="نام کارت (مثال: کارت عابربانک، کارت هدیه، کارت اعتباری...)" style={{ flex: 1, background: "rgba(255,255,255,.07)", border: "1px solid rgba(201,168,76,.25)", borderRadius: 10, color: "#e8d5a3", padding: "12px 16px", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 14 }} />
          <button onClick={addCard} style={{ background: "linear-gradient(135deg,#059669,#047857)", color: "#fff", border: "none", borderRadius: 10, padding: "12px 28px", cursor: "pointer", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 14, fontWeight: 700, whiteSpace: "nowrap", boxShadow: "0 4px 14px rgba(5,150,105,.3)" }}>✔ افزودن</button>
        </div>
        {saved && <div style={{ color: "#34d399", fontSize: 12, marginTop: 8, fontWeight: 700 }}>✓ کارت اضافه شد</div>}
      </div>

      {lowCards.length > 0 && (
        <div style={{ background: "rgba(248,113,113,.1)", border: "1px solid rgba(248,113,113,.25)", borderRadius: 12, padding: "12px 16px", marginBottom: 16 }}>
          <div style={{ color: "#f87171", fontWeight: 800, fontSize: 13, marginBottom: 6 }}>⚠️ هشدار کمبود موجودی کارت</div>
          <div style={{ color: "#fca5a5", fontSize: 12, lineHeight: 1.9 }}>
            {lowCards.map((c, i) => <span key={c.id}>{c.name} ({fmtR(toN(c.qty))} عدد{toN(c.qty) === 0 ? " — اتمام موجودی" : ""}){i < lowCards.length - 1 ? "، " : ""}</span>)}
          </div>
        </div>
      )}

      <div style={{ background: "rgba(10,22,40,.7)", border: "1px solid rgba(201,168,76,.2)", borderRadius: 16, overflow: "hidden" }}>
        <div style={{ background: "linear-gradient(90deg,rgba(201,168,76,.2),rgba(201,168,76,.05))", borderBottom: "1px solid rgba(201,168,76,.2)", padding: "14px 20px", color: "#f0d98a", fontWeight: 800, fontSize: 16 }}>
          💳 لیست کارت‌های شعبه
        </div>
        <div style={{ overflowX: "auto" }}>
          <table className="cash-table">
            <thead>
              <tr>
                <th style={{ width: 50 }}>ردیف</th>
                <th>عنوان کارت</th>
                <th style={{ width: 150 }}>تعداد موجود در صندوق</th>
                <th style={{ width: 80 }}>عملیات</th>
              </tr>
            </thead>
            <tbody>
              {cards.length === 0 ? (
                <tr><td colSpan={4} style={{ textAlign: "center", color: "#3a5a7a", padding: 32, fontSize: 13 }}>هیچ کارتی ثبت نشده — ابتدا عنوان کارت جدید ایجاد کنید</td></tr>
              ) : cards.map((c, idx) => (
                <tr key={c.id} className="r-note" style={toN(c.qty) <= LOW_CARD_THRESHOLD ? { boxShadow: "inset 0 0 0 1px rgba(248,113,113,.35)" } : undefined}>
                  <td style={{ color: "#5a7a9a" }}>{idx + 1}</td>
                  <td style={{ color: "#c9a84c", fontWeight: 700 }}>{c.name}</td>
                  <td>
                    <input type="number" value={c.qty} onChange={e => updateQty(c.id, e.target.value)} placeholder="تعداد" style={{ background: "rgba(255,255,255,.09)", border: "1px solid rgba(201,168,76,.3)", borderRadius: 6, color: "#e8d5a3", padding: "8px 12px", width: 100, textAlign: "center", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 13 }} />
                  </td>
                  <td>
                    <button onClick={() => setShowConfirm(c.id)} style={{ background: "rgba(220,38,38,.15)", border: "1px solid rgba(220,38,38,.2)", color: "#f87171", borderRadius: 6, padding: "5px 12px", cursor: "pointer", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 12, fontWeight: 700 }}>حذف</button>
                  </td>
                </tr>
              ))}
              {cards.length > 0 && (
                <tr className="grand-row">
                  <td colSpan={2} style={{ textAlign: "right", paddingRight: 20 }}>💳 جمع کل کارت‌ها</td>
                  <td style={{ fontSize: 15 }}>{fmtR(cards.reduce((s, c) => s + toN(c.qty), 0))} عدد</td>
                  <td></td>
                </tr>
              )}
            </tbody>
          </table>
        </div>
      </div>

      <div style={{ marginTop: 16, fontSize: 12, color: "#5a7a9a" }}>
        💡 اطلاعات کارت‌ها در گزارش سیتواسیون شعبه (صفحه غیرنقدی) نمایش داده می‌شود
      </div>
    </div>
  );
}

// ══════════════════════════════════════════════════════════════════════════════
// SITUATION PAGE — صفحه سیتواسیون شعبه
// ══════════════════════════════════════════════════════════════════════════════
function SituationPage({ fundData, fundDaily: _fundDaily, settings: _settings }: { fundData: FundData; fundDaily: DailyData; settings: Settings }) {
  const cheques = loadCheques();
  const safteRows = loadSafte();
  const tH = secTotal(fundData.healthy), tI = secTotal(fundData.iran), tW = secTotal(fundData.worn);
  const tT = toN(fundData.torn.rial), tN = toN(fundData.nickel.rial);
  const grand = tH + tI + tW + tT + tN;

  return (
    <div className="page-section">
      <div style={{ display: "flex", alignItems: "center", gap: 12, marginBottom: 24 }}>
        <div style={{ width: 42, height: 42, background: "linear-gradient(135deg,#c9a84c,#a07830)", borderRadius: 10, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 22 }}>🖨️</div>
        <div><h2 style={{ color: "#f0d98a", fontSize: 22, fontWeight: 800 }}>چاپ سیتواسیون شعبه</h2><p style={{ color: "#5a7a9a", fontSize: 12 }}>گزارش کامل وضعیت نقدی و غیرنقدی شعبه</p></div>
      </div>

      <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 20, marginBottom: 24 }}>
        <div style={{ background: "rgba(10,22,40,.7)", border: "1px solid rgba(201,168,76,.2)", borderRadius: 14, padding: 20 }}>
          <div style={{ color: "#f0d98a", fontWeight: 700, fontSize: 15, marginBottom: 14 }}>💰 خلاصه وضعیت نقدی (صفحه اول)</div>
          <div style={{ display: "flex", flexDirection: "column", gap: 8, fontSize: 13 }}>
            <div style={{ display: "flex", justifyContent: "space-between" }}><span style={{ color: "#6a8aaa" }}>اسکناس سالم</span><span style={{ color: "#86efac", fontWeight: 700 }}>{fmtR(tH)} ریال</span></div>
            <div style={{ display: "flex", justifyContent: "space-between" }}><span style={{ color: "#6a8aaa" }}>ایران چک</span><span style={{ color: "#c084fc", fontWeight: 700 }}>{fmtR(tI)} ریال</span></div>
            <div style={{ display: "flex", justifyContent: "space-between" }}><span style={{ color: "#6a8aaa" }}>فرسوده</span><span style={{ color: "#fb923c", fontWeight: 700 }}>{fmtR(tW)} ریال</span></div>
            <div style={{ display: "flex", justifyContent: "space-between" }}><span style={{ color: "#6a8aaa" }}>تکیه و ناقص</span><span style={{ color: "#fbbf24", fontWeight: 700 }}>{fmtR(tT)} ریال</span></div>
            <div style={{ display: "flex", justifyContent: "space-between" }}><span style={{ color: "#6a8aaa" }}>نیکل</span><span style={{ color: "#a3e635", fontWeight: 700 }}>{fmtR(tN)} ریال</span></div>
            <div style={{ borderTop: "1px solid rgba(201,168,76,.2)", paddingTop: 8, display: "flex", justifyContent: "space-between" }}><span style={{ color: "#f0d98a", fontWeight: 800 }}>جمع کل</span><span style={{ color: "#f0d98a", fontWeight: 800, fontSize: 16 }}>{fmtR(grand)} ریال</span></div>
          </div>
        </div>
        <div style={{ background: "rgba(10,22,40,.7)", border: "1px solid rgba(96,165,250,.2)", borderRadius: 14, padding: 20 }}>
          <div style={{ color: "#60a5fa", fontWeight: 700, fontSize: 15, marginBottom: 14 }}>📋 خلاصه وضعیت غیرنقدی (صفحه دوم)</div>
          <div style={{ display: "flex", flexDirection: "column", gap: 8, fontSize: 13 }}>
            <div style={{ display: "flex", justifyContent: "space-between" }}><span style={{ color: "#6a8aaa" }}>دسته چک ۱۰ برگی</span><span style={{ color: "#93c5fd", fontWeight: 700 }}>{cheques.s10.length} دسته</span></div>
            <div style={{ display: "flex", justifyContent: "space-between" }}><span style={{ color: "#6a8aaa" }}>دسته چک ۲۵ برگی</span><span style={{ color: "#93c5fd", fontWeight: 700 }}>{cheques.s25.length} دسته</span></div>
            <div style={{ display: "flex", justifyContent: "space-between" }}><span style={{ color: "#6a8aaa" }}>دسته چک ۵۰ برگی</span><span style={{ color: "#93c5fd", fontWeight: 700 }}>{cheques.s50.length} دسته</span></div>
            <div style={{ display: "flex", justifyContent: "space-between" }}><span style={{ color: "#6a8aaa" }}>دسته چک ۱۰۰ برگی</span><span style={{ color: "#93c5fd", fontWeight: 700 }}>{cheques.s100.length} دسته</span></div>
            <div style={{ borderTop: "1px solid rgba(96,165,250,.15)", paddingTop: 8 }} />
            {safteRows.length > 0 ? safteRows.map((r, i) => (
              <div key={i} style={{ display: "flex", justifyContent: "space-between" }}><span style={{ color: "#6a8aaa" }}>سفته {r.label}</span><span style={{ color: "#c084fc", fontWeight: 700 }}>{fmtR(r.stock || 0)} برگ</span></div>
            )) : <div style={{ color: "#3a5a7a", fontSize: 12 }}>سفته‌ای ثبت نشده</div>}
          </div>
        </div>
      </div>

      <button className="action-btn btn-print" onClick={() => window.print()} style={{ padding: "14px 36px", fontSize: 15 }}>🖨️ چاپ سیتواسیون / ذخیره PDF</button>
      <p style={{ color: "#5a7a9a", fontSize: 11, marginTop: 10 }}>💡 صفحه اول: گزارش نقدی (صندوق) — صفحه دوم: گزارش غیرنقدی (چک، سفته، کارت)</p>
    </div>
  );
}

// ══════════════════════════════════════════════════════════════════════════════
// SITUATION PRINT VIEW — نمای چاپی سیتواسیون
// ══════════════════════════════════════════════════════════════════════════════
function SituationPrintView({ fundData, fundDaily, settings }: { fundData: FundData; fundDaily: DailyData; settings: Settings }) {
  const cheques = loadCheques();
  const safteRows = loadSafte();
  const tH = secTotal(fundData.healthy), tI = secTotal(fundData.iran), tW = secTotal(fundData.worn);
  const tT = toN(fundData.torn.rial), tN = toN(fundData.nickel.rial);
  const grand = tH + tI + tW + tT + tN;
  const recv = toN(fundDaily.received), paid = toN(fundDaily.paid);
  const dayBal = recv - paid, diff = dayBal - grand, hasD = recv > 0 || paid > 0;

  let sTxt = "", sCol = "#1A7A4A";
  if (hasD) {
    if (diff === 0) { sTxt = "✓ حساب تراز می‌باشد"; sCol = "#1A7A4A"; }
    else if (diff < 0) { sTxt = `⚠ کسر صندوق (${fmtR(Math.abs(diff))} ریال)`; sCol = "#C0392B"; }
    else { sTxt = `↑ فزونی صندوق (${fmtR(diff)} ریال)`; sCol = "#1A4A8A"; }
  }

  const branchName = settings.branchName || "شعبه مرکزی";
  const bankName = settings.bankName || "بانک ملی ایران";

  const PR = ({ r, shade, nc }: { r: NoteRow; shade: boolean; nc: string }) => { const { sheets, rv } = calcRow(r); return (<tr className={shade ? "p-shade" : ""}><td style={{ textAlign: "right", fontWeight: 700, color: nc }}>{r.name}</td><td style={{ textAlign: "center" }}>{r.bundles || "—"}</td><td style={{ textAlign: "center" }}>{r.count || "—"}</td><td style={{ textAlign: "center", color: "#1E3A5F" }}>{sheets > 0 ? fmtR(sheets) : "—"}</td><td style={{ textAlign: "center", fontWeight: 700, color: "#1E3A5F" }}>{rv > 0 ? fmtR(rv) : "—"}</td></tr>); };
  const RR = ({ name, rial, shade }: { name: string; rial: number; shade: boolean }) => (<tr className={shade ? "p-shade" : ""}><td style={{ textAlign: "right", fontWeight: 700 }}>{name}</td><td colSpan={3} style={{ textAlign: "center", color: "#999", fontSize: "9px" }}>فقط ارزش ریالی</td><td style={{ textAlign: "center", fontWeight: 700, color: "#1E3A5F" }}>{rial > 0 ? fmtR(rial) : "—"}</td></tr>);
  const PS = ({ label, bg }: { label: string; bg: string }) => (<tr className="p-sec"><td colSpan={5} style={{ background: bg }}>{label}</td></tr>);
  const PB = ({ label, total }: { label: string; total: number }) => (<tr className="p-sub"><td colSpan={4} style={{ textAlign: "right" }}>جمع {label}</td><td style={{ textAlign: "center" }}>{total > 0 ? fmtR(total) : "—"}</td></tr>);

  return (
    <div style={{ fontFamily: "'Vazirmatn','Tahoma',sans-serif", direction: "rtl", background: "#fff", color: "#1E3A5F" }}>
      {/* ═══════════ صفحه اول: گزارش نقدی ═══════════ */}
      <div style={{ padding: 4 }}>
        <div className="p-header"><div className="p-hright"><div className="p-hicon">🏦</div><div><div className="p-htitle">سیتواسیون {branchName} — گزارش نقدی</div><div className="p-hsub">{bankName} | Cash Situation Report</div></div></div><div><div className="p-hdate">تاریخ: {todayStr()}</div><div className="p-hbranch">{branchName}</div></div></div>
        <div className="p-cards"><div className="p-bal"><div className="p-bal-hdr">💰 موجودی کل صندوق</div><div className="p-bal-body"><div className="p-bal-amt">{fmtR(grand)} <span className="p-bal-unit">ریال</span></div>{sTxt && <div className="p-bal-st" style={{ color: sCol }}>{sTxt}</div>}</div></div><div className="p-daily"><div className="p-daily-hdr">📅 تراز روزانه</div><div className="p-daily-body"><div className="p-dc"><div className="p-dlbl">دریافتی</div><div className="p-dval" style={{ color: "#1A7A4A" }}>{recv > 0 ? fmtR(recv) : "—"}</div></div><div className="p-dc"><div className="p-dlbl">پرداختی</div><div className="p-dval" style={{ color: "#C0392B" }}>{paid > 0 ? fmtR(paid) : "—"}</div></div><div className="p-dc"><div className="p-dlbl">مانده</div><div className="p-dval">{hasD ? fmtR(dayBal) : "—"}</div></div></div></div></div>
        <div className="p-ttitle">جدول وضعیت صندوق وجوه نقد<span>هر بسته = ۱۰۰ برگ</span></div>
        <table className="p-tbl"><thead><tr><th style={{ textAlign: "right", width: "22%" }}>نام اسکناس</th><th style={{ width: "13%" }}>بسته</th><th style={{ width: "13%" }}>تعداد</th><th style={{ width: "17%" }}>جمع برگ</th><th style={{ width: "25%" }}>ارزش ریالی</th></tr></thead><tbody>
          <PS label="✓  اسکناس‌های سالم" bg="#1A3A5F" />{fundData.healthy.map((r, i) => <PR key={`h${i}`} r={r} shade={i % 2 === 1} nc="#7A5C00" />)}
          <PS label="★  ایران چک" bg="#2D1450" />{fundData.iran.map((r, i) => <PR key={`i${i}`} r={r} shade={i % 2 === 1} nc="#4A0080" />)}
          <PB label="اسکناس سالم + ایران چک" total={tH + tI} />
          <PS label="○  اسکناس‌های فرسوده" bg="#4A1A00" />{fundData.worn.map((r, i) => <PR key={`w${i}`} r={r} shade={i % 2 === 1} nc="#8B3A00" />)}
          <PB label="فرسوده" total={tW} />
          <PS label="△  تکیه و ناقص" bg="#3A3000" /><RR name="تکیه و ناقص" rial={tT} shade={false} />
          <PS label="◇  نیکل" bg="#0F3020" /><RR name="نیکل" rial={tN} shade={true} />
          <tr className="p-grand"><td colSpan={4} style={{ textAlign: "right" }}>💰 جمع کل موجودی نقدی صندوق</td><td style={{ textAlign: "center" }}>{fmtR(grand)}</td></tr>
        </tbody></table>
        <div className="p-footer"><div className="p-sig">امضای مسئول صندوق: <span className="p-sig-line">&nbsp;</span></div><div>{bankName}</div><div>تاریخ: {todayStr()}</div></div>
      </div>

      {/* ═══════════ صفحه دوم: گزارش غیرنقدی ═══════════ */}
      <div style={{ pageBreakBefore: "always", padding: 4 }}>
        <div className="p-header"><div className="p-hright"><div className="p-hicon">📋</div><div><div className="p-htitle">سیتواسیون {branchName} — گزارش غیرنقدی</div><div className="p-hsub">{bankName} | Non-Cash Situation Report</div></div></div><div><div className="p-hdate">تاریخ: {todayStr()}</div><div className="p-hbranch">{branchName}</div></div></div>

        {/* بخش چک */}
        <div className="p-ttitle" style={{ marginTop: 10 }}>📄 گزارش دسته چک‌های شعبه</div>
        <table className="p-tbl"><thead><tr><th style={{ width: "10%" }}>ردیف</th><th>نوع دسته چک</th><th style={{ width: "20%" }}>تعداد موجود</th><th style={{ width: "25%" }}>جمع کل هزینه تمبر دسته چک (ریال)</th></tr></thead><tbody>
          {[{ label: "دسته چک ۱۰ برگی", count: cheques.s10.length, totalCost: cheques.s10.length * (toN(settings.stampFee10) * 10) }, { label: "دسته چک ۲۵ برگی", count: cheques.s25.length, totalCost: cheques.s25.length * (toN(settings.stampFee25) * 25) }, { label: "دسته چک ۵۰ برگی", count: cheques.s50.length, totalCost: cheques.s50.length * (toN(settings.stampFee50) * 50) }, { label: "دسته چک ۱۰۰ برگی", count: cheques.s100.length, totalCost: cheques.s100.length * (toN(settings.stampFee100) * 100) }].map((r, i) => (
            <tr key={i} className={i % 2 === 1 ? "p-shade" : ""}><td style={{ textAlign: "center", color: "#6B7C93" }}>{i + 1}</td><td style={{ textAlign: "right", fontWeight: 700 }}>{r.label}</td><td style={{ textAlign: "center", fontWeight: 700, color: "#1E3A5F" }}>{r.count} دسته</td><td style={{ textAlign: "center", fontWeight: 700, color: "#1E3A5F" }}>{r.totalCost > 0 ? fmtR(r.totalCost) : "—"}</td></tr>
          ))}
          <tr className="p-sub"><td colSpan={2} style={{ textAlign: "right" }}>جمع کل دسته چک‌ها</td><td style={{ textAlign: "center" }}>{cheques.s10.length + cheques.s25.length + cheques.s50.length + cheques.s100.length} دسته</td><td style={{ textAlign: "center" }}>{fmtR(cheques.s10.length * (toN(settings.stampFee10) * 10) + cheques.s25.length * (toN(settings.stampFee25) * 25) + cheques.s50.length * (toN(settings.stampFee50) * 50) + cheques.s100.length * (toN(settings.stampFee100) * 100))}</td></tr>
        </tbody></table>

        {/* بخش سفته */}
        <div className="p-ttitle" style={{ marginTop: 16 }}>📜 گزارش سفته‌های شعبه</div>
        <table className="p-tbl"><thead><tr><th style={{ width: "10%" }}>ردیف</th><th>نوع سفته</th><th>موجودی (برگ)</th><th>ارزش واحد (ریال)</th><th>ارزش کل (ریال)</th></tr></thead><tbody>
          {safteRows.length === 0 ? <tr><td colSpan={5} style={{ textAlign: "center", color: "#999", padding: 16 }}>سفته‌ای ثبت نشده است</td></tr> : safteRows.map((r, i) => (
            <tr key={i} className={i % 2 === 1 ? "p-shade" : ""}><td style={{ textAlign: "center", color: "#6B7C93" }}>{i + 1}</td><td style={{ textAlign: "right", fontWeight: 700 }}>{r.label}</td><td style={{ textAlign: "center", fontWeight: 700, color: "#1E3A5F" }}>{fmtR(r.stock || 0)}</td><td style={{ textAlign: "center", color: "#1E3A5F" }}>{r.value > 0 ? fmtR(r.value) : "—"}</td><td style={{ textAlign: "center", fontWeight: 700, color: "#1E3A5F" }}>{r.value > 0 && r.stock > 0 ? fmtR(r.value * r.stock) : "—"}</td></tr>
          ))}
          {safteRows.length > 0 && <tr className="p-sub"><td colSpan={4} style={{ textAlign: "right" }}>جمع کل ارزش سفته‌ها</td><td style={{ textAlign: "center" }}>{fmtR(safteRows.reduce((s, r) => s + (r.value > 0 && r.stock > 0 ? r.value * r.stock : 0), 0))}</td></tr>}
        </tbody></table>

        {/* بخش تمبر دسته چک */}
        <div className="p-ttitle" style={{ marginTop: 16 }}>📊 گزارش تمبر دسته چک</div>
        <table className="p-tbl"><thead><tr><th style={{ width: "10%" }}>ردیف</th><th>نوع</th><th>تعداد (برگ)</th><th>هزینه تمبر هر برگ</th><th>جمع کل (ریال)</th></tr></thead><tbody>
          {(() => { const bd: BondsData = load(BONDS_KEY, defaultBonds); const st: Settings = load(SETTINGS_KEY, defaultSettings); const tQ = toN(bd.tazminQty), tF = toN(st.stampFeeTazmin); const bQ = toN(bd.beinBankQty), bF = toN(st.stampFeeBeinBank); const tC = tQ * tF, bC = bQ * bF; return (<><tr><td style={{ textAlign: "center", color: "#6B7C93" }}>۱</td><td style={{ textAlign: "right", fontWeight: 700 }}>تضمینی</td><td style={{ textAlign: "center" }}>{tQ > 0 ? fmtR(tQ) : "—"}</td><td style={{ textAlign: "center" }}>{tF > 0 ? fmtR(tF) : "—"}</td><td style={{ textAlign: "center", fontWeight: 700 }}>{tC > 0 ? fmtR(tC) : "—"}</td></tr><tr className="p-shade"><td style={{ textAlign: "center", color: "#6B7C93" }}>۲</td><td style={{ textAlign: "right", fontWeight: 700 }}>بین بانکی</td><td style={{ textAlign: "center" }}>{bQ > 0 ? fmtR(bQ) : "—"}</td><td style={{ textAlign: "center" }}>{bF > 0 ? fmtR(bF) : "—"}</td><td style={{ textAlign: "center", fontWeight: 700 }}>{bC > 0 ? fmtR(bC) : "—"}</td></tr><tr className="p-sub"><td colSpan={4} style={{ textAlign: "right" }}>جمع کل تمبر دسته چک</td><td style={{ textAlign: "center" }}>{tC + bC > 0 ? fmtR(tC + bC) : "—"}</td></tr></>); })()}
        </tbody></table>

        {/* بخش تمبر مالیاتی */}
        <div className="p-ttitle" style={{ marginTop: 16 }}>🏷️ گزارش تمبر مالیاتی</div>
        <table className="p-tbl"><thead><tr><th style={{ width: "10%" }}>ردیف</th><th>نوع تمبر</th><th>ارزش واحد (ریال)</th><th>تعداد</th><th>جمع ارزش (ریال)</th></tr></thead><tbody>
          {(() => { const bd: BondsData = load(BONDS_KEY, defaultBonds); const q = toN(bd.taxStampQty); const tv = 750000; return (<><tr><td style={{ textAlign: "center", color: "#6B7C93" }}>۱</td><td style={{ textAlign: "right", fontWeight: 700 }}>تمبر مالیاتی</td><td style={{ textAlign: "center" }}>{fmtR(tv)}</td><td style={{ textAlign: "center", fontWeight: 700 }}>{q > 0 ? fmtR(q) : "—"}</td><td style={{ textAlign: "center", fontWeight: 700 }}>{q > 0 ? fmtR(q * tv) : "—"}</td></tr><tr className="p-sub"><td colSpan={4} style={{ textAlign: "right" }}>جمع کل تمبر مالیاتی</td><td style={{ textAlign: "center" }}>{q > 0 ? fmtR(q * tv) : "—"}</td></tr></>); })()}
        </tbody></table>

        {/* بخش کارت */}
        <div className="p-ttitle" style={{ marginTop: 16 }}>💳 گزارش کارت‌های شعبه</div>
        {(() => {
          const cardsList: CardRow[] = load(CARDS_KEY, []);
          if (cardsList.length === 0) return <table className="p-tbl"><tbody><tr><td style={{ textAlign: "center", color: "#999", padding: 16, fontSize: 11 }}>کارتی ثبت نشده است</td></tr></tbody></table>;
          return (
            <table className="p-tbl">
              <thead><tr>{cardsList.map((c, i) => <th key={i} style={{ textAlign: "center" }}>{c.name}</th>)}</tr></thead>
              <tbody>
                <tr>{cardsList.map((c, i) => <td key={i} style={{ textAlign: "center", fontWeight: 700, color: "#1E3A5F" }}>{toN(c.qty) > 0 ? `${fmtR(toN(c.qty))} عدد` : "—"}</td>)}</tr>
                <tr className="p-sub"><td colSpan={cardsList.length} style={{ textAlign: "center" }}>جمع کل کارت‌ها: {fmtR(cardsList.reduce((s, c) => s + toN(c.qty), 0))} عدد</td></tr>
              </tbody>
            </table>
          );
        })()}

        <div className="p-footer" style={{ marginTop: 16 }}>
          <div className="p-sig">امضای رئیس شعبه: <span className="p-sig-line">&nbsp;</span></div>
          <div className="p-sig">امضای متصدی خزانه: <span className="p-sig-line">&nbsp;</span></div>
          <div>تاریخ: {todayStr()}</div>
        </div>
      </div>
    </div>
  );
}

// ══════════════════════════════════════════════════════════════════════════════
// SETTINGS PAGE
// ══════════════════════════════════════════════════════════════════════════════
function SettingsPage({ settings, onSave }: { settings: Settings; onSave: (s: Settings) => void }) {
  const [draft, setDraft] = useState<Settings>({ ...settings });
  const [saved, setSaved] = useState(false);
  const [showClearConfirm, setShowClearConfirm] = useState(false);
  const [activeSection, setActiveSection] = useState<string | null>(null);
  const [newNoteName, setNewNoteName] = useState("");
  const [newNoteValue, setNewNoteValue] = useState("");
  const [newIranName, setNewIranName] = useState("");
  const [newIranValue, setNewIranValue] = useState("");

  const updStr = (key: 'logo' | 'branchName' | 'branchCode' | 'operatorName' | 'bankName' | 'printHeader' | 'printFooter', val: string) => { setDraft(prev => ({ ...prev, [key]: val })); setSaved(false); };

  const handleLogoUpload = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    if (file.size > 500000) { alert("حجم فایل نباید بیشتر از ۵۰۰ کیلوبایت باشد"); return; }
    const reader = new FileReader();
    reader.onloadend = () => { updStr("logo", reader.result as string); };
    reader.readAsDataURL(file);
  };

  const handleSave = () => { onSave(draft); setSaved(true); setTimeout(() => setSaved(false), 3000); };
  const handleClearAllData = () => { import("./db").then(({ dbClearAll }) => dbClearAll()).catch(() => {}); localStorage.clear(); window.location.reload(); };

  const addNote = () => { const val = Number(newNoteValue); if (!newNoteName.trim() || !val || val <= 0) return; setDraft(prev => ({ ...prev, customNotes: [...prev.customNotes, { name: newNoteName.trim(), value: val }] })); setNewNoteName(""); setNewNoteValue(""); };
  const removeNote = (idx: number) => { setDraft(prev => ({ ...prev, customNotes: prev.customNotes.filter((_, i) => i !== idx) })); };
  const addIran = () => { const val = Number(newIranValue); if (!newIranName.trim() || !val || val <= 0) return; setDraft(prev => ({ ...prev, customIranChecks: [...prev.customIranChecks, { name: newIranName.trim(), value: val }] })); setNewIranName(""); setNewIranValue(""); };
  const removeIran = (idx: number) => { setDraft(prev => ({ ...prev, customIranChecks: prev.customIranChecks.filter((_, i) => i !== idx) })); };

  const renderTextField = (label: string, field: 'logo' | 'branchName' | 'branchCode' | 'operatorName' | 'bankName' | 'printHeader' | 'printFooter', placeholder?: string, dir?: "ltr" | "rtl") => (
    <div style={{ display: "flex", flexDirection: "column", gap: 6 }}>
      <label style={{ color: "#9bb5d4", fontSize: 12, fontWeight: 600 }}>{label}</label>
      <input type="text" value={draft[field]} onChange={(e) => updStr(field, e.target.value)} placeholder={placeholder} dir={dir || "rtl"} style={{ background: "rgba(255,255,255,.07)", border: "1px solid rgba(201,168,76,.25)", borderRadius: 10, color: "#e8d5a3", padding: "12px 16px", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 14 }} />
    </div>
  );

  const sections = [
    { id: "general", icon: "🖼️", title: "تنظیمات عمومی", sub: "لوگو و اطلاعات شعبه" },
    { id: "fund", icon: "💰", title: "تنظیمات صندوق", sub: "مدیریت مبالغ اسکناس و ایران چک" },
    { id: "fees", icon: "💲", title: "هزینه‌ها و کارمزدها", sub: "تمبر دسته چک، صدور چک، کارمزد سفته" },
    { id: "sibaei", icon: "🔗", title: "بارگذاری کدهای سیبایی و سایمایی", sub: "بارگذاری و مدیریت کدهای سیبایی و قالب‌های سایما" },
    { id: "backup", icon: "💾", title: "پشتیبان‌گیری و بازیابی", sub: "ذخیره و بازیابی اطلاعات در پوشه محلی" },
    { id: "print", icon: "🖨️", title: "تنظیمات چاپ", sub: "سربرگ و پاورقی رسیدها" },
    { id: "danger", icon: "⚠️", title: "منطقه خطرناک", sub: "حذف اطلاعات" },
  ];

  return (
    <div className="page-section">
      {showClearConfirm && (
        <div className="confirm-overlay" onClick={() => setShowClearConfirm(false)}>
          <div className="confirm-box" onClick={e => e.stopPropagation()}>
            <div className="confirm-icon">🗑️</div><div className="confirm-title">حذف تمام اطلاعات</div><div className="confirm-msg">تمام اطلاعات برنامه پاک خواهد شد.<br />آیا مطمئنید؟</div>
            <div className="confirm-btns"><button className="confirm-btn-no" onClick={() => setShowClearConfirm(false)}>انصراف</button><button className="confirm-btn-ok" onClick={handleClearAllData}>بله، همه پاک شود</button></div>
          </div>
        </div>
      )}

      <div style={{ display: "flex", alignItems: "center", gap: 12, marginBottom: 32 }}>
        <div style={{ width: 42, height: 42, background: "linear-gradient(135deg,#c9a84c,#a07830)", borderRadius: 10, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 22 }}>⚙️</div>
        <div><h2 style={{ color: "#f0d98a", fontSize: 22, fontWeight: 800 }}>تنظیمات سامانه</h2><p style={{ color: "#5a7a9a", fontSize: 12 }}>روی هر بخش کلیک کنید تا تنظیماتش باز شود</p></div>
      </div>

      <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit,minmax(200px,1fr))", gap: 14, marginBottom: 28 }}>
        {sections.map(s => (
          <button key={s.id} onClick={() => setActiveSection(activeSection === s.id ? null : s.id)} style={{ background: activeSection === s.id ? "linear-gradient(145deg,rgba(201,168,76,.2),rgba(201,168,76,.08))" : "rgba(10,22,40,.7)", border: `1px solid ${activeSection === s.id ? "rgba(201,168,76,.5)" : "rgba(201,168,76,.15)"}`, borderRadius: 14, padding: "18px 16px", cursor: "pointer", transition: "all .3s", display: "flex", alignItems: "center", gap: 12, textAlign: "right", fontFamily: "'Vazirmatn',Tahoma,sans-serif", transform: activeSection === s.id ? "scale(1.02)" : "none" }}>
            <span style={{ fontSize: 28 }}>{s.icon}</span>
            <div><div style={{ color: activeSection === s.id ? "#f0d98a" : "#e8d5a3", fontWeight: 700, fontSize: 14 }}>{s.title}</div><div style={{ color: "#5a7a9a", fontSize: 11, marginTop: 2 }}>{s.sub}</div></div>
            <span style={{ marginRight: "auto", color: "#5a7a9a", fontSize: 18, transition: "transform .3s", transform: activeSection === s.id ? "rotate(90deg)" : "none" }}>◀</span>
          </button>
        ))}
      </div>

      {/* ═══ GENERAL SECTION ═══ */}
      {activeSection === "general" && (
        <div style={{ animation: "fadeIn .3s ease" }}>
          <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 24, maxWidth: 900 }}>
            <div style={{ background: "rgba(10,22,40,.7)", border: "1px solid rgba(201,168,76,.2)", borderRadius: 16, padding: 24 }}>
              <h3 style={{ color: "#f0d98a", fontSize: 15, fontWeight: 700, marginBottom: 20 }}>🖼️ لوگوی سازمان</h3>
              <div style={{ display: "flex", flexDirection: "column", alignItems: "center", gap: 16 }}>
                {draft.logo ? (
                  <div style={{ position: "relative" }}>
                    <img src={draft.logo} alt="لوگو" style={{ width: 120, height: 120, borderRadius: 16, objectFit: "cover", border: "2px solid rgba(201,168,76,.3)" }} />
                    <button onClick={() => updStr("logo", "")} style={{ position: "absolute", top: -8, right: -8, width: 28, height: 28, background: "linear-gradient(135deg,#dc2626,#b91c1c)", border: "none", borderRadius: "50%", color: "#fff", fontSize: 14, cursor: "pointer", display: "flex", alignItems: "center", justifyContent: "center" }}>×</button>
                  </div>
                ) : (
                  <div style={{ width: 120, height: 120, background: "rgba(255,255,255,.05)", border: "2px dashed rgba(201,168,76,.3)", borderRadius: 16, display: "flex", flexDirection: "column", alignItems: "center", justifyContent: "center", color: "#5a7a9a", fontSize: 12, gap: 8 }}><span style={{ fontSize: 32 }}>📷</span>بدون لوگو</div>
                )}
                <label style={{ background: "linear-gradient(135deg,#2563eb,#1d4ed8)", color: "#fff", padding: "10px 24px", borderRadius: 10, cursor: "pointer", fontSize: 13, fontWeight: 700, display: "flex", alignItems: "center", gap: 8 }}>📤 آپلود لوگو<input type="file" accept="image/*" onChange={handleLogoUpload} style={{ display: "none" }} /></label>
                <span style={{ color: "#5a7a9a", fontSize: 11 }}>حداکثر ۵۰۰ کیلوبایت</span>
              </div>
            </div>
            <div style={{ background: "rgba(10,22,40,.7)", border: "1px solid rgba(201,168,76,.2)", borderRadius: 16, padding: 24 }}>
              <h3 style={{ color: "#f0d98a", fontSize: 15, fontWeight: 700, marginBottom: 20 }}>🏦 اطلاعات شعبه</h3>
              <div style={{ display: "flex", flexDirection: "column", gap: 16 }}>
                {renderTextField("نام بانک", "bankName", "بانک ملی ایران")}
                <div style={{ display: "grid", gridTemplateColumns: "2fr 1fr", gap: 12 }}>
                  {renderTextField("نام شعبه", "branchName", "شعبه مرکزی")}
                  {renderTextField("کد شعبه", "branchCode", "1234", "ltr")}
                </div>
                {renderTextField("نام متصدی / کاربر", "operatorName", "نام کاربر سیستم")}
              </div>
            </div>
          </div>
        </div>
      )}

      {/* ═══ FUND SECTION ═══ */}
      {activeSection === "fund" && (
        <div style={{ animation: "fadeIn .3s ease", maxWidth: 900 }}>
          <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 24 }}>
            <div style={{ background: "rgba(10,22,40,.7)", border: "1px solid rgba(201,168,76,.2)", borderRadius: 16, padding: 24 }}>
              <h3 style={{ color: "#f0d98a", fontSize: 15, fontWeight: 700, marginBottom: 6 }}>💵 اسکناس‌های سفارشی</h3>
              <p style={{ color: "#5a7a9a", fontSize: 11, marginBottom: 16 }}>مبالغ جدید اسکناس به جدول صندوق اضافه کنید</p>
              {draft.customNotes.length > 0 && <div style={{ display: "flex", flexDirection: "column", gap: 8, marginBottom: 16 }}>{draft.customNotes.map((n, i) => (<div key={i} style={{ display: "flex", alignItems: "center", justifyContent: "space-between", background: "rgba(201,168,76,.08)", border: "1px solid rgba(201,168,76,.15)", borderRadius: 8, padding: "8px 14px" }}><div><span style={{ color: "#e8d5a3", fontWeight: 700, fontSize: 13 }}>{n.name}</span><span style={{ color: "#5a7a9a", fontSize: 11, marginRight: 8 }}>({fmtR(n.value)} ریال)</span></div><button onClick={() => removeNote(i)} style={{ background: "rgba(220,38,38,.2)", border: "none", color: "#f87171", borderRadius: 6, padding: "4px 10px", cursor: "pointer", fontSize: 12, fontWeight: 700, fontFamily: "'Vazirmatn',Tahoma,sans-serif" }}>حذف</button></div>))}</div>}
              <div style={{ background: "rgba(255,255,255,.04)", border: "1px solid rgba(255,255,255,.08)", borderRadius: 10, padding: 14 }}>
                <div style={{ color: "#86efac", fontSize: 12, fontWeight: 700, marginBottom: 10 }}>➕ اضافه کردن مبلغ جدید</div>
                <div style={{ display: "flex", flexDirection: "column", gap: 10 }}>
                  <input type="text" value={newNoteName} onChange={e => setNewNoteName(e.target.value)} placeholder="عنوان (مثال: 500,000 ریالی)" style={{ background: "rgba(255,255,255,.07)", border: "1px solid rgba(201,168,76,.25)", borderRadius: 8, color: "#e8d5a3", padding: "10px 14px", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 13 }} />
                  <div style={{ display: "flex", gap: 8 }}>
                    <input type="number" value={newNoteValue} onChange={e => setNewNoteValue(e.target.value)} placeholder="ارزش ریالی" dir="ltr" style={{ flex: 1, background: "rgba(255,255,255,.07)", border: "1px solid rgba(201,168,76,.25)", borderRadius: 8, color: "#e8d5a3", padding: "10px 14px", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 13, textAlign: "center" }} />
                    <button onClick={addNote} style={{ background: "linear-gradient(135deg,#059669,#047857)", color: "#fff", border: "none", borderRadius: 8, padding: "10px 20px", cursor: "pointer", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 13, fontWeight: 700, whiteSpace: "nowrap" }}>✔ افزودن</button>
                  </div>
                </div>
              </div>
            </div>
            <div style={{ background: "rgba(10,22,40,.7)", border: "1px solid rgba(201,168,76,.2)", borderRadius: 16, padding: 24 }}>
              <h3 style={{ color: "#f0d98a", fontSize: 15, fontWeight: 700, marginBottom: 6 }}>🏷️ ایران چک‌های سفارشی</h3>
              <p style={{ color: "#5a7a9a", fontSize: 11, marginBottom: 16 }}>مبالغ جدید ایران چک به جدول صندوق اضافه کنید</p>
              {draft.customIranChecks.length > 0 && <div style={{ display: "flex", flexDirection: "column", gap: 8, marginBottom: 16 }}>{draft.customIranChecks.map((n, i) => (<div key={i} style={{ display: "flex", alignItems: "center", justifyContent: "space-between", background: "rgba(120,60,200,.08)", border: "1px solid rgba(167,139,250,.2)", borderRadius: 8, padding: "8px 14px" }}><div><span style={{ color: "#c084fc", fontWeight: 700, fontSize: 13 }}>{n.name}</span><span style={{ color: "#5a7a9a", fontSize: 11, marginRight: 8 }}>({fmtR(n.value)} ریال)</span></div><button onClick={() => removeIran(i)} style={{ background: "rgba(220,38,38,.2)", border: "none", color: "#f87171", borderRadius: 6, padding: "4px 10px", cursor: "pointer", fontSize: 12, fontWeight: 700, fontFamily: "'Vazirmatn',Tahoma,sans-serif" }}>حذف</button></div>))}</div>}
              <div style={{ background: "rgba(255,255,255,.04)", border: "1px solid rgba(255,255,255,.08)", borderRadius: 10, padding: 14 }}>
                <div style={{ color: "#c084fc", fontSize: 12, fontWeight: 700, marginBottom: 10 }}>➕ اضافه کردن ایران چک جدید</div>
                <div style={{ display: "flex", flexDirection: "column", gap: 10 }}>
                  <input type="text" value={newIranName} onChange={e => setNewIranName(e.target.value)} placeholder="عنوان (مثال: 20,000,000 ریالی)" style={{ background: "rgba(255,255,255,.07)", border: "1px solid rgba(167,139,250,.25)", borderRadius: 8, color: "#e8d5a3", padding: "10px 14px", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 13 }} />
                  <div style={{ display: "flex", gap: 8 }}>
                    <input type="number" value={newIranValue} onChange={e => setNewIranValue(e.target.value)} placeholder="ارزش ریالی" dir="ltr" style={{ flex: 1, background: "rgba(255,255,255,.07)", border: "1px solid rgba(167,139,250,.25)", borderRadius: 8, color: "#e8d5a3", padding: "10px 14px", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 13, textAlign: "center" }} />
                    <button onClick={addIran} style={{ background: "linear-gradient(135deg,#7c3aed,#6d28d9)", color: "#fff", border: "none", borderRadius: 8, padding: "10px 20px", cursor: "pointer", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 13, fontWeight: 700, whiteSpace: "nowrap" }}>✔ افزودن</button>
                  </div>
                </div>
              </div>
            </div>
          </div>
        </div>
      )}

      {/* ═══ FEES SECTION ═══ */}
      {activeSection === "fees" && (
        <div style={{ animation: "fadeIn .3s ease", maxWidth: 900 }}>
          <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 24 }}>
            <div style={{ background: "rgba(10,22,40,.7)", border: "1px solid rgba(201,168,76,.2)", borderRadius: 16, padding: 24 }}>
              <h3 style={{ color: "#f0d98a", fontSize: 15, fontWeight: 700, marginBottom: 6 }}>📄 هزینه تمبر دسته چک</h3>
              <p style={{ color: "#5a7a9a", fontSize: 11, marginBottom: 20 }}>هزینه تمبر هر برگ بر حسب نوع (ریال)</p>
              <div style={{ display: "flex", flexDirection: "column", gap: 12 }}>
                {([{ key: "stampFeeTazmin" as const, label: "تمبر چک تضمینی (هر برگ)" }, { key: "stampFeeBeinBank" as const, label: "تمبر چک بین بانکی (هر برگ)" }, { key: "stampFee10" as const, label: "تمبر دسته چک ۱۰ برگی (هر برگ)" }, { key: "stampFee25" as const, label: "تمبر دسته چک ۲۵ برگی (هر برگ)" }, { key: "stampFee50" as const, label: "تمبر دسته چک ۵۰ برگی (هر برگ)" }, { key: "stampFee100" as const, label: "تمبر دسته چک ۱۰۰ برگی (هر برگ)" }]).map(item => (
                  <div key={item.key} style={{ display: "flex", alignItems: "center", gap: 8 }}>
                    <span style={{ color: "#9bb5d4", fontSize: 12, fontWeight: 600, minWidth: 200 }}>{item.label}</span>
                    <input type="number" value={draft[item.key]} onChange={e => { setDraft(p => ({ ...p, [item.key]: e.target.value })); setSaved(false); }} placeholder="مبلغ" dir="ltr" style={{ flex: 1, background: "rgba(255,255,255,.07)", border: "1px solid rgba(201,168,76,.25)", borderRadius: 8, color: "#e8d5a3", padding: "10px 14px", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 13, textAlign: "center" }} />
                    <span style={{ color: "#5a7a9a", fontSize: 11, minWidth: 30 }}>ریال</span>
                  </div>
                ))}
              </div>
            </div>
            <div style={{ display: "flex", flexDirection: "column", gap: 24 }}>
              <div style={{ background: "rgba(10,22,40,.7)", border: "1px solid rgba(96,165,250,.2)", borderRadius: 16, padding: 24 }}>
                <h3 style={{ color: "#60a5fa", fontSize: 15, fontWeight: 700, marginBottom: 6 }}>📋 هزینه صدور دسته چک</h3>
                <p style={{ color: "#5a7a9a", fontSize: 11, marginBottom: 16 }}>هزینه صدور هر نوع دسته چک (ریال)</p>
                <div style={{ display: "flex", flexDirection: "column", gap: 12 }}>
                  {([{ key: "chequeIssueFee10" as const, label: "دسته چک ۱۰ برگی" }, { key: "chequeIssueFee25" as const, label: "دسته چک ۲۵ برگی" }, { key: "chequeIssueFee50" as const, label: "دسته چک ۵۰ برگی" }, { key: "chequeIssueFee100" as const, label: "دسته چک ۱۰۰ برگی" }]).map(item => (
                    <div key={item.key} style={{ display: "flex", alignItems: "center", gap: 8 }}>
                      <span style={{ color: "#9bb5d4", fontSize: 12, fontWeight: 600, minWidth: 120 }}>{item.label}</span>
                      <input type="number" value={draft[item.key]} onChange={e => { setDraft(p => ({ ...p, [item.key]: e.target.value })); setSaved(false); }} placeholder="مبلغ" dir="ltr" style={{ flex: 1, background: "rgba(255,255,255,.07)", border: "1px solid rgba(96,165,250,.25)", borderRadius: 8, color: "#e8d5a3", padding: "10px 14px", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 13, textAlign: "center" }} />
                      <span style={{ color: "#5a7a9a", fontSize: 11, minWidth: 30 }}>ریال</span>
                    </div>
                  ))}
                </div>
              </div>
              <div style={{ background: "rgba(10,22,40,.7)", border: "1px solid rgba(167,139,250,.2)", borderRadius: 16, padding: 24 }}>
                <h3 style={{ color: "#a78bfa", fontSize: 15, fontWeight: 700, marginBottom: 6 }}>📜 کارمزد فروش سفته</h3>
                <p style={{ color: "#5a7a9a", fontSize: 11, marginBottom: 16 }}>کارمزد فروش هر برگ سفته (ریال)</p>
                <div style={{ display: "flex", alignItems: "center", gap: 8 }}>
                  <input type="number" value={draft.safteCommission} onChange={e => { setDraft(p => ({ ...p, safteCommission: e.target.value })); setSaved(false); }} placeholder="مثال: 10000" dir="ltr" style={{ flex: 1, background: "rgba(255,255,255,.07)", border: "1px solid rgba(167,139,250,.25)", borderRadius: 10, color: "#e8d5a3", padding: "12px 16px", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 14, textAlign: "center" }} />
                  <span style={{ color: "#5a7a9a", fontSize: 12 }}>ریال</span>
                </div>
              </div>
            </div>
          </div>
        </div>
      )}

      {/* ═══ SIBAEI & SAYMA SECTION ═══ */}
      {activeSection === "sibaei" && (() => {
        const sibaeiData: { codeSarfasl: string; codeSibaei: string; nameSarfasl: string }[] = load(SIBAEI_KEY, []);
        const saymaData: { codeSarfasl: string; codeSayma: string; nameSarfasl: string }[] = load("bank_sayma_v1", []);
        return (
        <div style={{ animation: "fadeIn .3s ease", maxWidth: 900 }}>

          {/* بخش سیبایی */}
          <div style={{ marginBottom: 32 }}>
            <div style={{ display: "flex", alignItems: "center", gap: 10, marginBottom: 16 }}><span style={{ fontSize: 22 }}>🔗</span><h3 style={{ color: "#f0d98a", fontSize: 18, fontWeight: 800 }}>کدهای سیبایی</h3></div>
            <div style={{ display: "flex", gap: 12, marginBottom: 20, alignItems: "center", flexWrap: "wrap" }}>
              <label style={{ background: "linear-gradient(135deg,#059669,#047857)", color: "#fff", padding: "12px 28px", borderRadius: 10, cursor: "pointer", fontSize: 14, fontWeight: 700, display: "flex", alignItems: "center", gap: 8, fontFamily: "'Vazirmatn',Tahoma,sans-serif", boxShadow: "0 4px 14px rgba(5,150,105,.3)" }}>📂 بارگذاری فایل اکسل کدهای سیبایی<input type="file" accept=".xlsx,.xls,.csv" onChange={(e) => { const file = e.target.files?.[0]; if (!file) return; const reader = new FileReader(); reader.onload = (ev) => { try { const data = new Uint8Array(ev.target?.result as ArrayBuffer); const wb = XLSX.read(data, { type: "array" }); const ws = wb.Sheets[wb.SheetNames[0]]; const raw: string[][] = XLSX.utils.sheet_to_json(ws, { header: 1, defval: "" }); const items = raw.slice(1).map((row) => ({ codeSarfasl: String(row[0] ?? "").trim(), nameSarfasl: String(row[1] ?? "").trim(), codeSibaei: String(row[2] ?? "").trim() })).filter((r) => r.codeSarfasl || r.codeSibaei || r.nameSarfasl); save(SIBAEI_KEY, items); alert(`✅ ${items.length} کد سیبایی بارگذاری شد`); } catch { alert("خطا در خواندن فایل"); } }; reader.readAsArrayBuffer(file); e.target.value = ""; }} style={{ display: "none" }} /></label>
              {sibaeiData.length > 0 && <span style={{ color: "#86efac", fontSize: 13, fontWeight: 700 }}>{sibaeiData.length} کد بارگذاری شده</span>}
              {sibaeiData.length > 0 && <button onClick={() => { save(SIBAEI_KEY, []); alert("کدهای سیبایی پاک شد"); }} className="action-btn btn-clear">🗑 پاک کردن</button>}
            </div>
            <div style={{ background: "rgba(10,22,40,.7)", border: "1px solid rgba(201,168,76,.2)", borderRadius: 16, overflow: "hidden" }}>
              <div style={{ background: "linear-gradient(90deg,rgba(201,168,76,.2),rgba(201,168,76,.05))", borderBottom: "1px solid rgba(201,168,76,.2)", padding: "14px 20px", display: "flex", justifyContent: "space-between", alignItems: "center" }}><span style={{ color: "#f0d98a", fontWeight: 800, fontSize: 15 }}>🔗 کدهای سیبایی بارگذاری‌شده</span><span style={{ color: "#5a7a9a", fontSize: 11 }}>{sibaeiData.length} ردیف</span></div>
              <div style={{ overflowX: "auto", maxHeight: 300, overflowY: "auto" }}>
                <table className="cash-table">
                  <thead style={{ position: "sticky", top: 0, zIndex: 2 }}><tr><th style={{ width: 50 }}>#</th><th style={{ minWidth: 130 }}>کد سرفصل</th><th style={{ minWidth: 130 }}>کد سیبایی</th><th style={{ minWidth: 180 }}>نام سرفصل</th></tr></thead>
                  <tbody>
                    {sibaeiData.length === 0 ? <tr><td colSpan={4} style={{ textAlign: "center", color: "#3a5a7a", padding: 32, fontSize: 13 }}>فایل کدهای سیبایی بارگذاری نشده</td></tr> : sibaeiData.slice(0, 50).map((r, i) => (
                      <tr key={i} className={i % 2 === 0 ? "r-note" : "r-ic"}>
                        <td style={{ color: "#5a7a9a" }}>{i + 1}</td><td style={{ color: "#93c5fd", direction: "ltr" }}>{r.codeSarfasl}</td><td style={{ color: "#c084fc", direction: "ltr" }}>{r.codeSibaei}</td><td style={{ color: "#e8d5a3", fontWeight: 600 }}>{r.nameSarfasl || "—"}</td>
                      </tr>
                    ))}
                    {sibaeiData.length > 50 && <tr><td colSpan={4} style={{ textAlign: "center", color: "#5a7a9a", padding: 10, fontSize: 11 }}>... و {sibaeiData.length - 50} ردیف دیگر</td></tr>}
                  </tbody>
                </table>
              </div>
            </div>
          </div>

          {/* خط جداکننده */}
          <div style={{ height: 1, background: "linear-gradient(90deg, transparent, rgba(201,168,76,.3), transparent)", margin: "24px 0" }} />

          {/* بخش سایما */}
          <div style={{ marginBottom: 20 }}>
            <div style={{ display: "flex", alignItems: "center", gap: 10, marginBottom: 16 }}><span style={{ fontSize: 22 }}>🔗</span><h3 style={{ color: "#60a5fa", fontSize: 18, fontWeight: 800 }}>قالب‌های سایما</h3></div>
            <div style={{ display: "flex", gap: 12, marginBottom: 20, alignItems: "center", flexWrap: "wrap" }}>
              <label style={{ background: "linear-gradient(135deg,#2563eb,#1d4ed8)", color: "#fff", padding: "12px 28px", borderRadius: 10, cursor: "pointer", fontSize: 14, fontWeight: 700, display: "flex", alignItems: "center", gap: 8, fontFamily: "'Vazirmatn',Tahoma,sans-serif", boxShadow: "0 4px 14px rgba(37,99,235,.3)" }}>📂 بارگذاری فایل اکسل قالب‌های سایما<input type="file" accept=".xlsx,.xls,.csv" onChange={(e) => { const file = e.target.files?.[0]; if (!file) return; const reader = new FileReader(); reader.onload = (ev) => { try { const data = new Uint8Array(ev.target?.result as ArrayBuffer); const wb = XLSX.read(data, { type: "array" }); const ws = wb.Sheets[wb.SheetNames[0]]; const raw: string[][] = XLSX.utils.sheet_to_json(ws, { header: 1, defval: "" }); const ns2 = (v: string) => String(v).toLowerCase().replace(/\s+/g, " ").trim(); const headers = (raw[0] || []).map((h) => ns2(String(h ?? ""))); const findIdx = (...names: string[]) => headers.findIndex((h) => names.some((n) => h === ns2(n) || h.includes(ns2(n)))); const idxG = findIdx("قالب"); const idxS = findIdx("شرح قالب", "شرح"); const idxC = findIdx("کد قالب", "کد"); const rows = raw.slice(1); const items = rows.map((row) => ({ codeSarfasl: String(row[idxG >= 0 ? idxG : 0] ?? "").trim(), nameSarfasl: String(row[idxS >= 0 ? idxS : 1] ?? "").trim(), codeSayma: String(row[idxC >= 0 ? idxC : 2] ?? "").trim() })).filter((r) => r.codeSarfasl || r.codeSayma || r.nameSarfasl); save("bank_sayma_v1", items); alert(`✅ ${items.length} قالب سایما بارگذاری شد`); } catch { alert("خطا در خواندن فایل"); } }; reader.readAsArrayBuffer(file); e.target.value = ""; }} style={{ display: "none" }} /></label>
              {saymaData.length > 0 && <span style={{ color: "#60a5fa", fontSize: 13, fontWeight: 700 }}>{saymaData.length} قالب بارگذاری شده</span>}
              {saymaData.length > 0 && <button onClick={() => { save("bank_sayma_v1", []); alert("قالب‌های سایما پاک شد"); }} className="action-btn btn-clear">🗑 پاک کردن</button>}
            </div>
            <div style={{ background: "rgba(10,22,40,.7)", border: "1px solid rgba(37,99,235,.2)", borderRadius: 16, overflow: "hidden" }}>
              <div style={{ background: "linear-gradient(90deg,rgba(37,99,235,.2),rgba(37,99,235,.05))", borderBottom: "1px solid rgba(37,99,235,.2)", padding: "14px 20px", display: "flex", justifyContent: "space-between", alignItems: "center" }}><span style={{ color: "#60a5fa", fontWeight: 800, fontSize: 15 }}>🔗 قالب‌های سایما بارگذاری‌شده</span><span style={{ color: "#5a7a9a", fontSize: 11 }}>{saymaData.length} ردیف</span></div>
              <div style={{ overflowX: "auto", maxHeight: 300, overflowY: "auto" }}>
                <table className="cash-table">
                  <thead style={{ position: "sticky", top: 0, zIndex: 2 }}><tr><th style={{ width: 50 }}>#</th><th style={{ minWidth: 130 }}>قالب</th><th style={{ minWidth: 220 }}>شرح قالب</th><th style={{ minWidth: 130 }}>کد قالب</th></tr></thead>
                  <tbody>
                    {saymaData.length === 0 ? <tr><td colSpan={4} style={{ textAlign: "center", color: "#3a5a7a", padding: 32, fontSize: 13 }}>فایل قالب‌های سایما بارگذاری نشده</td></tr> : saymaData.slice(0, 50).map((r, i) => (
                      <tr key={i} className={i % 2 === 0 ? "r-note" : "r-ic"}>
                        <td style={{ color: "#5a7a9a" }}>{i + 1}</td><td style={{ color: "#93c5fd", direction: "ltr" }}>{r.codeSarfasl}</td><td style={{ color: "#e8d5a3", fontWeight: 600 }}>{r.nameSarfasl || "—"}</td><td style={{ color: "#60a5fa", direction: "ltr" }}>{r.codeSayma}</td>
                      </tr>
                    ))}
                    {saymaData.length > 50 && <tr><td colSpan={4} style={{ textAlign: "center", color: "#5a7a9a", padding: 10, fontSize: 11 }}>... و {saymaData.length - 50} ردیف دیگر</td></tr>}
                  </tbody>
                </table>
              </div>
            </div>
          </div>

          <div style={{ marginTop: 16, padding: 14, background: "rgba(96,165,250,.08)", border: "1px solid rgba(96,165,250,.15)", borderRadius: 10 }}>
            <div style={{ color: "#60a5fa", fontSize: 12, fontWeight: 700, marginBottom: 6 }}>💡 راهنما</div>
            <ul style={{ color: "#9bb5d4", fontSize: 12, lineHeight: 2, paddingRight: 20, margin: 0 }}>
              <li>فایل اکسل سیبایی باید شامل ستون‌های <b>کد سرفصل</b>، <b>نام سرفصل</b> و <b>کد سیبایی</b> باشد</li>
              <li>فایل اکسل سایما باید شامل ستون‌های <b>قالب</b>، <b>شرح قالب</b> و <b>کد قالب</b> باشد</li>
              <li>این کدها <b>مبنای اصلی</b> برنامه هستند و در <b>حسابداری</b>، <b>گزارش 250</b> و <b>صدور سند</b> استفاده می‌شوند</li>
              <li>بعد از بارگذاری، کدها در حافظه محلی ذخیره می‌شوند و نیازی به بارگذاری مجدد نیست</li>
            </ul>
          </div>
        </div>
        );
      })()}

      {/* ═══ BACKUP SECTION ═══ */}
      {activeSection === "backup" && (
        <div style={{ animation: "fadeIn .3s ease", maxWidth: 980 }}>
          <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 24 }}>
            <div style={{ background: "rgba(10,22,40,.7)", border: "1px solid rgba(5,150,105,.25)", borderRadius: 16, padding: 24 }}>
              <h3 style={{ color: "#34d399", fontSize: 15, fontWeight: 700, marginBottom: 8 }}>💾 دانلود فایل پشتیبان</h3>
              <p style={{ color: "#5a7a9a", fontSize: 12, lineHeight: 1.8, marginBottom: 16 }}>یک فایل JSON شامل تمام اطلاعات برنامه دانلود می‌شود و می‌توانید آن را هرجا خواستید نگه دارید.</p>
              <button onClick={async () => { const ok = await exportBackupFile(); if (ok) alert("✅ فایل پشتیبان دانلود شد!"); else alert("❌ دانلود فایل پشتیبان انجام نشد."); }} style={{ background: "linear-gradient(135deg,#059669,#047857)", color: "#fff", border: "none", borderRadius: 10, padding: "14px 28px", cursor: "pointer", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 14, fontWeight: 700, display: "flex", alignItems: "center", gap: 8, width: "100%", justifyContent: "center", boxShadow: "0 4px 14px rgba(5,150,105,.3)" }}>📥 دانلود فایل پشتیبان</button>
              <div style={{ color: "#5a7a9a", fontSize: 10, marginTop: 10, lineHeight: 1.6 }}>💡 فایل با نامی مثل <b style={{ color: "#86efac" }}>bank-backup-YYYY-MM-DD...</b> ذخیره می‌شود.</div>
            </div>
            <div style={{ background: "rgba(10,22,40,.7)", border: "1px solid rgba(96,165,250,.25)", borderRadius: 16, padding: 24 }}>
              <h3 style={{ color: "#60a5fa", fontSize: 15, fontWeight: 700, marginBottom: 8 }}>📤 بازیابی از فایل پشتیبان</h3>
              <p style={{ color: "#5a7a9a", fontSize: 12, lineHeight: 1.8, marginBottom: 16 }}>فایل JSON پشتیبان قبلی را انتخاب کنید تا همه اطلاعات فعلی با آن جایگزین شود.</p>
              <label style={{ background: "linear-gradient(135deg,#2563eb,#1d4ed8)", color: "#fff", borderRadius: 10, padding: "14px 28px", cursor: "pointer", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 14, fontWeight: 700, display: "flex", alignItems: "center", gap: 8, width: "100%", justifyContent: "center", boxShadow: "0 4px 14px rgba(37,99,235,.3)" }}>
                📂 انتخاب فایل پشتیبان
                <input type="file" accept=".json,application/json" style={{ display: "none" }} onChange={async (e) => {
                  const file = e.target.files?.[0];
                  e.currentTarget.value = "";
                  if (!file) return;
                  if (!confirm("⚠️ تمام اطلاعات فعلی جایگزین می‌شود. ادامه؟")) return;
                  const ok = await importFromBackupFile(file);
                  if (ok) {
                    alert("✅ بازیابی از فایل پشتیبان با موفقیت انجام شد!");
                    window.location.reload();
                  } else {
                    alert("❌ بازیابی از فایل انجام نشد.");
                  }
                }} />
              </label>
              <div style={{ color: "#5a7a9a", fontSize: 10, marginTop: 10, lineHeight: 1.6 }}>💡 فایل پشتیبان باید همان فایل JSON دانلودشده از سامانه باشد.</div>
            </div>
            <div style={{ background: "rgba(10,22,40,.7)", border: "1px solid rgba(5,150,105,.18)", borderRadius: 16, padding: 24 }}>
              <h3 style={{ color: "#86efac", fontSize: 15, fontWeight: 700, marginBottom: 8 }}>🗂 ذخیره در پوشه</h3>
              <p style={{ color: "#5a7a9a", fontSize: 12, lineHeight: 1.8, marginBottom: 16 }}>اگر ترجیح می‌دهید فایل پشتیبان مستقیم داخل یک پوشه مشخص ذخیره شود، از این گزینه استفاده کنید.</p>
              <button onClick={async () => { const ok = await exportToFolder(); if (ok) alert("✅ اطلاعات با موفقیت در پوشه ذخیره شد!"); else alert("❌ ذخیره در پوشه انجام نشد."); }} style={{ background: "rgba(5,150,105,.14)", color: "#86efac", border: "1px solid rgba(5,150,105,.3)", borderRadius: 10, padding: "14px 28px", cursor: "pointer", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 14, fontWeight: 700, display: "flex", alignItems: "center", gap: 8, width: "100%", justifyContent: "center" }}>📂 انتخاب پوشه و ذخیره</button>
              <div style={{ color: "#5a7a9a", fontSize: 10, marginTop: 10, lineHeight: 1.6 }}>💡 فایل <b style={{ color: "#86efac" }}>bank_data.json</b> داخل پوشه انتخابی ایجاد می‌شود.</div>
            </div>
            <div style={{ background: "rgba(10,22,40,.7)", border: "1px solid rgba(96,165,250,.18)", borderRadius: 16, padding: 24 }}>
              <h3 style={{ color: "#93c5fd", fontSize: 15, fontWeight: 700, marginBottom: 8 }}>📁 بازیابی از پوشه</h3>
              <p style={{ color: "#5a7a9a", fontSize: 12, lineHeight: 1.8, marginBottom: 16 }}>اگر قبلاً بکاپ را داخل پوشه ذخیره کرده‌اید، از این گزینه برای بازیابی مستقیم استفاده کنید.</p>
              <button onClick={async () => { if (!confirm("⚠️ تمام اطلاعات فعلی جایگزین می‌شود. ادامه؟")) return; const ok = await importFromFolder(); if (ok) { alert("✅ بازیابی از پوشه انجام شد!"); window.location.reload(); } else { alert("❌ بازیابی از پوشه انجام نشد."); } }} style={{ background: "rgba(37,99,235,.14)", color: "#93c5fd", border: "1px solid rgba(37,99,235,.3)", borderRadius: 10, padding: "14px 28px", cursor: "pointer", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 14, fontWeight: 700, display: "flex", alignItems: "center", gap: 8, width: "100%", justifyContent: "center" }}>📂 انتخاب پوشه و بازیابی</button>
              <div style={{ color: "#5a7a9a", fontSize: 10, marginTop: 10, lineHeight: 1.6 }}>💡 همان پوشه‌ای را انتخاب کنید که فایل <b style={{ color: "#93c5fd" }}>bank_data.json</b> در آن قرار دارد.</div>
            </div>
          </div>

          <div style={{ marginTop: 16, padding: 14, background: "rgba(201,168,76,.08)", border: "1px solid rgba(201,168,76,.18)", borderRadius: 10 }}>
            <div style={{ color: "#f0d98a", fontSize: 12, fontWeight: 700, marginBottom: 6 }}>ℹ️ چه چیزهایی داخل پشتیبان ذخیره می‌شود؟</div>
            <ul style={{ color: "#9bb5d4", fontSize: 12, lineHeight: 2, paddingRight: 20, margin: 0 }}>
              <li>تنظیمات سامانه، صندوق، چک، سفته، اوراق، کارت‌ها و حسابداری</li>
              <li>اطلاعات شعب، مشتریان، علاقه‌مندی‌ها و کدهای سیبایی/سایما</li>
              <li>همه داده‌های ذخیره‌شده با کلیدهای <b>bank_*</b> در حافظه برنامه</li>
              <li>در زمان بازیابی، اطلاعات فعلی با محتوای فایل/پوشه انتخابی جایگزین می‌شود</li>
            </ul>
          </div>
        </div>
      )}

      {/* ═══ PRINT SECTION ═══ */}
      {activeSection === "print" && (
        <div style={{ animation: "fadeIn .3s ease", maxWidth: 600 }}>
          <div style={{ background: "rgba(10,22,40,.7)", border: "1px solid rgba(201,168,76,.2)", borderRadius: 16, padding: 24 }}>
            <h3 style={{ color: "#f0d98a", fontSize: 15, fontWeight: 700, marginBottom: 20 }}>🖨️ تنظیمات چاپ</h3>
            <div style={{ display: "flex", flexDirection: "column", gap: 16 }}>
              {renderTextField("متن سربرگ رسید", "printHeader", "با تشکر از اعتماد شما")}
              {renderTextField("متن پاورقی رسید", "printFooter", "این رسید در دو نسخه صادر گردیده است")}
            </div>
          </div>
        </div>
      )}

      {/* ═══ DANGER SECTION ═══ */}
      {activeSection === "danger" && (
        <div style={{ animation: "fadeIn .3s ease", maxWidth: 500 }}>
          <div style={{ background: "rgba(220,38,38,.08)", border: "1px solid rgba(220,38,38,.25)", borderRadius: 16, padding: 24 }}>
            <h3 style={{ color: "#f87171", fontSize: 15, fontWeight: 700, marginBottom: 16 }}>⚠️ منطقه خطرناک</h3>
            <p style={{ color: "#9bb5d4", fontSize: 12, lineHeight: 1.8, marginBottom: 16 }}>با پاک کردن داده‌ها، تمام اطلاعات ذخیره شده حذف خواهد شد.</p>
            <button onClick={() => setShowClearConfirm(true)} style={{ background: "rgba(220,38,38,.15)", border: "1px solid rgba(220,38,38,.3)", color: "#f87171", padding: "12px 20px", borderRadius: 10, cursor: "pointer", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 13, fontWeight: 700, display: "flex", alignItems: "center", justifyContent: "center", gap: 8, width: "100%" }}>🗑️ پاک کردن تمام اطلاعات</button>
          </div>
        </div>
      )}

      <div style={{ marginTop: 32, display: "flex", alignItems: "center", gap: 16 }}>
        <button onClick={handleSave} className="action-btn btn-enter" style={{ padding: "14px 40px", fontSize: 15 }}>✔ ذخیره تنظیمات</button>
        {saved && <span style={{ color: "#34d399", fontSize: 14, fontWeight: 700, animation: "fadeIn .3s ease" }}>✓ تنظیمات با موفقیت ذخیره شد</span>}
      </div>
    </div>
  );
}

// ══════════════════════════════════════════════════════════════════════════════
// NUMBER TO PERSIAN WORDS — تبدیل عدد به حروف فارسی
// ══════════════════════════════════════════════════════════════════════════════
function numToWords(n: number): string {
  if (n === 0) return "صفر";
  if (n < 0) return "منفی " + numToWords(-n);

  const yekan = ["", "یک", "دو", "سه", "چهار", "پنج", "شش", "هفت", "هشت", "نه"];
  const dahgan = ["", "", "بیست", "سی", "چهل", "پنجاه", "شصت", "هفتاد", "هشتاد", "نود"];
  const dahyek = ["ده", "یازده", "دوازده", "سیزده", "چهارده", "پانزده", "شانزده", "هفده", "هجده", "نوزده"];
  const sadgan = ["", "یکصد", "دویست", "سیصد", "چهارصد", "پانصد", "ششصد", "هفتصد", "هشتصد", "نهصد"];
  const scale = ["", "هزار", "میلیون", "میلیارد", "تریلیون"];

  const threeDigits = (num: number): string => {
    if (num === 0) return "";
    const s = sadgan[Math.floor(num / 100)];
    const rem = num % 100;
    let result = s;
    if (rem >= 10 && rem <= 19) {
      result += (result ? " و " : "") + dahyek[rem - 10];
    } else {
      const d = dahgan[Math.floor(rem / 10)];
      const y = yekan[rem % 10];
      if (d) result += (result ? " و " : "") + d;
      if (y) result += (result ? " و " : "") + y;
    }
    return result;
  };

  const parts: string[] = [];
  let remaining = Math.floor(n);
  let idx = 0;

  while (remaining > 0) {
    const chunk = remaining % 1000;
    if (chunk > 0) {
      const words = threeDigits(chunk);
      parts.unshift(scale[idx] ? words + " " + scale[idx] : words);
    }
    remaining = Math.floor(remaining / 1000);
    idx++;
  }

  return parts.join(" و ");
}

// ══════════════════════════════════════════════════════════════════════════════
// ACCOUNTING PAGE — حسابداری
// ══════════════════════════════════════════════════════════════════════════════
const ACC250_KEY = "bank_acc250_v1";
const ACC_CHEQUE_KEY = "bank_acc_cheque_v1";
const ACC_CHEQUE_IMG_KEY = "bank_acc_cheque_img_v1";
const SIBAEI_KEY = "bank_sibaei_v1";
const CUSTOMERS_KEY = "bank_customers_v1";

interface Acc250Row { nameSarfasl: string; codeSarfasl: string; codeSibaei: string; mablagh: string; }
interface ReturnedChequeParsed { id: number; name: string; customer: { name: string; nationalId: string; accountNo: string; branch: string }; headers: string[]; rows: string[][]; date: string; }
interface ChequeImageParsed { id: number; image: string; customer: { name: string; nationalId: string; accountNo: string; branch: string }; headers: string[]; rows: string[][]; rawText: string; date: string; }

function AccountingPage({ onPrintSanad }: { onPrintSanad: (data: { row: Acc250Row; isPositive: boolean; absMablagh: number; type: "sarfasl" | "customer"; counterName: string; counterCode: string; counterSibaei: string; accountNo: string; accountName: string; desc: string; } | null) => void }) {
  const [activeTab, setActiveTab] = useState<"250" | "cheque" | "sibaei" | "sayma">("250");
  const SAYMA_KEY = "bank_sayma_v1";
  const [saymaList, setSaymaList] = useState<{ codeSarfasl: string; codeSayma: string; nameSarfasl: string }[]>(() => load(SAYMA_KEY, []));
  const [saymaNewCode, setSaymaNewCode] = useState("");
  const [saymaNewSayma, setSaymaNewSayma] = useState("");
  const [saymaNewName, setSaymaNewName] = useState("");
  const [saymaSearch, setSaymaSearch] = useState("");
  const [saymaSearchResult, setSaymaSearchResult] = useState("");
  const [acc250, setAcc250] = useState<Acc250Row[]>(() => load(ACC250_KEY, []));
  const [searchField250, setSearchField250] = useState<"all" | "nameSarfasl" | "codeSarfasl" | "codeSibaei" | "mablagh">("all");
  const [search250, setSearch250] = useState("");
  const [sibaeiList, setSibaeiList] = useState<{ codeSarfasl: string; codeSibaei: string; nameSarfasl: string }[]>(() => load(SIBAEI_KEY, []));
  const [newSibaeiCode, setNewSibaeiCode] = useState("");
  const [newSibaeiSibaei, setNewSibaeiSibaei] = useState("");
  const [newSibaeiName, setNewSibaeiName] = useState("");
  const [sibaeiSearch, setSibaeiSearch] = useState("");
  const [sibaeiSearchResult, setSibaeiSearchResult] = useState<string>("");
  const [importing, setImporting] = useState(false);
  const [auditMode, setAuditMode] = useState<"" | "dual" | "zero" | "nonzero">("");
  const [showAuditMenu, setShowAuditMenu] = useState(false);
  const [sanadRow, setSanadRow] = useState<Acc250Row | null>(null);
  const [sanadCustomMablagh, setSanadCustomMablagh] = useState("");
  const [sanadType, setSanadType] = useState<"sarfasl" | "customer">("sarfasl");
  const [sanadBedCode, setSanadBedCode] = useState("");
  const [sanadBesCode, setSanadBesCode] = useState("");
  const [sanadAccountNo, setSanadAccountNo] = useState("");
  const [sanadAccountName, setSanadAccountName] = useState("");
  const [sanadDesc, setSanadDesc] = useState("");
  const settingsRef: Settings = load(SETTINGS_KEY, defaultSettings);

  const normalizeSearch = (value: string) => String(value).toLowerCase().replace(/[۰-۹]/g, (d) => String("۰۱۲۳۴۵۶۷۸۹".indexOf(d))).replace(/[٠-٩]/g, (d) => String("٠١٢٣٤٥٦٧٨٩".indexOf(d))).replace(/[,_٬،\-\/()]/g, " ").replace(/\s+/g, " ").trim();

  const startsWithQuery = (value: string, query: string) => { const q = normalizeSearch(query); if (!q) return true; const normalized = normalizeSearch(value); if (normalized.startsWith(q)) return true; return normalized.split(" ").some((part) => part.startsWith(q)); };

  const filtered250 = acc250.filter((r) => { const q = search250.trim(); if (!q) return true; if (searchField250 === "all") return startsWithQuery(r.nameSarfasl, q) || startsWithQuery(r.codeSarfasl, q) || startsWithQuery(r.codeSibaei, q) || startsWithQuery(r.mablagh, q); return startsWithQuery(r[searchField250], q); });

  const smartFindSibaei = (value: string) => {
    const q = normalizeSearch(value); if (!q) return null;
    const ec = sibaeiList.find((r) => normalizeSearch(r.codeSarfasl) === q); if (ec) return { item: ec, by: "codeSarfasl" as const };
    const es = sibaeiList.find((r) => normalizeSearch(r.codeSibaei) === q); if (es) return { item: es, by: "codeSibaei" as const };
    const en = sibaeiList.find((r) => normalizeSearch(r.nameSarfasl) === q); if (en) return { item: en, by: "nameSarfasl" as const };
    const sc = sibaeiList.find((r) => startsWithQuery(r.codeSarfasl, q)); if (sc) return { item: sc, by: "codeSarfasl" as const };
    const ss = sibaeiList.find((r) => startsWithQuery(r.codeSibaei, q)); if (ss) return { item: ss, by: "codeSibaei" as const };
    const sn = sibaeiList.find((r) => startsWithQuery(r.nameSarfasl, q)); if (sn) return { item: sn, by: "nameSarfasl" as const };
    return null;
  };

  const getSibaeiEntryBySarfasl = (codeSarfasl: string) => { const q = normalizeSearch(codeSarfasl); if (!q) return null; return sibaeiList.find((r) => normalizeSearch(r.codeSarfasl) === q) || null; };

  const handle250Upload = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0]; if (!file) return; setImporting(true);
    const reader = new FileReader();
    reader.onload = (ev) => {
      try {
        const data = new Uint8Array(ev.target?.result as ArrayBuffer);
        const wb = XLSX.read(data, { type: "array" }); const ws = wb.Sheets[wb.SheetNames[0]];
        const raw: unknown[][] = XLSX.utils.sheet_to_json(ws, { header: 1, defval: "", range: 4 });
        const rows250: Acc250Row[] = raw.map((row) => { const codeSarfasl = String((row?.[7] ?? "")).trim(); const nameSarfasl = String((row?.[6] ?? "")).trim(); const mablagh = String((row?.[3] ?? "")).trim(); const matched = getSibaeiEntryBySarfasl(codeSarfasl); return { nameSarfasl, codeSarfasl, codeSibaei: matched?.codeSibaei || "", mablagh }; }).filter((r) => r.nameSarfasl || r.codeSarfasl || r.mablagh);
        setAcc250(rows250); save(ACC250_KEY, rows250);
      } catch (err) { alert("خطا در خواندن فایل 250."); console.error(err); }
      setImporting(false);
    };
    reader.readAsArrayBuffer(file); e.target.value = "";
  };

  const lookupByCode = (code: string): Acc250Row | null => {
    const c = code.trim(); if (!c) return null;
    const fromSibaei = sibaeiList.find((r) => normalizeSearch(r.codeSarfasl) === normalizeSearch(c));
    if (fromSibaei) return { nameSarfasl: fromSibaei.nameSarfasl, codeSarfasl: fromSibaei.codeSarfasl, codeSibaei: fromSibaei.codeSibaei, mablagh: "0" };
    const from250 = acc250.find(r => normalizeSearch(r.codeSarfasl) === normalizeSearch(c));
    if (from250) { const matched = getSibaeiEntryBySarfasl(from250.codeSarfasl); return { ...from250, codeSibaei: from250.codeSibaei || matched?.codeSibaei || "" }; }
    return null;
  };

  const rawMablagh = sanadRow ? (Number(sanadRow.mablagh) || 0) : 0;
  const isPositive = sanadCustomMablagh ? Number(sanadCustomMablagh) >= 0 : rawMablagh >= 0;
  const absMablagh = sanadCustomMablagh ? Math.abs(Number(sanadCustomMablagh) || 0) : Math.abs(rawMablagh);
  const handleSanadCodeChange = (code: string, side: "bed" | "bes") => { if (side === "bed") setSanadBedCode(code); else setSanadBesCode(code); };

  const tabBtn = (id: "250" | "cheque" | "sibaei" | "sayma", icon: string, label: string) => (
    <button onClick={() => setActiveTab(id)} style={{ background: activeTab === id ? "linear-gradient(135deg,rgba(201,168,76,.25),rgba(201,168,76,.1))" : "rgba(255,255,255,.05)", border: `1px solid ${activeTab === id ? "rgba(201,168,76,.5)" : "rgba(255,255,255,.1)"}`, color: activeTab === id ? "#f0d98a" : "#9bb5d4", borderRadius: 12, padding: "14px 24px", cursor: "pointer", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 14, fontWeight: 700, display: "flex", alignItems: "center", gap: 8, transition: "all .2s" }}>{icon} {label}</button>
  );

  return (
    <div className="page-section">
      {/* ═══ SANAD MODAL ═══ */}
      {sanadRow && (() => {
        const userSide = isPositive ? "bes" : "bed";
        const userCode = userSide === "bed" ? sanadBedCode : sanadBesCode;
        const userLookup = lookupByCode(userCode);
        const renderAutoSide = (color: string) => (<div style={{ display: "flex", flexDirection: "column", gap: 10, fontSize: 13 }}><div><span style={{ color: "#6a8aaa" }}>نام سرفصل: </span><b style={{ color: "#e8d5a3" }}>{sanadRow.nameSarfasl}</b></div><div><span style={{ color: "#6a8aaa" }}>کد سرفصل: </span><b style={{ color: "#93c5fd", direction: "ltr" }}>{sanadRow.codeSarfasl}</b></div><div><span style={{ color: "#6a8aaa" }}>کد سیبایی: </span><b style={{ color: "#c084fc", direction: "ltr" }}>{sanadRow.codeSibaei || "—"}</b></div><div><span style={{ color: "#6a8aaa" }}>مبلغ: </span><b style={{ color, direction: "ltr" }}>{fmtR(absMablagh)}</b></div></div>);
        const borderColor = userSide === "bed" ? "rgba(5,150,105,.3)" : "rgba(220,38,38,.3)";
        const renderUserSide = () => (<div style={{ display: "flex", flexDirection: "column", gap: 10 }}>
          <div style={{ display: "flex", gap: 6 }}>
            <button onClick={() => setSanadType("sarfasl")} style={{ flex: 1, padding: "7px 10px", borderRadius: 8, cursor: "pointer", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 11, fontWeight: 700, background: sanadType === "sarfasl" ? "linear-gradient(135deg,#2563eb,#1d4ed8)" : "rgba(255,255,255,.05)", color: sanadType === "sarfasl" ? "#fff" : "#9bb5d4", border: sanadType === "sarfasl" ? "none" : "1px solid rgba(255,255,255,.1)" }}>سرفصل بانکی</button>
            <button onClick={() => setSanadType("customer")} style={{ flex: 1, padding: "7px 10px", borderRadius: 8, cursor: "pointer", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 11, fontWeight: 700, background: sanadType === "customer" ? "linear-gradient(135deg,#c9a84c,#a07830)" : "rgba(255,255,255,.05)", color: sanadType === "customer" ? "#fff" : "#9bb5d4", border: sanadType === "customer" ? "none" : "1px solid rgba(255,255,255,.1)" }}>حساب مشتری</button>
          </div>
          {sanadType === "sarfasl" ? (<><div style={{ display: "flex", flexDirection: "column", gap: 4 }}><label style={{ color: "#9bb5d4", fontSize: 11 }}>کد سرفصل</label><input type="text" value={userCode} onChange={e => handleSanadCodeChange(e.target.value, userSide)} placeholder="کد سرفصل" dir="ltr" style={{ background: "rgba(255,255,255,.08)", border: `1px solid ${borderColor}`, borderRadius: 8, color: "#e8d5a3", padding: "10px 14px", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 13, textAlign: "center" }} /></div>{userLookup && <div style={{ background: "rgba(255,255,255,.05)", borderRadius: 8, padding: "8px 12px", fontSize: 12 }}><div><span style={{ color: "#6a8aaa" }}>نام: </span><b style={{ color: "#e8d5a3" }}>{userLookup.nameSarfasl}</b></div><div><span style={{ color: "#6a8aaa" }}>کد سیبایی: </span><b style={{ color: "#c084fc" }}>{userLookup.codeSibaei || "—"}</b></div></div>}</>) : (<><div style={{ display: "flex", flexDirection: "column", gap: 4 }}><label style={{ color: "#9bb5d4", fontSize: 11 }}>شماره حساب مشتری</label><input type="text" value={sanadAccountNo} onChange={e => setSanadAccountNo(e.target.value)} placeholder="شماره حساب" dir="ltr" style={{ background: "rgba(255,255,255,.08)", border: `1px solid ${borderColor}`, borderRadius: 8, color: "#e8d5a3", padding: "10px 14px", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 13, textAlign: "center" }} /></div><div style={{ display: "flex", flexDirection: "column", gap: 4 }}><label style={{ color: "#9bb5d4", fontSize: 11 }}>نام صاحب حساب</label><input type="text" value={sanadAccountName} onChange={e => setSanadAccountName(e.target.value)} placeholder="نام و نام خانوادگی" style={{ background: "rgba(255,255,255,.08)", border: `1px solid ${borderColor}`, borderRadius: 8, color: "#e8d5a3", padding: "10px 14px", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 13 }} /></div></>)}
          <div><span style={{ color: "#6a8aaa", fontSize: 12 }}>مبلغ: </span><b style={{ color: userSide === "bed" ? "#86efac" : "#f87171", fontSize: 14 }}>{fmtR(absMablagh)}</b></div>
        </div>);

        return (
          <div className="wiz-overlay" onClick={() => setSanadRow(null)}>
            <div className="wiz-modal" style={{ maxWidth: 720 }} onClick={e => e.stopPropagation()}>
              <div style={{ padding: "16px 24px", borderBottom: "1px solid rgba(201,168,76,.2)", display: "flex", justifyContent: "space-between", alignItems: "center" }}>
                <div style={{ display: "flex", alignItems: "center", gap: 12 }}>{settingsRef.logo ? <img src={settingsRef.logo} alt="لوگو" style={{ width: 36, height: 36, borderRadius: 8, objectFit: "cover" }} /> : <div style={{ width: 36, height: 36, background: "linear-gradient(135deg,#c9a84c,#a07830)", borderRadius: 8, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 18 }}>🏦</div>}<div><div style={{ color: "#f0d98a", fontWeight: 800, fontSize: 15 }}>صدور سند حسابداری</div><div style={{ color: "#5a7a9a", fontSize: 11 }}>{settingsRef.bankName} — {settingsRef.branchName}</div></div></div>
                <div style={{ color: "#9bb5d4", fontSize: 12, fontWeight: 600 }}>📅 {todayStr()}</div>
              </div>
              <div style={{ padding: "20px 24px", overflowY: "auto", maxHeight: "65vh" }}>
                {/* مبلغ سند — قابل ویرایش */}
                <div style={{ background: "rgba(201,168,76,.1)", border: "1px solid rgba(201,168,76,.2)", borderRadius: 12, padding: "14px 18px", marginBottom: 20 }}>
                  <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: absMablagh > 0 ? 10 : 0 }}>
                    <span style={{ color: "#6a8aaa", fontSize: 13 }}>مبلغ سند</span>
                    <div style={{ display: "flex", alignItems: "center", gap: 8 }}>
                      <input type="text" value={fmtR(sanadCustomMablagh ? Math.abs(Number(sanadCustomMablagh) || 0) : Math.abs(rawMablagh))} onChange={e => { const raw = e.target.value.replace(/[^0-9۰-۹٠-٩\-]/g, ""); setSanadCustomMablagh(String(toN(raw))); }} placeholder="مبلغ را وارد کنید" dir="ltr" style={{ background: "rgba(255,255,255,.1)", border: "1px solid rgba(201,168,76,.4)", borderRadius: 8, color: "#f0d98a", padding: "8px 14px", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 18, fontWeight: 800, textAlign: "center", width: 220 }} />
                      <span style={{ color: "#c9a84c", fontSize: 14, fontWeight: 700 }}>ریال</span>
                    </div>
                  </div>
                  {absMablagh > 0 && (
                    <div style={{ background: "rgba(201,168,76,.08)", border: "1px solid rgba(201,168,76,.15)", borderRadius: 8, padding: "8px 14px", textAlign: "center" }}>
                      <span style={{ color: "#5a7a9a", fontSize: 11 }}>به حروف: </span>
                      <span style={{ color: "#f0d98a", fontWeight: 700, fontSize: 13 }}>{numToWords(absMablagh)} ریال</span>
                    </div>
                  )}
                </div>
                <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 20 }}>
                  <div style={{ background: "rgba(5,150,105,.08)", border: "1px solid rgba(5,150,105,.25)", borderRadius: 14, padding: 18 }}><div style={{ color: "#34d399", fontWeight: 800, fontSize: 15, marginBottom: 14, textAlign: "center" }}>بدهکار</div>{isPositive ? renderAutoSide("#86efac") : renderUserSide()}</div>
                  <div style={{ background: "rgba(220,38,38,.08)", border: "1px solid rgba(220,38,38,.25)", borderRadius: 14, padding: 18 }}><div style={{ color: "#f87171", fontWeight: 800, fontSize: 15, marginBottom: 14, textAlign: "center" }}>بستانکار</div>{!isPositive ? renderAutoSide("#f87171") : renderUserSide()}</div>
                </div>
                <div style={{ marginTop: 20 }}><label style={{ color: "#9bb5d4", fontSize: 12, fontWeight: 600, display: "block", marginBottom: 6 }}>📝 توضیحات سند</label><textarea value={sanadDesc} onChange={e => setSanadDesc(e.target.value)} placeholder="توضیحات..." rows={3} style={{ width: "100%", background: "rgba(255,255,255,.07)", border: "1px solid rgba(201,168,76,.25)", borderRadius: 10, color: "#e8d5a3", padding: "12px 16px", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 13, resize: "vertical" }} /></div>
              </div>
              <div className="wiz-footer">
                <button className="wiz-btn wiz-btn-cancel" onClick={() => setSanadRow(null)}>بستن</button>
                <button className="wiz-btn wiz-btn-finish" onClick={() => { const ul = lookupByCode(userCode); onPrintSanad({ row: sanadRow!, isPositive, absMablagh, type: sanadType, counterName: ul?.nameSarfasl || "", counterCode: userCode, counterSibaei: ul?.codeSibaei || "", accountNo: sanadAccountNo, accountName: sanadAccountName, desc: sanadDesc }); setSanadRow(null); setTimeout(() => window.print(), 300); }}>🖨️ چاپ سند</button>
              </div>
            </div>
          </div>
        );
      })()}

      <div style={{ display: "flex", alignItems: "center", gap: 12, marginBottom: 28 }}>
        <div style={{ width: 42, height: 42, background: "linear-gradient(135deg,#c9a84c,#a07830)", borderRadius: 10, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 22 }}>🧮</div>
        <div><h2 style={{ color: "#f0d98a", fontSize: 22, fontWeight: 800 }}>حسابداری</h2><p style={{ color: "#5a7a9a", fontSize: 12 }}>مدیریت گزارش‌های مالی و حسابداری شعبه</p></div>
      </div>

      <div style={{ display: "flex", gap: 12, marginBottom: 24 }}>{tabBtn("250", "📊", "250")}{tabBtn("sibaei", "🔗", "کدهای سیبایی")}{tabBtn("sayma", "🔗", "کدهای سایما")}</div>

      {/* ═══ TAB: 250 ═══ */}
      {activeTab === "250" && (() => {
        // تابع فیلتر جستجو روی یک ردیف
        const matchesSearch = (r: Acc250Row) => {
          const q = search250.trim();
          if (!q) return true;
          if (searchField250 === "all") return startsWithQuery(r.nameSarfasl, q) || startsWithQuery(r.codeSarfasl, q) || startsWithQuery(r.codeSibaei, q) || startsWithQuery(r.mablagh, q);
          return startsWithQuery(r[searchField250], q);
        };

        // محاسبه داده‌های حسابرسی
        const codeGroups: Record<string, Acc250Row[]> = {};
        acc250.forEach(r => { if (r.codeSarfasl) { if (!codeGroups[r.codeSarfasl]) codeGroups[r.codeSarfasl] = []; codeGroups[r.codeSarfasl].push(r); } });

        // حساب‌های دارای سند سیبا و سایما (کد سرفصل تکراری)
        const dualRowsAll: { code: string; rows: Acc250Row[]; mande: number }[] = [];
        Object.entries(codeGroups).forEach(([code, rows]) => {
          if (rows.length >= 2) {
            const mande = rows.reduce((s, r) => s + (Number(r.mablagh) || 0), 0);
            dualRowsAll.push({ code, rows, mande });
          }
        });

        // اعمال جستجو روی dual
        const dualRows = search250.trim()
          ? dualRowsAll.filter(g => g.rows.some(r => matchesSearch(r)))
          : dualRowsAll;

        // حساب‌های مانده‌صفر و مانده‌دار — با اعمال جستجو
        const zeroRows = acc250.filter(r => (Number(r.mablagh) || 0) === 0 && matchesSearch(r));
        const nonzeroRows = acc250.filter(r => (Number(r.mablagh) || 0) !== 0 && matchesSearch(r));

        // لیست نمایشی بر اساس فیلتر
        const displayRows = auditMode === "" ? filtered250 : auditMode === "zero" ? zeroRows : auditMode === "nonzero" ? nonzeroRows : [];

        return (
        <div>
          <div style={{ display: "flex", gap: 12, marginBottom: 20, alignItems: "center", flexWrap: "wrap" }}>
            <label style={{ background: "linear-gradient(135deg,#059669,#047857)", color: "#fff", padding: "12px 28px", borderRadius: 10, cursor: "pointer", fontSize: 14, fontWeight: 700, display: "flex", alignItems: "center", gap: 8, boxShadow: "0 4px 14px rgba(5,150,105,.3)", fontFamily: "'Vazirmatn',Tahoma,sans-serif" }}>📂 بارگذاری فایل 250 شعبه<input type="file" accept=".xlsx,.xls,.csv" onChange={handle250Upload} style={{ display: "none" }} /></label>
            {acc250.length > 0 && <button onClick={() => { setAcc250([]); save(ACC250_KEY, []); setSearch250(""); setAuditMode(""); }} className="action-btn btn-clear">🗑 پاک کردن</button>}
            {importing && <span style={{ color: "#c9a84c", fontSize: 13, fontWeight: 700 }}>⏳ در حال خواندن...</span>}

            {/* دکمه حسابرسی */}
            {acc250.length > 0 && (
              <div style={{ position: "relative" }}>
                <button onClick={() => setShowAuditMenu(!showAuditMenu)} style={{ background: auditMode ? "linear-gradient(135deg,#c9a84c,#a07830)" : "linear-gradient(135deg,#7c3aed,#6d28d9)", color: "#fff", padding: "12px 24px", borderRadius: 10, cursor: "pointer", fontSize: 14, fontWeight: 700, display: "flex", alignItems: "center", gap: 8, boxShadow: "0 4px 14px rgba(124,58,237,.3)", fontFamily: "'Vazirmatn',Tahoma,sans-serif", border: "none" }}>
                  🔍 حسابرسی {auditMode && "✓"}
                </button>
                {showAuditMenu && (
                  <div style={{ position: "absolute", top: "calc(100% + 8px)", right: 0, background: "linear-gradient(145deg,#0d1f3c,#111827)", border: "1px solid rgba(201,168,76,.3)", borderRadius: 14, padding: "8px", minWidth: 280, boxShadow: "0 12px 40px rgba(0,0,0,.6)", zIndex: 100, animation: "slideUp .2s ease" }}>
                    <button onClick={() => { setAuditMode("dual"); setShowAuditMenu(false); setSearch250(""); }} style={{ width: "100%", padding: "12px 16px", background: auditMode === "dual" ? "rgba(201,168,76,.15)" : "transparent", border: auditMode === "dual" ? "1px solid rgba(201,168,76,.3)" : "1px solid transparent", borderRadius: 10, cursor: "pointer", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 13, fontWeight: 700, color: auditMode === "dual" ? "#f0d98a" : "#e8d5a3", textAlign: "right", display: "flex", alignItems: "center", gap: 10, marginBottom: 4 }}>
                      <span style={{ fontSize: 18 }}>📊</span>
                      <div><div>حساب‌های دارای سند سیبا و سایما</div><div style={{ color: "#5a7a9a", fontSize: 10, marginTop: 2 }}>کدهای سرفصل تکراری با محاسبه مانده — {dualRows.length} حساب</div></div>
                    </button>
                    <button onClick={() => { setAuditMode("zero"); setShowAuditMenu(false); setSearch250(""); }} style={{ width: "100%", padding: "12px 16px", background: auditMode === "zero" ? "rgba(96,165,250,.15)" : "transparent", border: auditMode === "zero" ? "1px solid rgba(96,165,250,.3)" : "1px solid transparent", borderRadius: 10, cursor: "pointer", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 13, fontWeight: 700, color: auditMode === "zero" ? "#93c5fd" : "#e8d5a3", textAlign: "right", display: "flex", alignItems: "center", gap: 10, marginBottom: 4 }}>
                      <span style={{ fontSize: 18 }}>⭕</span>
                      <div><div>حساب‌های دارای مانده صفر</div><div style={{ color: "#5a7a9a", fontSize: 10, marginTop: 2 }}>حساب‌هایی که مبلغ آنها صفر است — {zeroRows.length} حساب</div></div>
                    </button>
                    <button onClick={() => { setAuditMode("nonzero"); setShowAuditMenu(false); setSearch250(""); }} style={{ width: "100%", padding: "12px 16px", background: auditMode === "nonzero" ? "rgba(5,150,105,.15)" : "transparent", border: auditMode === "nonzero" ? "1px solid rgba(5,150,105,.3)" : "1px solid transparent", borderRadius: 10, cursor: "pointer", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 13, fontWeight: 700, color: auditMode === "nonzero" ? "#86efac" : "#e8d5a3", textAlign: "right", display: "flex", alignItems: "center", gap: 10 }}>
                      <span style={{ fontSize: 18 }}>💰</span>
                      <div><div>حساب‌های مانده‌دار</div><div style={{ color: "#5a7a9a", fontSize: 10, marginTop: 2 }}>حساب‌هایی که مبلغ غیرصفر دارند — {nonzeroRows.length} حساب</div></div>
                    </button>
                    {auditMode && (
                      <>
                        <div style={{ height: 1, background: "rgba(255,255,255,.08)", margin: "6px 0" }} />
                        <button onClick={() => { setAuditMode(""); setShowAuditMenu(false); }} style={{ width: "100%", padding: "10px 16px", background: "rgba(220,38,38,.1)", border: "1px solid rgba(220,38,38,.2)", borderRadius: 10, cursor: "pointer", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 12, fontWeight: 700, color: "#f87171", textAlign: "center" }}>✕ حذف فیلتر حسابرسی</button>
                      </>
                    )}
                  </div>
                )}
              </div>
            )}

            {/* جستجو */}
            <div style={{ display: "flex", alignItems: "center", gap: 8 }}>
              <select value={searchField250} onChange={(e) => { setSearchField250(e.target.value as typeof searchField250); setSearch250(""); }} style={{ background: "rgba(15,35,71,.9)", border: "1px solid rgba(201,168,76,.3)", borderRadius: 10, color: "#f0d98a", padding: "12px 14px", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 13, fontWeight: 700, cursor: "pointer" }}><option value="all">🔍 همه ستون‌ها</option><option value="nameSarfasl">نام سرفصل</option><option value="codeSarfasl">کد سرفصل</option><option value="codeSibaei">کد سیبایی</option><option value="mablagh">مبلغ</option></select>
              {(searchField250 !== "all" || search250) && <input type="text" value={search250} onChange={(e) => setSearch250(e.target.value)} placeholder="جستجو..." autoFocus style={{ minWidth: 220, background: "rgba(255,255,255,.07)", border: "1px solid rgba(201,168,76,.25)", borderRadius: 10, color: "#e8d5a3", padding: "12px 16px", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 13 }} />}
              {search250 && <button onClick={() => setSearch250("")} style={{ background: "rgba(220,38,38,.15)", border: "1px solid rgba(220,38,38,.2)", color: "#f87171", borderRadius: 8, padding: "8px 14px", cursor: "pointer", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 12, fontWeight: 700 }}>✕ پاک</button>}
            </div>
          </div>

          {/* نوار وضعیت حسابرسی */}
          {auditMode && (
            <div style={{ background: auditMode === "dual" ? "rgba(201,168,76,.1)" : auditMode === "zero" ? "rgba(96,165,250,.1)" : "rgba(5,150,105,.1)", border: `1px solid ${auditMode === "dual" ? "rgba(201,168,76,.3)" : auditMode === "zero" ? "rgba(96,165,250,.3)" : "rgba(5,150,105,.3)"}`, borderRadius: 12, padding: "12px 18px", marginBottom: 16, display: "flex", justifyContent: "space-between", alignItems: "center" }}>
              <div style={{ display: "flex", alignItems: "center", gap: 10 }}>
                <span style={{ fontSize: 18 }}>{auditMode === "dual" ? "📊" : auditMode === "zero" ? "⭕" : "💰"}</span>
                <div>
                  <div style={{ color: auditMode === "dual" ? "#f0d98a" : auditMode === "zero" ? "#93c5fd" : "#86efac", fontWeight: 800, fontSize: 14 }}>
                    {auditMode === "dual" ? "حسابرسی: حساب‌های دارای سند سیبا و سایما" : auditMode === "zero" ? "حسابرسی: حساب‌های مانده صفر" : "حسابرسی: حساب‌های مانده‌دار"}
                  </div>
                  <div style={{ color: "#5a7a9a", fontSize: 11, marginTop: 2 }}>{auditMode === "dual" ? `${dualRows.length} حساب با کد سرفصل تکراری` : auditMode === "zero" ? `${zeroRows.length} حساب با مانده صفر` : `${nonzeroRows.length} حساب مانده‌دار`}</div>
                </div>
              </div>
              <button onClick={() => setAuditMode("")} style={{ background: "rgba(255,255,255,.08)", border: "1px solid rgba(255,255,255,.12)", color: "#9bb5d4", borderRadius: 8, padding: "8px 16px", cursor: "pointer", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 12, fontWeight: 700 }}>✕ بازگشت به جدول کامل</button>
            </div>
          )}

          {acc250.length > 0 ? (
            <div style={{ background: "rgba(10,22,40,.7)", border: "1px solid rgba(201,168,76,.2)", borderRadius: 16, overflow: "hidden" }}>
              <div style={{ background: "linear-gradient(90deg,rgba(201,168,76,.2),rgba(201,168,76,.05))", borderBottom: "1px solid rgba(201,168,76,.2)", padding: "14px 20px", display: "flex", justifyContent: "space-between", alignItems: "center" }}>
                <span style={{ color: "#f0d98a", fontWeight: 800, fontSize: 15 }}>📊 {auditMode === "dual" ? "حساب‌های سیبا/سایما" : auditMode === "zero" ? "حساب‌های مانده صفر" : auditMode === "nonzero" ? "حساب‌های مانده‌دار" : "گزارش 250 شعبه"}</span>
                <span style={{ color: "#5a7a9a", fontSize: 11 }}>{auditMode === "dual" ? `${dualRows.length} حساب` : `${displayRows.length} ردیف`}</span>
              </div>
              <div style={{ overflowX: "auto", maxHeight: 500, overflowY: "auto" }}>
                {/* جدول حسابرسی سیبا/سایما */}
                {auditMode === "dual" ? (
                  <table className="cash-table">
                    <thead style={{ position: "sticky", top: 0, zIndex: 2 }}><tr><th style={{ width: 50 }}>ردیف</th><th style={{ minWidth: 180 }}>نام سرفصل</th><th style={{ minWidth: 120 }}>کد سرفصل</th><th style={{ minWidth: 120 }}>کد سیبایی</th><th style={{ minWidth: 130 }}>مبلغ</th><th style={{ minWidth: 140, background: "rgba(201,168,76,.25)", color: "#f0d98a" }}>مانده</th><th style={{ width: 100 }}>عملیات</th></tr></thead>
                    <tbody>
                      {dualRows.length === 0 ? <tr><td colSpan={7} style={{ textAlign: "center", color: "#5a7a9a", padding: 32, fontSize: 13 }}>حسابی با کد سرفصل تکراری یافت نشد</td></tr> : dualRows.map((group, gi) => (
                        group.rows.map((r, ri) => (
                          <tr key={`${gi}-${ri}`} className={gi % 2 === 0 ? "r-note" : "r-ic"} style={{ borderBottom: ri === group.rows.length - 1 ? "3px solid rgba(201,168,76,.3)" : undefined }}>
                            <td style={{ color: "#5a7a9a" }}>{ri === 0 ? gi + 1 : ""}</td>
                            <td style={{ color: "#e8d5a3", fontWeight: 600, textAlign: "right" }}>{r.nameSarfasl || "—"}</td>
                            <td style={{ color: "#93c5fd", direction: "ltr" }}>{r.codeSarfasl || "—"}</td>
                            <td style={{ color: "#c084fc", direction: "ltr" }}>{r.codeSibaei || getSibaeiEntryBySarfasl(r.codeSarfasl)?.codeSibaei || "—"}</td>
                            <td style={{ color: (Number(r.mablagh) || 0) >= 0 ? "#86efac" : "#f87171", fontWeight: 700, direction: "ltr" }}>{r.mablagh ? fmtR(Number(r.mablagh) || 0) : "—"}</td>
                            {ri === 0 && <td rowSpan={group.rows.length} style={{ color: group.mande === 0 ? "#34d399" : group.mande > 0 ? "#f0d98a" : "#f87171", fontWeight: 800, fontSize: 15, direction: "ltr", background: group.mande === 0 ? "rgba(52,211,153,.08)" : "rgba(201,168,76,.08)", verticalAlign: "middle", textAlign: "center", borderRight: "2px solid rgba(201,168,76,.3)" }}>{fmtR(group.mande)}{group.mande === 0 && <div style={{ color: "#34d399", fontSize: 10, marginTop: 4 }}>✓ تراز</div>}</td>}
                            {ri === 0 && <td rowSpan={group.rows.length} style={{ verticalAlign: "middle", textAlign: "center" }}><button onClick={() => { setSanadRow(group.rows[0]); setSanadType("sarfasl"); setSanadBedCode(""); setSanadBesCode(""); setSanadAccountNo(""); setSanadAccountName(""); setSanadDesc(""); setSanadCustomMablagh(""); }} style={{ background: "linear-gradient(135deg,#2563eb,#1d4ed8)", color: "#fff", border: "none", borderRadius: 8, padding: "8px 16px", cursor: "pointer", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 12, fontWeight: 700 }}>عملیات</button></td>}
                          </tr>
                        ))
                      ))}
                    </tbody>
                  </table>
                ) : (
                  /* جدول عادی / مانده صفر / مانده‌دار */
                  <table className="cash-table">
                    <thead style={{ position: "sticky", top: 0, zIndex: 2 }}><tr><th style={{ width: 50 }}>ردیف</th><th style={{ minWidth: 180 }}>نام سرفصل</th><th style={{ minWidth: 120 }}>کد سرفصل</th><th style={{ minWidth: 120 }}>کد سیبایی</th><th style={{ minWidth: 130 }}>مبلغ</th><th style={{ width: 100 }}>عملیات</th></tr></thead>
                    <tbody>
                      {displayRows.map((r, i) => (
                        <tr key={i} className={i % 2 === 0 ? "r-note" : "r-ic"}>
                          <td style={{ color: "#5a7a9a" }}>{i + 1}</td><td style={{ color: "#e8d5a3", fontWeight: 600, textAlign: "right" }}>{r.nameSarfasl || "—"}</td><td style={{ color: "#93c5fd", direction: "ltr" }}>{r.codeSarfasl || "—"}</td><td style={{ color: "#c084fc", direction: "ltr" }}>{r.codeSibaei || getSibaeiEntryBySarfasl(r.codeSarfasl)?.codeSibaei || "—"}</td><td style={{ color: (Number(r.mablagh) || 0) === 0 ? "#5a7a9a" : "#86efac", fontWeight: 700, direction: "ltr" }}>{r.mablagh ? fmtR(Number(r.mablagh) || 0) : "—"}</td>
                          <td><button onClick={() => { setSanadRow(r); setSanadType("sarfasl"); setSanadBedCode(""); setSanadBesCode(""); setSanadAccountNo(""); setSanadAccountName(""); setSanadDesc(""); setSanadCustomMablagh(""); }} style={{ background: "linear-gradient(135deg,#2563eb,#1d4ed8)", color: "#fff", border: "none", borderRadius: 6, padding: "4px 12px", cursor: "pointer", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 11, fontWeight: 700 }}>عملیات</button></td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                )}
              </div>
            </div>
          ) : <div style={{ background: "rgba(10,22,40,.5)", border: "2px dashed rgba(201,168,76,.2)", borderRadius: 16, padding: "60px 20px", textAlign: "center" }}><div style={{ fontSize: 48, marginBottom: 16 }}>📊</div><div style={{ color: "#6a8aaa", fontSize: 15, fontWeight: 600 }}>فایل 250 شعبه بارگذاری نشده</div></div>}
        </div>
      );})()}

      {/* ═══ TAB: کدهای سیبایی ═══ */}
      {activeTab === "sibaei" && (
        <div>
          <div style={{ display: "flex", gap: 12, marginBottom: 20, alignItems: "center", flexWrap: "wrap" }}>
            <label style={{ background: "linear-gradient(135deg,#059669,#047857)", color: "#fff", padding: "12px 28px", borderRadius: 10, cursor: "pointer", fontSize: 14, fontWeight: 700, display: "flex", alignItems: "center", gap: 8, fontFamily: "'Vazirmatn',Tahoma,sans-serif" }}>📂 بارگذاری فایل اکسل کدها<input type="file" accept=".xlsx,.xls,.csv" onChange={(e) => { const file = e.target.files?.[0]; if (!file) return; const reader = new FileReader(); reader.onload = (ev) => { try { const data = new Uint8Array(ev.target?.result as ArrayBuffer); const wb = XLSX.read(data, { type: "array" }); const ws = wb.Sheets[wb.SheetNames[0]]; const raw: string[][] = XLSX.utils.sheet_to_json(ws, { header: 1, defval: "" }); const items = raw.slice(1).map((row) => ({ codeSarfasl: String(row[0] ?? "").trim(), nameSarfasl: String(row[1] ?? "").trim(), codeSibaei: String(row[2] ?? "").trim() })).filter((r) => r.codeSarfasl || r.codeSibaei || r.nameSarfasl); setSibaeiList(items); save(SIBAEI_KEY, items); } catch { alert("خطا در خواندن فایل"); } }; reader.readAsArrayBuffer(file); e.target.value = ""; }} style={{ display: "none" }} /></label>
            {sibaeiList.length > 0 && <button onClick={() => { setSibaeiList([]); save(SIBAEI_KEY, []); }} className="action-btn btn-clear">🗑 پاک کردن</button>}
          </div>

          <div style={{ background: "rgba(10,22,40,.7)", border: "1px solid rgba(201,168,76,.2)", borderRadius: 16, padding: 20, marginBottom: 20 }}>
            <div style={{ color: "#f0d98a", fontWeight: 700, fontSize: 14, marginBottom: 14 }}>➕ وارد کردن کد جدید</div>
            <div style={{ display: "flex", gap: 10, alignItems: "flex-end", flexWrap: "wrap" }}>
              <div style={{ display: "flex", flexDirection: "column", gap: 4 }}><label style={{ color: "#9bb5d4", fontSize: 11 }}>کد سرفصل</label><input type="text" value={newSibaeiCode} onChange={(e) => setNewSibaeiCode(e.target.value)} placeholder="کد سرفصل" dir="ltr" style={{ background: "rgba(255,255,255,.07)", border: "1px solid rgba(201,168,76,.25)", borderRadius: 8, color: "#e8d5a3", padding: "10px 14px", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 13, textAlign: "center", width: 140 }} /></div>
              <div style={{ display: "flex", flexDirection: "column", gap: 4 }}><label style={{ color: "#9bb5d4", fontSize: 11 }}>کد سیبایی</label><input type="text" value={newSibaeiSibaei} onChange={(e) => setNewSibaeiSibaei(e.target.value)} placeholder="کد سیبایی" dir="ltr" style={{ background: "rgba(255,255,255,.07)", border: "1px solid rgba(201,168,76,.25)", borderRadius: 8, color: "#e8d5a3", padding: "10px 14px", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 13, textAlign: "center", width: 140 }} /></div>
              <div style={{ display: "flex", flexDirection: "column", gap: 4 }}><label style={{ color: "#9bb5d4", fontSize: 11 }}>نام سرفصل</label><input type="text" value={newSibaeiName} onChange={(e) => setNewSibaeiName(e.target.value)} placeholder="نام سرفصل" style={{ background: "rgba(255,255,255,.07)", border: "1px solid rgba(201,168,76,.25)", borderRadius: 8, color: "#e8d5a3", padding: "10px 14px", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 13, width: 200 }} /></div>
              <button onClick={() => { if (!newSibaeiCode.trim() || !newSibaeiSibaei.trim()) return; const updated = [...sibaeiList, { codeSarfasl: newSibaeiCode.trim(), codeSibaei: newSibaeiSibaei.trim(), nameSarfasl: newSibaeiName.trim() }]; setSibaeiList(updated); save(SIBAEI_KEY, updated); setNewSibaeiCode(""); setNewSibaeiSibaei(""); setNewSibaeiName(""); }} style={{ background: "linear-gradient(135deg,#059669,#047857)", color: "#fff", border: "none", borderRadius: 8, padding: "10px 24px", cursor: "pointer", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 13, fontWeight: 700, whiteSpace: "nowrap" }}>✔ تأیید</button>
            </div>
          </div>

          <div style={{ background: "rgba(10,22,40,.7)", border: "1px solid rgba(96,165,250,.2)", borderRadius: 16, padding: 20, marginBottom: 20 }}>
            <div style={{ color: "#60a5fa", fontWeight: 700, fontSize: 14, marginBottom: 14 }}>🔍 جستجوی کد متناظر</div>
            <div style={{ display: "flex", gap: 10, alignItems: "center", flexWrap: "wrap" }}>
              <input type="text" value={sibaeiSearch} onChange={(e) => { const val = e.target.value; setSibaeiSearch(val); if (!val.trim()) { setSibaeiSearchResult(""); return; } const found = smartFindSibaei(val); if (found) { const { item, by } = found; if (by === "codeSarfasl") setSibaeiSearchResult(`کد سیبایی: ${item.codeSibaei}${item.nameSarfasl ? " — " + item.nameSarfasl : ""}`); else if (by === "codeSibaei") setSibaeiSearchResult(`کد سرفصل: ${item.codeSarfasl}${item.nameSarfasl ? " — " + item.nameSarfasl : ""}`); else setSibaeiSearchResult(`کد سرفصل: ${item.codeSarfasl} — کد سیبایی: ${item.codeSibaei}`); } else setSibaeiSearchResult("یافت نشد"); }} placeholder="کد سرفصل، کد سیبایی یا نام..." dir="ltr" style={{ flex: 1, minWidth: 250, background: "rgba(255,255,255,.07)", border: "1px solid rgba(96,165,250,.25)", borderRadius: 10, color: "#e8d5a3", padding: "12px 16px", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 14, textAlign: "center" }} />
              {sibaeiSearchResult && <div style={{ background: sibaeiSearchResult === "یافت نشد" ? "rgba(220,38,38,.1)" : "rgba(5,150,105,.1)", border: `1px solid ${sibaeiSearchResult === "یافت نشد" ? "rgba(220,38,38,.25)" : "rgba(5,150,105,.25)"}`, borderRadius: 10, padding: "10px 18px", color: sibaeiSearchResult === "یافت نشد" ? "#f87171" : "#86efac", fontWeight: 700, fontSize: 13 }}>{sibaeiSearchResult}</div>}
            </div>
          </div>

          {(() => {
            const sq = sibaeiSearch.trim();
            const filtered = sq ? sibaeiList.filter(r => startsWithQuery(r.codeSarfasl, sq) || startsWithQuery(r.codeSibaei, sq) || startsWithQuery(r.nameSarfasl, sq) || normalizeSearch(r.codeSarfasl).includes(normalizeSearch(sq)) || normalizeSearch(r.codeSibaei).includes(normalizeSearch(sq)) || normalizeSearch(r.nameSarfasl).includes(normalizeSearch(sq))) : sibaeiList;
            return (
          <div style={{ background: "rgba(10,22,40,.7)", border: "1px solid rgba(201,168,76,.2)", borderRadius: 16, overflow: "hidden" }}>
            <div style={{ background: "linear-gradient(90deg,rgba(201,168,76,.2),rgba(201,168,76,.05))", borderBottom: "1px solid rgba(201,168,76,.2)", padding: "14px 20px", display: "flex", justifyContent: "space-between", alignItems: "center" }}><span style={{ color: "#f0d98a", fontWeight: 800, fontSize: 15 }}>🔗 جدول کدهای سیبایی</span><span style={{ color: "#5a7a9a", fontSize: 11 }}>{sq ? `${filtered.length} از ${sibaeiList.length} ردیف` : `${sibaeiList.length} ردیف`}</span></div>
            <div style={{ overflowX: "auto", maxHeight: 500, overflowY: "auto" }}>
              <table className="cash-table">
                <thead style={{ position: "sticky", top: 0, zIndex: 2 }}><tr><th style={{ width: 50 }}>#</th><th style={{ minWidth: 130 }}>کد سرفصل</th><th style={{ minWidth: 130 }}>کد سیبایی</th><th style={{ minWidth: 180 }}>نام سرفصل</th><th style={{ width: 70 }}>حذف</th></tr></thead>
                <tbody>
                  {filtered.length === 0 ? <tr><td colSpan={5} style={{ textAlign: "center", color: "#3a5a7a", padding: 32, fontSize: 13 }}>{sq ? "نتیجه‌ای یافت نشد" : "هیچ کدی ثبت نشده"}</td></tr> : filtered.map((r, i) => {
                    const nq = normalizeSearch(sq);
                    const hl = (text: string) => sq && normalizeSearch(text).includes(nq);
                    return (
                    <tr key={i} className={i % 2 === 0 ? "r-note" : "r-ic"}>
                      <td style={{ color: "#5a7a9a" }}>{i + 1}</td><td style={{ color: hl(r.codeSarfasl) ? "#fbbf24" : "#93c5fd", fontWeight: hl(r.codeSarfasl) ? 800 : 400, direction: "ltr", background: hl(r.codeSarfasl) ? "rgba(251,191,36,.08)" : undefined }}>{r.codeSarfasl}</td><td style={{ color: hl(r.codeSibaei) ? "#fbbf24" : "#c084fc", fontWeight: hl(r.codeSibaei) ? 800 : 400, direction: "ltr", background: hl(r.codeSibaei) ? "rgba(251,191,36,.08)" : undefined }}>{r.codeSibaei}</td><td style={{ color: hl(r.nameSarfasl) ? "#fbbf24" : "#e8d5a3", fontWeight: 600, background: hl(r.nameSarfasl) ? "rgba(251,191,36,.08)" : undefined }}>{r.nameSarfasl || "—"}</td>
                      <td><button onClick={() => { const u = sibaeiList.filter((_, idx) => idx !== sibaeiList.indexOf(r)); setSibaeiList(u); save(SIBAEI_KEY, u); }} style={{ background: "rgba(220,38,38,.15)", border: "1px solid rgba(220,38,38,.2)", color: "#f87171", borderRadius: 6, padding: "3px 10px", cursor: "pointer", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 11, fontWeight: 700 }}>×</button></td>
                    </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>
          </div>
            );
          })()}
        </div>
      )}

      {/* ═══ TAB: کدهای سایما ═══ */}
      {activeTab === "sayma" && (
        <div>
          <div style={{ display: "flex", gap: 12, marginBottom: 20, alignItems: "center", flexWrap: "wrap" }}>
            <label style={{ background: "linear-gradient(135deg,#2563eb,#1d4ed8)", color: "#fff", padding: "12px 28px", borderRadius: 10, cursor: "pointer", fontSize: 14, fontWeight: 700, display: "flex", alignItems: "center", gap: 8, fontFamily: "'Vazirmatn',Tahoma,sans-serif" }}>📂 بارگذاری فایل اکسل قالب‌های سایما<input type="file" accept=".xlsx,.xls,.csv" onChange={(e) => { const file = e.target.files?.[0]; if (!file) return; const reader = new FileReader(); reader.onload = (ev) => { try { const data = new Uint8Array(ev.target?.result as ArrayBuffer); const wb = XLSX.read(data, { type: "array" }); const ws = wb.Sheets[wb.SheetNames[0]]; const raw: string[][] = XLSX.utils.sheet_to_json(ws, { header: 1, defval: "" }); const headers = (raw[0] || []).map((h) => normalizeSearch(String(h ?? ""))); const findIdx = (...names: string[]) => headers.findIndex((h) => names.some((n) => h === normalizeSearch(n) || h.includes(normalizeSearch(n)))); const idxGhaleb = findIdx("قالب"); const idxSharh = findIdx("شرح قالب", "شرح"); const idxCode = findIdx("کد قالب", "کد"); const rows = raw.slice(1); const items = rows.map((row) => ({ codeSarfasl: String(row[idxGhaleb >= 0 ? idxGhaleb : 0] ?? "").trim(), nameSarfasl: String(row[idxSharh >= 0 ? idxSharh : 1] ?? "").trim(), codeSayma: String(row[idxCode >= 0 ? idxCode : 2] ?? "").trim() })).filter((r) => r.codeSarfasl || r.codeSayma || r.nameSarfasl); setSaymaList(items); save(SAYMA_KEY, items); if (idxGhaleb < 0 || idxSharh < 0 || idxCode < 0) alert("فایل بارگذاری شد؛ بعضی عنوان‌های ستون دقیقاً پیدا نشدند و از ترتیب پیش‌فرض استفاده شد."); } catch { alert("خطا در خواندن فایل"); } }; reader.readAsArrayBuffer(file); e.target.value = ""; }} style={{ display: "none" }} /></label>
            {saymaList.length > 0 && <button onClick={() => { setSaymaList([]); save(SAYMA_KEY, []); }} className="action-btn btn-clear">🗑 پاک کردن</button>}
          </div>
          <div style={{ background: "rgba(10,22,40,.7)", border: "1px solid rgba(37,99,235,.2)", borderRadius: 16, padding: 20, marginBottom: 20 }}>
            <div style={{ color: "#60a5fa", fontWeight: 700, fontSize: 14, marginBottom: 14 }}>➕ وارد کردن قالب جدید</div>
            <div style={{ display: "flex", gap: 10, alignItems: "flex-end", flexWrap: "wrap" }}>
              <div style={{ display: "flex", flexDirection: "column", gap: 4 }}><label style={{ color: "#9bb5d4", fontSize: 11 }}>قالب</label><input type="text" value={saymaNewCode} onChange={(e) => setSaymaNewCode(e.target.value)} placeholder="قالب" dir="ltr" style={{ background: "rgba(255,255,255,.07)", border: "1px solid rgba(37,99,235,.25)", borderRadius: 8, color: "#e8d5a3", padding: "10px 14px", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 13, textAlign: "center", width: 140 }} /></div>
              <div style={{ display: "flex", flexDirection: "column", gap: 4 }}><label style={{ color: "#9bb5d4", fontSize: 11 }}>شرح قالب</label><input type="text" value={saymaNewName} onChange={(e) => setSaymaNewName(e.target.value)} placeholder="شرح قالب" style={{ background: "rgba(255,255,255,.07)", border: "1px solid rgba(37,99,235,.25)", borderRadius: 8, color: "#e8d5a3", padding: "10px 14px", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 13, width: 220 }} /></div>
              <div style={{ display: "flex", flexDirection: "column", gap: 4 }}><label style={{ color: "#9bb5d4", fontSize: 11 }}>کد قالب</label><input type="text" value={saymaNewSayma} onChange={(e) => setSaymaNewSayma(e.target.value)} placeholder="کد قالب" dir="ltr" style={{ background: "rgba(255,255,255,.07)", border: "1px solid rgba(37,99,235,.25)", borderRadius: 8, color: "#e8d5a3", padding: "10px 14px", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 13, textAlign: "center", width: 140 }} /></div>
              <button onClick={() => { if (!saymaNewCode.trim() || !saymaNewSayma.trim()) return; const updated = [...saymaList, { codeSarfasl: saymaNewCode.trim(), codeSayma: saymaNewSayma.trim(), nameSarfasl: saymaNewName.trim() }]; setSaymaList(updated); save(SAYMA_KEY, updated); setSaymaNewCode(""); setSaymaNewSayma(""); setSaymaNewName(""); }} style={{ background: "linear-gradient(135deg,#2563eb,#1d4ed8)", color: "#fff", border: "none", borderRadius: 8, padding: "10px 24px", cursor: "pointer", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 13, fontWeight: 700, whiteSpace: "nowrap" }}>✔ تأیید</button>
            </div>
          </div>
          <div style={{ background: "rgba(10,22,40,.7)", border: "1px solid rgba(96,165,250,.2)", borderRadius: 16, padding: 20, marginBottom: 20 }}>
            <div style={{ color: "#60a5fa", fontWeight: 700, fontSize: 14, marginBottom: 14 }}>🔍 جستجوی قالب متناظر</div>
            <div style={{ display: "flex", gap: 10, alignItems: "center", flexWrap: "wrap" }}>
              <input type="text" value={saymaSearch} onChange={(e) => { const val = e.target.value; setSaymaSearch(val); if (!val.trim()) { setSaymaSearchResult(""); return; } const nq = normalizeSearch(val); const found = saymaList.find(r => normalizeSearch(r.codeSarfasl) === nq || normalizeSearch(r.codeSayma) === nq || normalizeSearch(r.nameSarfasl) === nq) || saymaList.find(r => startsWithQuery(r.codeSarfasl, val) || startsWithQuery(r.codeSayma, val) || startsWithQuery(r.nameSarfasl, val)); if (found) setSaymaSearchResult(`قالب: ${found.codeSarfasl} — شرح قالب: ${found.nameSarfasl || "—"} — کد قالب: ${found.codeSayma}`); else setSaymaSearchResult("یافت نشد"); }} placeholder="قالب، شرح قالب یا کد قالب..." dir="ltr" style={{ flex: 1, minWidth: 250, background: "rgba(255,255,255,.07)", border: "1px solid rgba(96,165,250,.25)", borderRadius: 10, color: "#e8d5a3", padding: "12px 16px", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 14, textAlign: "center" }} />
              {saymaSearchResult && <div style={{ background: saymaSearchResult === "یافت نشد" ? "rgba(220,38,38,.1)" : "rgba(37,99,235,.1)", border: `1px solid ${saymaSearchResult === "یافت نشد" ? "rgba(220,38,38,.25)" : "rgba(37,99,235,.25)"}`, borderRadius: 10, padding: "10px 18px", color: saymaSearchResult === "یافت نشد" ? "#f87171" : "#60a5fa", fontWeight: 700, fontSize: 13 }}>{saymaSearchResult}</div>}
            </div>
          </div>
          {(() => {
            const sq = saymaSearch.trim();
            const filtered = sq ? saymaList.filter(r => startsWithQuery(r.codeSarfasl, sq) || startsWithQuery(r.codeSayma, sq) || startsWithQuery(r.nameSarfasl, sq) || normalizeSearch(r.codeSarfasl).includes(normalizeSearch(sq)) || normalizeSearch(r.codeSayma).includes(normalizeSearch(sq)) || normalizeSearch(r.nameSarfasl).includes(normalizeSearch(sq))) : saymaList;
            return (
          <div style={{ background: "rgba(10,22,40,.7)", border: "1px solid rgba(37,99,235,.2)", borderRadius: 16, overflow: "hidden" }}>
            <div style={{ background: "linear-gradient(90deg,rgba(37,99,235,.2),rgba(37,99,235,.05))", borderBottom: "1px solid rgba(37,99,235,.2)", padding: "14px 20px", display: "flex", justifyContent: "space-between", alignItems: "center" }}><span style={{ color: "#60a5fa", fontWeight: 800, fontSize: 15 }}>🔗 جدول قالب‌های سایما</span><span style={{ color: "#5a7a9a", fontSize: 11 }}>{sq ? `${filtered.length} از ${saymaList.length} ردیف` : `${saymaList.length} ردیف`}</span></div>
            <div style={{ overflowX: "auto", maxHeight: 500, overflowY: "auto" }}>
              <table className="cash-table">
                <thead style={{ position: "sticky", top: 0, zIndex: 2 }}><tr><th style={{ width: 50 }}>#</th><th style={{ minWidth: 130 }}>قالب</th><th style={{ minWidth: 220 }}>شرح قالب</th><th style={{ minWidth: 130 }}>کد قالب</th><th style={{ width: 70 }}>حذف</th></tr></thead>
                <tbody>
                  {filtered.length === 0 ? <tr><td colSpan={5} style={{ textAlign: "center", color: "#3a5a7a", padding: 32, fontSize: 13 }}>{sq ? "نتیجه‌ای یافت نشد" : "هیچ قالبی ثبت نشده"}</td></tr> : filtered.map((r, i) => {
                    const nq = normalizeSearch(sq);
                    const hl = (text: string) => sq && normalizeSearch(text).includes(nq);
                    return (
                    <tr key={i} className={i % 2 === 0 ? "r-note" : "r-ic"}>
                      <td style={{ color: "#5a7a9a" }}>{i + 1}</td><td style={{ color: hl(r.codeSarfasl) ? "#fbbf24" : "#93c5fd", fontWeight: hl(r.codeSarfasl) ? 800 : 400, direction: "ltr", background: hl(r.codeSarfasl) ? "rgba(251,191,36,.08)" : undefined }}>{r.codeSarfasl}</td><td style={{ color: hl(r.nameSarfasl) ? "#fbbf24" : "#e8d5a3", fontWeight: 600, background: hl(r.nameSarfasl) ? "rgba(251,191,36,.08)" : undefined }}>{r.nameSarfasl || "—"}</td><td style={{ color: hl(r.codeSayma) ? "#fbbf24" : "#60a5fa", fontWeight: hl(r.codeSayma) ? 800 : 400, direction: "ltr", background: hl(r.codeSayma) ? "rgba(251,191,36,.08)" : undefined }}>{r.codeSayma}</td>
                      <td><button onClick={() => { const u = saymaList.filter((_, idx) => idx !== saymaList.indexOf(r)); setSaymaList(u); save(SAYMA_KEY, u); }} style={{ background: "rgba(220,38,38,.15)", border: "1px solid rgba(220,38,38,.2)", color: "#f87171", borderRadius: 6, padding: "3px 10px", cursor: "pointer", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 11, fontWeight: 700 }}>×</button></td>
                    </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>
          </div>
            );
          })()}
        </div>
      )}
    </div>
  );
}

// ══════════════════════════════════════════════════════════════════════════════
// GIFT CARD FORM PAGE — فرم درخواست کارت هدیه
// ══════════════════════════════════════════════════════════════════════════════
function GiftCardFormPage({ onPrint }: { onPrint: (data: any) => void }) {
  const stg: Settings = load(SETTINGS_KEY, defaultSettings);
  const [applicant, setApplicant] = useState({ name: "", nationalId: "", accountNo: "", nonOwnerName: "", relation: "", birthDate: "", mobile: "", phone: "", address: "" });
  const [receiver, setReceiver] = useState({ name: "", nationalId: "", birthDate: "", mobile: "", phone: "", address: "" });
  const [rows, setRows] = useState([{ text: "", qty: "", unitPrice: "" }, { text: "", qty: "", unitPrice: "" }, { text: "", qty: "", unitPrice: "" }, { text: "", qty: "", unitPrice: "" }, { text: "", qty: "", unitPrice: "" }]);

  const updApp = (k: string, v: string) => {
    setApplicant(p => ({ ...p, [k]: v }));
    if (k === "nationalId") {
      const normalized = String(toN(v));
      if (normalized.length >= 10) {
        const c = findCustomer(normalized);
        if (c) {
          setApplicant(p => ({
            ...p,
            nationalId: normalized,
            name: c.name || p.name,
            accountNo: c.accountNo || p.accountNo,
            birthDate: c.birthDate || p.birthDate,
            mobile: c.mobile || p.mobile,
            phone: c.phone || p.phone,
            address: c.address || p.address,
          }));
        }
      }
    }
  };

  const updRcv = (k: string, v: string) => {
    setReceiver(p => ({ ...p, [k]: v }));
    if (k === "nationalId") {
      const normalized = String(toN(v));
      if (normalized.length >= 10) {
        const c = findCustomer(normalized);
        if (c) {
          setReceiver(p => ({
            ...p,
            nationalId: normalized,
            name: c.name || p.name,
            birthDate: c.birthDate || p.birthDate,
            mobile: c.mobile || p.mobile,
            phone: c.phone || p.phone,
            address: c.address || p.address,
          }));
        }
      }
    }
  };
  const updRow = (idx: number, k: string, v: string) => setRows(p => p.map((r, i) => i === idx ? { ...r, [k]: v } : r));

  const grandTotal = rows.reduce((s, r) => s + (toN(r.qty) * toN(r.unitPrice)), 0);

  const fld = (label: string, value: string, onChange: (v: string) => void, dir?: string, span2?: boolean) => (
    <div style={{ display: "flex", flexDirection: "column", gap: 5, gridColumn: span2 ? "1 / -1" : undefined }}>
      <label style={{ color: "#9bb5d4", fontSize: 11, fontWeight: 600 }}>{label}</label>
      <input type="text" value={value} onChange={e => onChange(label.includes("تاریخ") ? formatDateTyping(e.target.value) : e.target.value)} dir={dir || "rtl"} style={{ background: "rgba(255,255,255,.08)", border: "1px solid rgba(201,168,76,.25)", borderRadius: 8, color: "#e8d5a3", padding: "10px 14px", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 13 }} />
    </div>
  );

  const handlePrint = () => {
    if (!applicant.name.trim()) { alert("لطفاً نام درخواست‌کننده را وارد کنید"); return; }
    onPrint({ applicant, receiver, rows, grandTotal, stg });
    setTimeout(() => window.print(), 200);
  };

  return (
    <div className="page-section">
      {/* عنوان */}
      <div style={{ display: "flex", alignItems: "center", gap: 12, marginBottom: 28 }}>
        <div style={{ width: 42, height: 42, background: "linear-gradient(135deg,#fbbf24,#d97706)", borderRadius: 10, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 22 }}>🎁</div>
        <div><h2 style={{ color: "#f0d98a", fontSize: 22, fontWeight: 800 }}>فرم درخواست کارت هدیه</h2><p style={{ color: "#5a7a9a", fontSize: 12 }}>ثبت و چاپ فرم درخواست صدور کارت هدیه</p></div>
      </div>

      <div style={{ maxWidth: 750, margin: "0 auto" }}>
        {/* مشخصات درخواست‌کننده */}
        <div style={{ background: "rgba(10,22,40,.7)", border: "2px solid rgba(201,168,76,.3)", borderRadius: 20, overflow: "hidden", marginBottom: 20 }}>
          <div style={{ background: "linear-gradient(90deg,rgba(201,168,76,.2),rgba(201,168,76,.05))", borderBottom: "1px solid rgba(201,168,76,.2)", padding: "16px 24px", display: "flex", alignItems: "center", gap: 10 }}>
            <span style={{ fontSize: 22 }}>👤</span>
            <div><div style={{ color: "#f0d98a", fontWeight: 800, fontSize: 16 }}>مشخصات درخواست‌کننده</div></div>
          </div>
          <div style={{ padding: "20px 24px", display: "grid", gridTemplateColumns: "1fr 1fr 1fr", gap: 14 }}>
            {fld("نام و نام خانوادگی / نام شرکت *", applicant.name, v => updApp("name", v))}
            {fld("کد ملی / شناسه ملی", applicant.nationalId, v => updApp("nationalId", v), "ltr")}
            {fld("شماره حساب", applicant.accountNo, v => updApp("accountNo", v), "ltr")}
            {fld("نام غیر صاحب حساب", applicant.nonOwnerName, v => updApp("nonOwnerName", v))}
            {fld("وکیل / ولی / وصی / قیم", applicant.relation, v => updApp("relation", v))}
            {fld("تاریخ تولد", applicant.birthDate, v => updApp("birthDate", v))}
            {fld("تلفن همراه", applicant.mobile, v => updApp("mobile", v), "ltr")}
            {fld("تلفن ثابت", applicant.phone, v => updApp("phone", v), "ltr")}
            {fld("نشانی", applicant.address, v => updApp("address", v), undefined, true)}
          </div>
        </div>

        {/* مشخصات تحویل‌گیرنده */}
        <div style={{ background: "rgba(10,22,40,.7)", border: "2px solid rgba(96,165,250,.3)", borderRadius: 20, overflow: "hidden", marginBottom: 20 }}>
          <div style={{ background: "linear-gradient(90deg,rgba(96,165,250,.2),rgba(96,165,250,.05))", borderBottom: "1px solid rgba(96,165,250,.2)", padding: "16px 24px", display: "flex", alignItems: "center", gap: 10 }}>
            <span style={{ fontSize: 22 }}>🎁</span>
            <div><div style={{ color: "#60a5fa", fontWeight: 800, fontSize: 16 }}>مشخصات تحویل‌گیرنده</div></div>
          </div>
          <div style={{ padding: "20px 24px", display: "grid", gridTemplateColumns: "1fr 1fr 1fr", gap: 14 }}>
            {fld("نام و نام خانوادگی", receiver.name, v => updRcv("name", v))}
            {fld("کد ملی / شناسه ملی", receiver.nationalId, v => updRcv("nationalId", v), "ltr")}
            {fld("تاریخ تولد", receiver.birthDate, v => updRcv("birthDate", v))}
            {fld("تلفن همراه", receiver.mobile, v => updRcv("mobile", v), "ltr")}
            {fld("تلفن ثابت", receiver.phone, v => updRcv("phone", v), "ltr")}
            {fld("نشانی", receiver.address, v => updRcv("address", v), undefined, true)}
          </div>
        </div>

        {/* جدول کارت هدیه */}
        <div style={{ background: "rgba(10,22,40,.7)", border: "2px solid rgba(251,191,36,.3)", borderRadius: 20, overflow: "hidden", marginBottom: 24 }}>
          <div style={{ background: "linear-gradient(90deg,rgba(251,191,36,.2),rgba(251,191,36,.05))", borderBottom: "1px solid rgba(251,191,36,.2)", padding: "16px 24px", display: "flex", alignItems: "center", gap: 10 }}>
            <span style={{ fontSize: 22 }}>💳</span>
            <div><div style={{ color: "#fbbf24", fontWeight: 800, fontSize: 16 }}>مشخصات کارت هدیه</div></div>
          </div>
          <div style={{ padding: "16px 24px", overflowX: "auto" }}>
            <table className="cash-table">
              <thead><tr><th style={{ width: 40 }}>ردیف</th><th style={{ minWidth: 150 }}>متن روی کارت</th><th style={{ width: 70 }}>تعداد</th><th style={{ width: 130 }}>مبلغ هر کارت (ریال)</th><th style={{ width: 130 }}>جمع مبلغ (ریال)</th></tr></thead>
              <tbody>
                {rows.map((r, i) => { const total = toN(r.qty) * toN(r.unitPrice); return (
                  <tr key={i} className="r-note">
                    <td style={{ color: "#5a7a9a" }}>{i + 1}</td>
                    <td><input type="text" value={r.text} onChange={e => updRow(i, "text", e.target.value)} placeholder="متن کارت..." style={{ background: "rgba(255,255,255,.08)", border: "1px solid rgba(201,168,76,.2)", borderRadius: 6, color: "#e8d5a3", padding: "6px 10px", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 12, width: "100%" }} /></td>
                    <td><input type="number" value={r.qty} onChange={e => updRow(i, "qty", e.target.value)} placeholder="0" style={{ background: "rgba(255,255,255,.08)", border: "1px solid rgba(201,168,76,.2)", borderRadius: 6, color: "#e8d5a3", padding: "6px 10px", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 12, width: 55, textAlign: "center" }} /></td>
                    <td><input type="text" value={toN(r.unitPrice) > 0 ? fmtR(toN(r.unitPrice)) : r.unitPrice} onChange={e => updRow(i, "unitPrice", String(toN(e.target.value.replace(/[^0-9۰-۹٠-٩]/g, ""))))} placeholder="مبلغ" dir="ltr" style={{ background: "rgba(255,255,255,.08)", border: "1px solid rgba(201,168,76,.2)", borderRadius: 6, color: "#e8d5a3", padding: "6px 10px", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 12, width: 110, textAlign: "center" }} /></td>
                    <td style={{ color: total > 0 ? "#86efac" : "#5a7a9a", fontWeight: 700 }}>{total > 0 ? fmtR(total) : "—"}</td>
                  </tr>
                ); })}
                {grandTotal > 0 && <tr className="grand-row"><td colSpan={4} style={{ textAlign: "right", paddingRight: 20 }}>💰 جمع کل</td><td>{fmtR(grandTotal)} ریال</td></tr>}
              </tbody>
            </table>
          </div>
        </div>

        {/* دکمه چاپ */}
        <button onClick={handlePrint} style={{ width: "100%", background: "linear-gradient(135deg,#059669,#047857)", color: "#fff", border: "none", borderRadius: 14, padding: "16px 28px", cursor: "pointer", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 16, fontWeight: 800, display: "flex", alignItems: "center", justifyContent: "center", gap: 10, boxShadow: "0 6px 20px rgba(5,150,105,.3)" }}>🖨️ چاپ فرم درخواست کارت هدیه</button>
      </div>
    </div>
  );
}

// ══════════════════════════════════════════════════════════════════════════════
// ══════════════════════════════════════════════════════════════════════════════
// EFTEHAH JARI PAGE — فرم درخواست افتتاح حساب جاری
// ══════════════════════════════════════════════════════════════════════════════
function EftehahJariPage({ onBack, onSetPrint }: { onBack: () => void; onSetPrint: (content: React.ReactNode | null) => void }) {
  const stg: Settings = load(SETTINGS_KEY, defaultSettings);

  const formContent = () => (
    <div style={{ fontFamily: "'Vazirmatn','Tahoma',sans-serif", direction: "rtl", background: "#fff", color: "#1E3A5F", padding: "30px 36px", fontSize: 13, lineHeight: 2.8, minHeight: 1020, display: "flex", flexDirection: "column" }}>
      <div style={{ textAlign: "center", marginBottom: 24 }}><div style={{ fontSize: 16, fontWeight: 800 }}>بسمه تعالی</div></div>
      <div style={{ textAlign: "justify", lineHeight: 3 }}>ریاست محترم بانک ملی شعبه <b style={{ borderBottom: "1px solid #0F2347", padding: "0 8px", minWidth: 120, display: "inline-block", textAlign: "center" }}>{stg.branchName || "......"}</b></div>
      <div style={{ textAlign: "justify", lineHeight: 3, marginTop: 8 }}>اینجانب <b style={{ borderBottom: "1px solid #0F2347", padding: "0 8px", minWidth: 140, display: "inline-block" }}>&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;</b> به کد ملی <b style={{ borderBottom: "1px solid #0F2347", padding: "0 8px", minWidth: 120, display: "inline-block" }}>&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;</b> در شغل <b style={{ borderBottom: "1px solid #0F2347", padding: "0 8px", minWidth: 120, display: "inline-block" }}>&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;</b> مشغول به فعالیت می‌باشم و جهت انجام امور مالی خود نیازمند دریافت دسته چک حساب جاری می‌باشم. تقاضا دارم با درخواست اینجانب موافقت و دستورات لازم را مبذول فرمایید.</div>
      <div style={{ textAlign: "left", marginTop: 4, fontSize: 12 }}>با تشکر</div>
      <div style={{ display: "flex", justifyContent: "space-between", gap: 40, marginTop: 50 }}><div style={{ flex: 1, textAlign: "center" }}><div style={{ fontSize: 11, color: "#6B7C93", fontWeight: 700, marginBottom: 40 }}>امضای درخواست‌دهنده</div><div style={{ borderTop: "1px solid #333", paddingTop: 6, fontSize: 10 }}>&nbsp;</div></div><div style={{ flex: 1, textAlign: "center" }}><div style={{ fontSize: 11, color: "#6B7C93", fontWeight: 700, marginBottom: 40 }}>امضای رئیس شعبه</div><div style={{ borderTop: "1px solid #333", paddingTop: 6, fontSize: 10 }}>مهر و امضا</div></div></div>
      <div style={{ marginTop: "auto" }}>
        <div style={{ borderTop: "2px dashed #B8860B", margin: "30px 0" }} />
        <div style={{ fontSize: 13, fontWeight: 800, marginBottom: 12, color: "#0F2347" }}>مدارک لازم جهت حساب جاری با دسته چک:</div>
        <div style={{ fontSize: 12, lineHeight: 2.4, paddingRight: 10 }}><div>۱- کارت ملی و شناسنامه</div><div>۲- اصل و کپی مدارک شغلی</div><div>۳- اصل و کپی مدارک محل سکونت</div><div>۴- اصل و کپی مدارک محل کار</div><div>۵- ثبت کد پستی محل سکونت در سامانه اسکان و املاک</div><div>۶- ثبت کد پستی محل سکونت در سامانه ثبت احوال</div></div>
        <div style={{ marginTop: 20, textAlign: "center", fontSize: 9, color: "#6B7C93" }}>{stg.bankName} — {stg.branchName}</div>
      </div>
    </div>
  );

  return (
    <div className="page-section">
      <div style={{ display: "flex", alignItems: "center", gap: 12, marginBottom: 28 }}>
        <button onClick={() => { onBack(); onSetPrint(null); }} style={{ width: 42, height: 42, background: "rgba(255,255,255,.06)", border: "1px solid rgba(201,168,76,.25)", borderRadius: 10, cursor: "pointer", display: "flex", alignItems: "center", justifyContent: "center", fontSize: 20, color: "#c9a84c", fontFamily: "'Vazirmatn',Tahoma,sans-serif" }}>→</button>
        <div style={{ width: 42, height: 42, background: "linear-gradient(135deg,#c9a84c,#a07830)", borderRadius: 10, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 22 }}>📋</div>
        <div><h2 style={{ color: "#f0d98a", fontSize: 22, fontWeight: 800 }}>فرم درخواست افتتاح حساب جاری</h2><p style={{ color: "#5a7a9a", fontSize: 12 }}>پیش‌نمایش و چاپ فرم درخواست</p></div>
      </div>

      <div style={{ marginBottom: 16, display: "flex", gap: 10 }}>
        <button onClick={() => { onSetPrint(formContent()); setTimeout(() => window.print(), 200); }} className="action-btn btn-print">🖨️ چاپ فرم</button>
      </div>

      {/* پیش‌نمایش */}
      <div style={{ borderRadius: 12, overflow: "hidden" }}>
        {formContent()}
      </div>
    </div>
  );
}

// FORMS PAGE — فرم‌های شعبه
// ══════════════════════════════════════════════════════════════════════════════
function FormsPage({ onGiftCardPrint, onSetEftehahPrint }: { onGiftCardPrint: (data: any) => void; onSetEftehahPrint: (content: React.ReactNode | null) => void }) {
  const [activeCategory, setActiveCategory] = useState<string | null>(null);
  const [activeBankingSub, setActiveBankingSub] = useState<string | null>(null);
  const [activeFormPage, setActiveFormPage] = useState<string | null>(null);

  const categories = [
    { id: "banking", icon: "🏦", title: "فرم‌های بانکی", sub: "فرم‌های عملیات بانکی شعبه", color: "rgba(201,168,76,.2)", borderColor: "rgba(201,168,76,.4)" },
    { id: "accounting", icon: "🧮", title: "فرم‌های حسابداری", sub: "فرم‌های مالی و حسابداری", color: "rgba(96,165,250,.15)", borderColor: "rgba(96,165,250,.4)" },
    { id: "blank", icon: "📄", title: "فرم‌های خام", sub: "فرم‌های خام و قابل چاپ", color: "rgba(167,139,250,.15)", borderColor: "rgba(167,139,250,.4)" },
  ];

  const bankingSubCategories = [
    { id: "financial", icon: "💰", title: "فرم‌های مالی", sub: "واریز، برداشت، حواله و انتقال وجه", color: "#c9a84c", items: [
      "فرم واریز نقدی", "فرم برداشت نقدی", "فرم حواله بین شعب", "فرم انتقال وجه", "فرم درخواست ارز", "فرم خرید و فروش ارز", "فرم کارت هدیه", "فرم درخواست افتتاح حساب جاری"
    ]},
    { id: "facilities", icon: "📋", title: "فرم‌های تسهیلات", sub: "وام، اعتبارات و تسهیلات بانکی", color: "#60a5fa", items: [
      "فرم درخواست تسهیلات", "فرم ضمانت‌نامه بانکی", "فرم اعتبار اسنادی", "فرم تمدید تسهیلات", "فرم تقسیط بدهی", "فرم درخواست وام مسکن"
    ]},
    { id: "commitments", icon: "📑", title: "فرم‌های تعهدات", sub: "تعهدنامه‌ها و قراردادها", color: "#a78bfa", items: [
      "فرم تعهدنامه مشتری", "فرم قرارداد حساب جاری", "فرم قرارداد سپرده", "فرم تعهد عدم خروج از کشور", "فرم رضایت‌نامه", "فرم وکالت‌نامه بانکی"
    ]},
  ];

  const accountingForms = [
    "فرم سند حسابداری", "فرم تراز آزمایشی", "فرم دفتر روزنامه", "فرم دفتر کل",
    "فرم صورت مغایرت بانکی", "فرم گزارش مالی ماهانه", "فرم بودجه شعبه", "فرم صورت سود و زیان"
  ];

  const blankForms = [
    "فرم خام A4 با سربرگ بانک", "فرم خام جدول ساده", "فرم خام نامه اداری",
    "فرم خام صورتجلسه", "فرم خام گزارش روزانه", "فرم خام چک‌لیست"
  ];

  const renderFormList = (items: string[], color: string) => (
    <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fill,minmax(200px,1fr))", gap: 12, marginTop: 14 }}>
      {items.map((item, idx) => (
        <div key={idx} style={{ background: "rgba(255,255,255,.04)", border: "1px solid rgba(255,255,255,.08)", borderRadius: 10, padding: "14px 16px", cursor: "pointer", transition: "all .2s", display: "flex", alignItems: "center", gap: 10 }}
        onMouseEnter={e => { (e.currentTarget as HTMLElement).style.borderColor = color; (e.currentTarget as HTMLElement).style.transform = "translateY(-2px)"; (e.currentTarget as HTMLElement).style.boxShadow = `0 6px 20px ${color}30`; }}
        onMouseLeave={e => { (e.currentTarget as HTMLElement).style.borderColor = "rgba(255,255,255,.08)"; (e.currentTarget as HTMLElement).style.transform = "translateY(0)"; (e.currentTarget as HTMLElement).style.boxShadow = "none"; }}
        >
          <span style={{ fontSize: 18 }}>📃</span>
          <div><div style={{ color: "#e8d5a3", fontWeight: 600, fontSize: 13 }}>{item}</div><div style={{ color: "#5a7a9a", fontSize: 10, marginTop: 2 }}>کلیک برای مشاهده</div></div>
        </div>
      ))}
    </div>
  );

  // اگر یکی از زیرمجموعه‌های بانکی باز شده، فقط آن نمایش داده شود
  const activeSub = bankingSubCategories.find(s => s.id === activeBankingSub);
  // اگر فرم خاصی باز شده
  if (activeFormPage === "giftCard") {
    return <GiftCardFormPage onPrint={onGiftCardPrint} />;
  }
  if (activeFormPage === "eftehahJari") {
    return <EftehahJariPage onBack={() => setActiveFormPage(null)} onSetPrint={onSetEftehahPrint} />;
  }

  if (activeCategory === "banking" && activeSub) {
    return (
      <div className="page-section">
        {/* هدر با دکمه بازگشت */}
        <div style={{ display: "flex", alignItems: "center", gap: 12, marginBottom: 28 }}>
          <button onClick={() => setActiveBankingSub(null)} style={{ width: 42, height: 42, background: "rgba(255,255,255,.06)", border: "1px solid rgba(201,168,76,.25)", borderRadius: 10, cursor: "pointer", display: "flex", alignItems: "center", justifyContent: "center", fontSize: 20, transition: "all .2s", fontFamily: "'Vazirmatn',Tahoma,sans-serif", color: "#c9a84c" }}
          onMouseEnter={e => { (e.currentTarget as HTMLElement).style.background = "rgba(201,168,76,.15)"; }}
          onMouseLeave={e => { (e.currentTarget as HTMLElement).style.background = "rgba(255,255,255,.06)"; }}
          >→</button>
          <div style={{ width: 42, height: 42, background: `linear-gradient(135deg,${activeSub.color}33,${activeSub.color}11)`, borderRadius: 10, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 22 }}>{activeSub.icon}</div>
          <div><h2 style={{ color: "#f0d98a", fontSize: 22, fontWeight: 800 }}>{activeSub.title}</h2><p style={{ color: "#5a7a9a", fontSize: 12 }}>{activeSub.sub}</p></div>
        </div>

        {/* مسیر ناوبری */}
        <div style={{ display: "flex", alignItems: "center", gap: 8, marginBottom: 24, fontSize: 12, color: "#5a7a9a" }}>
          <span style={{ cursor: "pointer", color: "#c9a84c" }} onClick={() => { setActiveCategory(null); setActiveBankingSub(null); }}>فرم‌های شعبه</span>
          <span>◀</span>
          <span style={{ cursor: "pointer", color: "#c9a84c" }} onClick={() => setActiveBankingSub(null)}>فرم‌های بانکی</span>
          <span>◀</span>
          <span style={{ color: "#f0d98a", fontWeight: 700 }}>{activeSub.title}</span>
        </div>

        {/* لیست فرم‌ها تمام صفحه */}
        <div style={{ background: "rgba(10,22,40,.7)", border: `2px solid ${activeSub.color}44`, borderRadius: 20, overflow: "hidden" }}>
          <div style={{ background: `linear-gradient(90deg,${activeSub.color}33,${activeSub.color}08)`, borderBottom: `1px solid ${activeSub.color}33`, padding: "18px 24px", display: "flex", alignItems: "center", justifyContent: "space-between" }}>
            <div style={{ display: "flex", alignItems: "center", gap: 12 }}>
              <span style={{ fontSize: 26 }}>{activeSub.icon}</span>
              <div><div style={{ color: "#f0d98a", fontWeight: 800, fontSize: 18 }}>{activeSub.title}</div><div style={{ color: "#5a7a9a", fontSize: 12, marginTop: 2 }}>{activeSub.items.length} فرم موجود</div></div>
            </div>
            <button onClick={() => setActiveBankingSub(null)} className="btn-back" style={{ display: "flex", alignItems: "center", gap: 6 }}>← بازگشت به فرم‌های بانکی</button>
          </div>
          <div style={{ padding: "20px 24px" }}>
            <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fill,minmax(280px,1fr))", gap: 16 }}>
              {activeSub.items.map((item, idx) => (
                <div key={idx} onClick={() => { if (item === "فرم کارت هدیه") setActiveFormPage("giftCard"); if (item === "فرم درخواست افتتاح حساب جاری") setActiveFormPage("eftehahJari"); }} style={{
                  background: "rgba(255,255,255,.04)", border: "1px solid rgba(255,255,255,.08)",
                  borderRadius: 14, padding: "20px 22px", cursor: "pointer", transition: "all .25s",
                  display: "flex", alignItems: "center", gap: 14,
                }}
                onMouseEnter={e => { (e.currentTarget as HTMLElement).style.borderColor = `${activeSub.color}88`; (e.currentTarget as HTMLElement).style.transform = "translateY(-4px)"; (e.currentTarget as HTMLElement).style.boxShadow = `0 8px 25px ${activeSub.color}25`; (e.currentTarget as HTMLElement).style.background = `${activeSub.color}12`; }}
                onMouseLeave={e => { (e.currentTarget as HTMLElement).style.borderColor = "rgba(255,255,255,.08)"; (e.currentTarget as HTMLElement).style.transform = "translateY(0)"; (e.currentTarget as HTMLElement).style.boxShadow = "none"; (e.currentTarget as HTMLElement).style.background = "rgba(255,255,255,.04)"; }}
                >
                  <div style={{ width: 48, height: 48, background: `${activeSub.color}18`, border: `1px solid ${activeSub.color}33`, borderRadius: 12, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 24, flexShrink: 0 }}>📃</div>
                  <div style={{ flex: 1 }}>
                    <div style={{ color: "#e8d5a3", fontWeight: 700, fontSize: 15, marginBottom: 4 }}>{item}</div>
                    <div style={{ color: "#5a7a9a", fontSize: 11 }}>کلیک برای مشاهده و چاپ فرم</div>
                  </div>
                  <span style={{ color: activeSub.color, fontSize: 18, flexShrink: 0 }}>←</span>
                </div>
              ))}
            </div>
          </div>
        </div>
      </div>
    );
  }

  return (
    <div className="page-section">
      <div style={{ display: "flex", alignItems: "center", gap: 12, marginBottom: 28 }}>
        <div style={{ width: 42, height: 42, background: "linear-gradient(135deg,#c9a84c,#a07830)", borderRadius: 10, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 22 }}>📝</div>
        <div><h2 style={{ color: "#f0d98a", fontSize: 22, fontWeight: 800 }}>فرم‌های شعبه</h2><p style={{ color: "#5a7a9a", fontSize: 12 }}>فرم‌های بانکی، حسابداری و خام شعبه</p></div>
      </div>

      {/* سه باکس اصلی */}
      <div style={{ display: "grid", gridTemplateColumns: "repeat(3,1fr)", gap: 20, marginBottom: 28 }}>
        {categories.map(cat => (
          <button key={cat.id} onClick={() => setActiveCategory(activeCategory === cat.id ? null : cat.id)} style={{
            background: activeCategory === cat.id ? `linear-gradient(145deg,${cat.color},rgba(10,22,40,.8))` : "rgba(10,22,40,.7)",
            border: `2px solid ${activeCategory === cat.id ? cat.borderColor : "rgba(201,168,76,.15)"}`,
            borderRadius: 18, padding: "32px 22px", cursor: "pointer", transition: "all .3s",
            display: "flex", flexDirection: "column", alignItems: "center", gap: 14, textAlign: "center",
            fontFamily: "'Vazirmatn',Tahoma,sans-serif",
            transform: activeCategory === cat.id ? "scale(1.03)" : "none",
            boxShadow: activeCategory === cat.id ? `0 8px 30px ${cat.borderColor}40` : "none",
          }}>
            <div style={{ width: 64, height: 64, background: `linear-gradient(135deg,${cat.color},rgba(255,255,255,.03))`, border: `1px solid ${cat.borderColor}`, borderRadius: 16, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 32 }}>{cat.icon}</div>
            <div><div style={{ color: activeCategory === cat.id ? "#f0d98a" : "#e8d5a3", fontWeight: 800, fontSize: 16, marginBottom: 4 }}>{cat.title}</div><div style={{ color: "#5a7a9a", fontSize: 12 }}>{cat.sub}</div></div>
            <span style={{ color: "#5a7a9a", fontSize: 20, transition: "transform .3s", transform: activeCategory === cat.id ? "rotate(180deg)" : "none" }}>▼</span>
          </button>
        ))}
      </div>

      {/* محتوای فرم‌های بانکی — سه باکس زیرمجموعه */}
      {activeCategory === "banking" && (
        <div style={{ animation: "fadeIn .3s ease" }}>
          <div style={{ display: "grid", gridTemplateColumns: "repeat(3,1fr)", gap: 16, marginBottom: 20 }}>
            {bankingSubCategories.map(sub => (
              <button key={sub.id} onClick={() => setActiveBankingSub(sub.id)} style={{
                background: "linear-gradient(145deg,rgba(15,35,71,.9),rgba(10,22,40,.95))",
                border: `2px solid ${sub.color}33`, borderRadius: 18, padding: "28px 22px", cursor: "pointer",
                transition: "all .3s", display: "flex", flexDirection: "column", alignItems: "center", gap: 14,
                textAlign: "center", fontFamily: "'Vazirmatn',Tahoma,sans-serif",
              }}
              onMouseEnter={e => { (e.currentTarget as HTMLElement).style.transform = "translateY(-6px)"; (e.currentTarget as HTMLElement).style.borderColor = `${sub.color}77`; (e.currentTarget as HTMLElement).style.boxShadow = `0 12px 35px ${sub.color}25`; }}
              onMouseLeave={e => { (e.currentTarget as HTMLElement).style.transform = "translateY(0)"; (e.currentTarget as HTMLElement).style.borderColor = `${sub.color}33`; (e.currentTarget as HTMLElement).style.boxShadow = "none"; }}
              >
                <div style={{ width: 56, height: 56, background: `${sub.color}18`, border: `1px solid ${sub.color}44`, borderRadius: 14, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 28 }}>{sub.icon}</div>
                <div><div style={{ color: sub.color, fontWeight: 800, fontSize: 16, marginBottom: 4 }}>{sub.title}</div><div style={{ color: "#5a7a9a", fontSize: 12 }}>{sub.sub}</div></div>
                <div style={{ color: "#5a7a9a", fontSize: 11, background: "rgba(255,255,255,.05)", padding: "4px 14px", borderRadius: 8 }}>{sub.items.length} فرم</div>
              </button>
            ))}
          </div>
        </div>
      )}

      {/* محتوای فرم‌های حسابداری */}
      {activeCategory === "accounting" && (
        <div style={{ animation: "fadeIn .3s ease" }}>
          <div style={{ background: "rgba(10,22,40,.7)", border: "1px solid rgba(96,165,250,.2)", borderRadius: 16, padding: 20 }}>
            <div style={{ display: "flex", alignItems: "center", gap: 12, marginBottom: 16 }}>
              <div style={{ width: 42, height: 42, background: "linear-gradient(135deg,rgba(96,165,250,.2),rgba(96,165,250,.05))", border: "1px solid rgba(96,165,250,.3)", borderRadius: 10, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 22 }}>🧮</div>
              <div><div style={{ color: "#60a5fa", fontWeight: 800, fontSize: 16 }}>فرم‌های حسابداری</div><div style={{ color: "#5a7a9a", fontSize: 11, marginTop: 2 }}>فرم‌های مالی و حسابداری شعبه</div></div>
            </div>
            {renderFormList(accountingForms, "rgba(96,165,250,.5)")}
          </div>
        </div>
      )}

      {/* محتوای فرم‌های خام */}
      {activeCategory === "blank" && (
        <div style={{ animation: "fadeIn .3s ease" }}>
          <div style={{ background: "rgba(10,22,40,.7)", border: "1px solid rgba(167,139,250,.2)", borderRadius: 16, padding: 20 }}>
            <div style={{ display: "flex", alignItems: "center", gap: 12, marginBottom: 16 }}>
              <div style={{ width: 42, height: 42, background: "linear-gradient(135deg,rgba(167,139,250,.2),rgba(167,139,250,.05))", border: "1px solid rgba(167,139,250,.3)", borderRadius: 10, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 22 }}>📄</div>
              <div><div style={{ color: "#a78bfa", fontWeight: 800, fontSize: 16 }}>فرم‌های خام</div><div style={{ color: "#5a7a9a", fontSize: 11, marginTop: 2 }}>فرم‌های خام و قابل چاپ</div></div>
            </div>
            {renderFormList(blankForms, "rgba(167,139,250,.5)")}
          </div>
        </div>
      )}
    </div>
  );
}

// ══════════════════════════════════════════════════════════════════════════════
// RAFE SO PAGE — درخواست رفع سوء اثر چک برگشتی
// ══════════════════════════════════════════════════════════════════════════════
function RafeSoPage({ onPrintBargashti }: { onPrintBargashti: (data: { customer: { name: string; nationalId: string; accountNo: string; branch: string; phone?: string }; headers: string[]; rows: string[][]; selections: Record<string, string>; sourceId: number } | null) => void }) {
  const [sheets, setSheets] = useState<{ id: number; name: string; headers: string[]; rows: string[][]; customer: { name: string; nationalId: string; accountNo: string; branch: string } }[]>(() => load(ACC_CHEQUE_KEY, []));
  const [rafeSoSelections, setRafeSoSelections] = useState<Record<string, string>>({});
  const [customerNames, setCustomerNames] = useState<Record<number, string>>({});
  const [customerPhones, setCustomerPhones] = useState<Record<number, string>>({});
  const [customerNationalIds, setCustomerNationalIds] = useState<Record<number, string>>({});
  const [customerTypes, setCustomerTypes] = useState<Record<number, string>>({});
  const [importing, setImporting] = useState(false);

  const normalize = (v: string) => String(v || "").replace(/[‌\s\-_:/\\|،,.؛;]/g, "").replace(/[ي]/g, "ی").replace(/[ك]/g, "ک").trim();

  const handleUpload = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0]; if (!file) return; setImporting(true);
    const reader = new FileReader();
    reader.onload = (ev) => {
      try {
        const data = new Uint8Array(ev.target?.result as ArrayBuffer);
        const wb = XLSX.read(data, { type: "array" });
        const parsed: typeof sheets = [];
        wb.SheetNames.forEach((sn) => {
          const ws = wb.Sheets[sn];
          const raw: string[][] = XLSX.utils.sheet_to_json(ws, { header: 1, defval: "" });
          if (raw.length === 0) return;

          // پیدا کردن بهترین ردیف عنوان‌ها
          const targetMatchers = {
            tracking: [/کدرهگیری/, /رهگیری/],
            shaba: [/شمارهشبا/, /شبا/],
            serial: [/سریالچک/, /سریال/],
            amount: [/مبلغچک/, /مبلغ/],
            bankCode: [/کدبانک/, /بانک/],
          };

          let headerIndex = 0;
          let bestScore = -1;
          for (let i = 0; i < Math.min(raw.length, 20); i++) {
            const score = raw[i].reduce((s, cell) => {
              const n = normalize(String(cell));
              return s + (Object.values(targetMatchers).some((arr) => arr.some((r) => r.test(n))) ? 1 : 0);
            }, 0);
            if (score > bestScore) { bestScore = score; headerIndex = i; }
          }

          const headerRow = (raw[headerIndex] || []).map((c) => String(c).trim());
          const findCol = (matchers: RegExp[]) => headerRow.findIndex((h) => matchers.some((r) => r.test(normalize(h))));

          const idxTracking = findCol(targetMatchers.tracking);
          const idxShaba = findCol(targetMatchers.shaba);
          const idxSerial = findCol(targetMatchers.serial);
          const idxAmount = findCol(targetMatchers.amount);
          const idxBankCode = findCol(targetMatchers.bankCode);

          const toEn = (v: string) => String(v).replace(/[۰-۹]/g, (d) => String("۰۱۲۳۴۵۶۷۸۹".indexOf(d))).replace(/[٠-٩]/g, (d) => String("٠١٢٣٤٥٦٧٨٩".indexOf(d)));

          const rows = raw.slice(headerIndex + 1)
            .filter((row) => {
              if (idxBankCode < 0) return true;
              const bankCode = toEn(String(row[idxBankCode] ?? "")).trim();
              return bankCode === "17";
            })
            .map((row) => {
              const vals = [idxTracking, idxShaba, idxSerial, idxAmount].map((idx) => idx >= 0 ? String(row[idx] ?? "").trim() : "");
              return vals;
            })
            .filter((row) => row.some((c) => c));
          const infoRows = raw.slice(0, Math.max(25, headerIndex + 6)).map((row) => row.map((c) => String(c ?? "").trim()));
          const flat = infoRows.flat().filter(Boolean);

          const extractDigits = (value: string, len?: number) => {
            const digits = toEn(String(value || "")).match(/\d+/g)?.join("") || "";
            if (!digits) return "";
            if (len) {
              const exact = digits.match(new RegExp(`\\d{${len}}`));
              return exact?.[0] || "";
            }
            const any = digits.match(/\d{10,11}/);
            return any?.[0] || "";
          };

          const personSectionIndex = infoRows.findIndex((row) => row.some((cell) => normalize(cell).includes("مشخصاتشخص")));
          const personRows = personSectionIndex >= 0 ? infoRows.slice(personSectionIndex, personSectionIndex + 10) : infoRows;

          const pickSectionValue = (sourceRows: string[][], labelMatchers: RegExp[], preferredLength?: number, digitsOnly = false) => {
            const stripInline = (rawCell: string) => String(rawCell || "").replace(/^[^:：-]+[:：-]\s*/, "").trim();
            const isLabelOnly = (v: string) => /^(شناسه|ملی|کد|شماره|نام|نوع|شخص|مشتری|حساب|سپرده|نامونامخانوادگی|شناسهملی|نوعشخص)$/i.test(normalize(v));

            for (let r = 0; r < sourceRows.length; r++) {
              const row = sourceRows[r];
              for (let i = 0; i < row.length; i++) {
                const rawCell = String(row[i] || "").trim();
                const normalizedCell = normalize(rawCell);
                if (!labelMatchers.some((rx) => rx.test(normalizedCell))) continue;

                // 1) سلول مقابل در همان ردیف
                for (let j = i + 1; j < row.length; j++) {
                  const candidate = String(row[j] || "").trim();
                  if (!candidate || isLabelOnly(candidate)) continue;
                  const digits = extractDigits(candidate, preferredLength) || extractDigits(candidate);
                  if (digits) return digits;
                  if (!digitsOnly) return candidate;
                }

                // 2) مقدار بعد از دونقطه در همان سلول
                const inlineValue = stripInline(rawCell);
                if (inlineValue && inlineValue !== rawCell) {
                  const digits = extractDigits(inlineValue, preferredLength) || extractDigits(inlineValue);
                  if (digits) return digits;
                  if (!digitsOnly) return inlineValue;
                }

                // 3) ستون‌های همان موقعیت در ردیف بعد
                const nextSame = String(sourceRows[r + 1]?.[i] || "").trim();
                const nextNext = String(sourceRows[r + 1]?.[i + 1] || "").trim();
                for (const candidate of [nextSame, nextNext]) {
                  if (!candidate || isLabelOnly(candidate)) continue;
                  const digits = extractDigits(candidate, preferredLength) || extractDigits(candidate);
                  if (digits) return digits;
                  if (!digitsOnly) return candidate;
                }
              }
            }
            return "";
          };

          const labeledShenase = pickSectionValue(personRows, [/^شناسهملی$/, /شناسهملی/], 11, true);
          const labeledCodeMelli = pickSectionValue(personRows, [/^کدملی$/, /کدملی/], 10, true);
          const nationalId = extractDigits(labeledShenase) || extractDigits(labeledCodeMelli, 10) || "";

          const labeledAccountNo = pickSectionValue(infoRows, [/شمارهحساب/, /حساب/, /شمارهسپرده/, /سپرده/], undefined, true);
          const accountNo = extractDigits(labeledAccountNo) || flat.map((v) => extractDigits(v)).filter(Boolean).find((v) => v !== nationalId) || "";

          const labeledName = pickSectionValue(personRows, [/نامونامخانوادگی/, /ناممشتری/, /نامصاحبحساب/, /^نام$/]);
          const custName = labeledName || flat.find((c) => { const v = c.trim(); if (!v || /\d/.test(toEn(v))) return false; if (/شناسه|ملی|نام|حساب|سپرده|شعبه|کد|ردیف|تاریخ|مبلغ|شماره/i.test(v)) return false; return v.length >= 3; }) || "";

          const labeledCustomerType = pickSectionValue(personRows, [/نوعشخص/, /نوعمشتری/]);
          const customerType = labeledCustomerType || "";

          parsed.push({
            id: Date.now() + Math.random(),
            name: sn,
            headers: ["کد رهگیری", "شماره شبا", "سریال چک", "مبلغ چک"],
            rows,
            customer: { name: custName, nationalId, accountNo, branch: customerType },
          });
        });
        setSheets(parsed); save(ACC_CHEQUE_KEY, parsed);
      } catch (err) { alert("خطا در خواندن فایل."); console.error(err); }
      setImporting(false);
    };
    reader.readAsArrayBuffer(file); e.target.value = "";
  };

  return (
    <div className="page-section">
      <div style={{ display: "flex", alignItems: "center", gap: 12, marginBottom: 28 }}>
        <div style={{ width: 42, height: 42, background: "linear-gradient(135deg,#34d399,#059669)", borderRadius: 10, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 22 }}>✅</div>
        <div><h2 style={{ color: "#f0d98a", fontSize: 22, fontWeight: 800 }}>درخواست رفع سوء اثر چک برگشتی</h2><p style={{ color: "#5a7a9a", fontSize: 12 }}>بارگذاری فایل اکسل و استخراج ستون‌های مورد نیاز</p></div>
      </div>

      <div style={{ display: "flex", gap: 12, marginBottom: 20, alignItems: "center", flexWrap: "wrap" }}>
        <label style={{ background: "linear-gradient(135deg,#dc2626,#b91c1c)", color: "#fff", padding: "12px 28px", borderRadius: 10, cursor: "pointer", fontSize: 14, fontWeight: 700, display: "flex", alignItems: "center", gap: 8, boxShadow: "0 4px 14px rgba(220,38,38,.3)", fontFamily: "'Vazirmatn',Tahoma,sans-serif" }}>📄 بارگذاری فایل اکسل<input type="file" accept=".xlsx,.xls,.csv" onChange={handleUpload} style={{ display: "none" }} /></label>
        {sheets.length > 0 && <button onClick={() => { setSheets([]); save(ACC_CHEQUE_KEY, []); }} className="action-btn btn-clear">🗑 پاک کردن</button>}
        {importing && <span style={{ color: "#c9a84c", fontSize: 13, fontWeight: 700 }}>⏳ در حال خواندن...</span>}
      </div>

      {sheets.map((sh) => {
        const RAFE_OPTS = ["", "پاس شده", "لاشه چک", "مسدودی یکساله", "رضایت نامه محضری", "نامه قضایی", "مشمول مرور زمان"];
        const selectedCount = sh.rows.filter((_, ri) => (rafeSoSelections[`${sh.id}-${ri}`] || "").trim() !== "").length;
        return (
          <div key={sh.id} style={{ background: "rgba(10,22,40,.7)", border: "1px solid rgba(220,38,38,.2)", borderRadius: 16, overflow: "hidden", marginBottom: 16 }}>
            <div style={{ background: "linear-gradient(90deg,rgba(220,38,38,.2),rgba(220,38,38,.05))", borderBottom: "1px solid rgba(220,38,38,.2)", padding: "14px 20px", display: "flex", justifyContent: "space-between", alignItems: "center" }}>
              <span style={{ color: "#f87171", fontWeight: 800, fontSize: 15 }}>📄 {sh.name} <span style={{ color: "#5a7a9a", fontSize: 11 }}>({sh.rows.length} ردیف)</span></span>
              <div style={{ display: "flex", alignItems: "center", gap: 10 }}>
                {selectedCount > 0 && <span style={{ color: "#86efac", fontSize: 11, fontWeight: 700 }}>{selectedCount} مورد انتخاب شده</span>}
                <button onClick={() => { onPrintBargashti({ customer: { ...sh.customer, name: customerNames[sh.id] ?? sh.customer.name, nationalId: customerNationalIds[sh.id] ?? sh.customer.nationalId, phone: customerPhones[sh.id] || "", branch: customerTypes[sh.id] || sh.customer.branch }, headers: ["نوع رفع سوء چک برگشتی", ...sh.headers], rows: sh.rows, selections: rafeSoSelections, sourceId: sh.id }); setTimeout(() => window.print(), 200); }} style={{ background: selectedCount > 0 ? "linear-gradient(135deg,#059669,#047857)" : "linear-gradient(135deg,#2563eb,#1d4ed8)", color: "#fff", border: "none", borderRadius: 8, padding: "8px 20px", cursor: "pointer", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 12, fontWeight: 700, display: "flex", alignItems: "center", gap: 6, opacity: selectedCount > 0 ? 1 : 0.5 }}>🖨️ چاپ موارد انتخابی</button>
              </div>
            </div>
            <div style={{ padding: 16, borderBottom: "1px solid rgba(255,255,255,.05)", background: "rgba(255,255,255,.02)" }}>
              <div style={{ background: "linear-gradient(145deg,rgba(201,168,76,.10),rgba(201,168,76,.04))", border: "1px solid rgba(201,168,76,.22)", borderRadius: 12, padding: 14 }}>
                <div style={{ color: "#f0d98a", fontWeight: 800, fontSize: 13, marginBottom: 10 }}>👤 اطلاعات مشتری</div>
                <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 12 }}>
                  <div style={{ background: "rgba(255,255,255,.04)", borderRadius: 8, padding: "8px 10px", display: "flex", flexDirection: "column", gap: 6 }}>
                    <span style={{ color: "#6a8aaa", fontSize: 12 }}>نام و نام خانوادگی مشتری:</span>
                    <input
                      type="text"
                      value={customerNames[sh.id] ?? sh.customer.name ?? ""}
                      onChange={(e) => setCustomerNames((p) => ({ ...p, [sh.id]: e.target.value }))}
                      placeholder="نام و نام خانوادگی مشتری"
                      style={{ background: "rgba(255,255,255,.08)", border: "1px solid rgba(201,168,76,.25)", borderRadius: 6, color: "#e8d5a3", padding: "7px 10px", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 12 }}
                    />
                  </div>
                  <div style={{ background: "rgba(255,255,255,.04)", borderRadius: 8, padding: "8px 10px", display: "flex", flexDirection: "column", gap: 6 }}>
                    <span style={{ color: "#6a8aaa", fontSize: 12 }}>شناسه ملی:</span>
                    <input
                      type="text"
                      value={customerNationalIds[sh.id] ?? sh.customer.nationalId ?? ""}
                      onChange={(e) => setCustomerNationalIds((p) => ({ ...p, [sh.id]: e.target.value }))}
                      placeholder="شناسه ملی"
                      dir="ltr"
                      style={{ background: "rgba(255,255,255,.08)", border: "1px solid rgba(96,165,250,.25)", borderRadius: 6, color: "#e8d5a3", padding: "7px 10px", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 12, textAlign: "center" }}
                    />
                  </div>
                  <div style={{ background: "rgba(255,255,255,.04)", borderRadius: 8, padding: "8px 10px", display: "flex", flexDirection: "column", gap: 6 }}>
                    <span style={{ color: "#6a8aaa", fontSize: 12 }}>تلفن:</span>
                    <input
                      type="text"
                      value={customerPhones[sh.id] || ""}
                      onChange={(e) => setCustomerPhones((p) => ({ ...p, [sh.id]: e.target.value }))}
                      placeholder="شماره تلفن را وارد کنید"
                      dir="ltr"
                      style={{ background: "rgba(255,255,255,.08)", border: "1px solid rgba(96,165,250,.25)", borderRadius: 6, color: "#e8d5a3", padding: "7px 10px", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 12, textAlign: "center" }}
                    />
                  </div>
                  <div style={{ background: "rgba(255,255,255,.04)", borderRadius: 8, padding: "8px 10px", display: "flex", flexDirection: "column", gap: 6 }}>
                    <span style={{ color: "#6a8aaa", fontSize: 12 }}>نوع مشتری:</span>
                    <select
                      value={customerTypes[sh.id] || (String(sh.customer.branch || "").includes("حقوقی") ? "حقوقی" : String(sh.customer.branch || "").includes("حقیقی") ? "حقیقی" : String(customerNationalIds[sh.id] ?? sh.customer.nationalId ?? "").length === 11 ? "حقوقی" : "حقیقی")}
                      onChange={(e) => setCustomerTypes((p) => ({ ...p, [sh.id]: e.target.value }))}
                      style={{ background: "rgba(15,35,71,.9)", border: "1px solid rgba(167,139,250,.25)", borderRadius: 6, color: "#e8d5a3", padding: "7px 10px", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 12, cursor: "pointer" }}
                    >
                      <option value="حقیقی">حقیقی</option>
                      <option value="حقوقی">حقوقی</option>
                    </select>
                  </div>
                </div>
              </div>
            </div>
            <div style={{ overflowX: "auto", maxHeight: 500, overflowY: "auto" }}>
              <table className="cash-table">
                <thead><tr><th style={{ minWidth: 170 }}>نوع رفع سوء چک برگشتی</th><th style={{ minWidth: 130 }}>کد رهگیری</th><th style={{ minWidth: 180 }}>شماره شبا</th><th style={{ minWidth: 130 }}>سریال چک</th><th style={{ minWidth: 120 }}>مبلغ چک</th></tr></thead>
                <tbody>
                  {sh.rows.length > 0 ? sh.rows.map((row, ri) => (
                    <tr key={ri} className={ri % 2 === 0 ? "r-note" : "r-ic"} style={{ background: (rafeSoSelections[`${sh.id}-${ri}`] || "").trim() ? "rgba(5,150,105,.08)" : undefined }}>
                      <td><select value={rafeSoSelections[`${sh.id}-${ri}`] || ""} onChange={(e) => setRafeSoSelections((p) => ({ ...p, [`${sh.id}-${ri}`]: e.target.value }))} style={{ background: "rgba(15,35,71,.9)", border: "1px solid rgba(201,168,76,.25)", borderRadius: 6, color: "#e8d5a3", padding: "4px 8px", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 11, maxWidth: 150 }}>{RAFE_OPTS.map((o, oi) => <option key={oi} value={o}>{o || "انتخاب کنید..."}</option>)}</select></td>
                      <td style={{ color: "#e8d5a3", fontSize: 12 }}>{row[0] || "—"}</td>
                      <td style={{ color: "#93c5fd", fontSize: 12, direction: "ltr" }}>{row[1] || "—"}</td>
                      <td style={{ color: "#e8d5a3", fontSize: 12, direction: "ltr" }}>{row[2] || "—"}</td>
                      <td style={{ color: "#86efac", fontSize: 12 }}>{toN(row[3]) > 0 ? fmtR(toN(row[3])) : (row[3] || "—")}</td>
                    </tr>
                  )) : <tr><td colSpan={5} style={{ textAlign: "center", color: "#999", padding: 16, fontSize: 11 }}>هیچ ردیفی یافت نشد</td></tr>}
                </tbody>
              </table>
            </div>
          </div>
        );
      })}

      {sheets.length === 0 && <div style={{ background: "rgba(10,22,40,.5)", border: "2px dashed rgba(220,38,38,.2)", borderRadius: 16, padding: "60px 20px", textAlign: "center" }}><div style={{ fontSize: 48, marginBottom: 16 }}>📄</div><div style={{ color: "#6a8aaa", fontSize: 15, fontWeight: 600 }}>فایل اکسل بارگذاری نشده</div><div style={{ color: "#3a5a7a", fontSize: 12, marginTop: 8 }}>فایل اکسل چک‌های برگشتی را بارگذاری کنید</div></div>}
    </div>
  );
}

// ══════════════════════════════════════════════════════════════════════════════
// SORAT HESAB PAGE — درخواست صورتحساب
// ══════════════════════════════════════════════════════════════════════════════
function SoratHesabPage({ onPrint }: { onPrint: (data: { name: string; nationalId: string; phone: string; accountNo: string; dateFrom: string; dateTo: string; operationType: string; amountFrom: string; amountTo: string } | null) => void }) {
  const [mode, setMode] = useState<"" | "blank" | "filled">("");
  const [name, setName] = useState("");
  const [nationalId, setNationalId] = useState("");
  const [phone, setPhone] = useState("");
  const [accountNo, setAccountNo] = useState("");
  const [dateFrom, setDateFrom] = useState("");
  const [dateTo, setDateTo] = useState("");
  const [operationType, setOperationType] = useState("هر دو");
  const [amountFrom, setAmountFrom] = useState("");
  const [amountTo, setAmountTo] = useState("");

  const fieldStyle: React.CSSProperties = { background: "rgba(255,255,255,.08)", border: "1px solid rgba(201,168,76,.3)", borderRadius: 10, color: "#e8d5a3", padding: "12px 16px", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 14, width: "100%" };

  const handleNationalIdChange = (value: string) => {
    const normalized = String(toN(value));
    setNationalId(normalized);
    if (normalized.length >= 10) {
      const c = findCustomer(normalized);
      if (c) {
        setName(c.name || "");
        setPhone(c.mobile || c.phone || "");
        setAccountNo(c.accountNo || "");
      }
    }
  };

  const handlePrint = () => {
    if (!name.trim() || !accountNo.trim()) { alert("لطفاً نام و شماره حساب را وارد کنید"); return; }
    onPrint({ name: name.trim(), nationalId: nationalId.trim(), phone: phone.trim(), accountNo: accountNo.trim(), dateFrom, dateTo, operationType, amountFrom, amountTo });
    setTimeout(() => window.print(), 200);
  };

  // انتخاب نوع
  if (mode === "") {
    return (
      <div className="page-section">
        <div style={{ display: "flex", alignItems: "center", gap: 12, marginBottom: 28 }}>
          <div style={{ width: 42, height: 42, background: "linear-gradient(135deg,#fb923c,#ea580c)", borderRadius: 10, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 22 }}>📊</div>
          <div><h2 style={{ color: "#f0d98a", fontSize: 22, fontWeight: 800 }}>درخواست صورتحساب</h2><p style={{ color: "#5a7a9a", fontSize: 12 }}>انتخاب نوع فرم</p></div>
        </div>
        <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 20, maxWidth: 600 }}>
          <button onClick={() => { setMode("blank"); onPrint({ name: "", nationalId: "", phone: "", accountNo: "", dateFrom: "", dateTo: "", operationType: "هر دو", amountFrom: "", amountTo: "" }); setTimeout(() => window.print(), 200); }} style={{ background: "linear-gradient(145deg,rgba(15,35,71,.9),rgba(10,22,40,.95))", border: "2px solid rgba(167,139,250,.3)", borderRadius: 18, padding: "32px 22px", cursor: "pointer", transition: "all .3s", display: "flex", flexDirection: "column", alignItems: "center", gap: 14, textAlign: "center", fontFamily: "'Vazirmatn',Tahoma,sans-serif" }} onMouseEnter={e => { (e.currentTarget as HTMLElement).style.transform = "translateY(-6px)"; (e.currentTarget as HTMLElement).style.borderColor = "rgba(167,139,250,.7)"; }} onMouseLeave={e => { (e.currentTarget as HTMLElement).style.transform = "translateY(0)"; (e.currentTarget as HTMLElement).style.borderColor = "rgba(167,139,250,.3)"; }}>
            <div style={{ width: 56, height: 56, background: "rgba(167,139,250,.15)", border: "1px solid rgba(167,139,250,.3)", borderRadius: 14, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 28 }}>📄</div>
            <div><div style={{ color: "#a78bfa", fontWeight: 800, fontSize: 16 }}>فرم خام</div><div style={{ color: "#5a7a9a", fontSize: 12, marginTop: 4 }}>چاپ فرم خالی برای تکمیل دستی</div></div>
          </button>
          <button onClick={() => setMode("filled")} style={{ background: "linear-gradient(145deg,rgba(15,35,71,.9),rgba(10,22,40,.95))", border: "2px solid rgba(5,150,105,.3)", borderRadius: 18, padding: "32px 22px", cursor: "pointer", transition: "all .3s", display: "flex", flexDirection: "column", alignItems: "center", gap: 14, textAlign: "center", fontFamily: "'Vazirmatn',Tahoma,sans-serif" }} onMouseEnter={e => { (e.currentTarget as HTMLElement).style.transform = "translateY(-6px)"; (e.currentTarget as HTMLElement).style.borderColor = "rgba(5,150,105,.7)"; }} onMouseLeave={e => { (e.currentTarget as HTMLElement).style.transform = "translateY(0)"; (e.currentTarget as HTMLElement).style.borderColor = "rgba(5,150,105,.3)"; }}>
            <div style={{ width: 56, height: 56, background: "rgba(5,150,105,.15)", border: "1px solid rgba(5,150,105,.3)", borderRadius: 14, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 28 }}>📝</div>
            <div><div style={{ color: "#34d399", fontWeight: 800, fontSize: 16 }}>فرم چاپی</div><div style={{ color: "#5a7a9a", fontSize: 12, marginTop: 4 }}>وارد کردن اطلاعات و چاپ فرم تکمیل‌شده</div></div>
          </button>
        </div>
      </div>
    );
  }

  return (
    <div className="page-section">
      <div style={{ display: "flex", alignItems: "center", gap: 12, marginBottom: 28 }}>
        <button onClick={() => setMode("")} style={{ width: 42, height: 42, background: "rgba(255,255,255,.06)", border: "1px solid rgba(201,168,76,.25)", borderRadius: 10, cursor: "pointer", display: "flex", alignItems: "center", justifyContent: "center", fontSize: 20, color: "#c9a84c", fontFamily: "'Vazirmatn',Tahoma,sans-serif" }}>→</button>
        <div style={{ width: 42, height: 42, background: "linear-gradient(135deg,#fb923c,#ea580c)", borderRadius: 10, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 22 }}>📝</div>
        <div><h2 style={{ color: "#f0d98a", fontSize: 22, fontWeight: 800 }}>فرم چاپی درخواست صورتحساب</h2><p style={{ color: "#5a7a9a", fontSize: 12 }}>اطلاعات را وارد کنید</p></div>
      </div>

      <div style={{ maxWidth: 700, margin: "0 auto" }}>
        <div style={{ background: "rgba(10,22,40,.7)", border: "2px solid rgba(201,168,76,.3)", borderRadius: 20, overflow: "hidden", marginBottom: 20 }}>
          <div style={{ background: "linear-gradient(90deg,rgba(201,168,76,.2),rgba(201,168,76,.05))", borderBottom: "1px solid rgba(201,168,76,.2)", padding: "16px 24px", display: "flex", alignItems: "center", gap: 10 }}>
            <span style={{ fontSize: 22 }}>👤</span>
            <div><div style={{ color: "#f0d98a", fontWeight: 800, fontSize: 16 }}>اطلاعات مشتری</div></div>
          </div>
          <div style={{ padding: "20px 24px", display: "grid", gridTemplateColumns: "1fr 1fr", gap: 16 }}>
            <div style={{ display: "flex", flexDirection: "column", gap: 6 }}><label style={{ color: "#9bb5d4", fontSize: 12, fontWeight: 600 }}>نام و نام خانوادگی *</label><input type="text" value={name} onChange={e => setName(e.target.value)} placeholder="نام کامل مشتری" style={fieldStyle} /></div>
            <div style={{ display: "flex", flexDirection: "column", gap: 6 }}><label style={{ color: "#9bb5d4", fontSize: 12, fontWeight: 600 }}>کد ملی</label><input type="text" value={nationalId} onChange={e => handleNationalIdChange(normalizeNationalId(e.target.value))} placeholder="۰۱۲۳۴۵۶۷۸۹" dir="ltr" inputMode="numeric" maxLength={10} style={{ ...fieldStyle, textAlign: "center" }} /></div>
            <div style={{ display: "flex", flexDirection: "column", gap: 6 }}><label style={{ color: "#9bb5d4", fontSize: 12, fontWeight: 600 }}>شماره تماس</label><input type="text" value={phone} onChange={e => setPhone(e.target.value)} placeholder="۰۹۱۲۰۰۰۰۰۰۰" dir="ltr" style={{ ...fieldStyle, textAlign: "center" }} /></div>
            <div style={{ display: "flex", flexDirection: "column", gap: 6 }}><label style={{ color: "#9bb5d4", fontSize: 12, fontWeight: 600 }}>شماره حساب *</label><input type="text" value={accountNo} onChange={e => setAccountNo(e.target.value)} placeholder="شماره حساب" dir="ltr" style={{ ...fieldStyle, textAlign: "center" }} /></div>
          </div>
        </div>

        <div style={{ background: "rgba(10,22,40,.7)", border: "2px solid rgba(96,165,250,.3)", borderRadius: 20, overflow: "hidden", marginBottom: 24 }}>
          <div style={{ background: "linear-gradient(90deg,rgba(96,165,250,.2),rgba(96,165,250,.05))", borderBottom: "1px solid rgba(96,165,250,.2)", padding: "16px 24px", display: "flex", alignItems: "center", gap: 10 }}>
            <span style={{ fontSize: 22 }}>📋</span>
            <div><div style={{ color: "#60a5fa", fontWeight: 800, fontSize: 16 }}>اطلاعات درخواستی</div></div>
          </div>
          <div style={{ padding: "20px 24px", display: "flex", flexDirection: "column", gap: 16 }}>
            <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 16 }}>
              <div style={{ display: "flex", flexDirection: "column", gap: 6 }}><label style={{ color: "#9bb5d4", fontSize: 12, fontWeight: 600 }}>از تاریخ</label><input type="text" value={dateFrom} onChange={e => setDateFrom(formatDateTyping(e.target.value))} placeholder="مثال: ۱۴۰۳/۰۱/۰۱" style={fieldStyle} /></div>
              <div style={{ display: "flex", flexDirection: "column", gap: 6 }}><label style={{ color: "#9bb5d4", fontSize: 12, fontWeight: 600 }}>تا تاریخ</label><input type="text" value={dateTo} onChange={e => setDateTo(formatDateTyping(e.target.value))} placeholder="مثال: ۱۴۰۳/۱۲/۲۹" style={fieldStyle} /></div>
            </div>
            <div style={{ display: "flex", flexDirection: "column", gap: 6 }}><label style={{ color: "#9bb5d4", fontSize: 12, fontWeight: 600 }}>نوع عملیات</label><select value={operationType} onChange={e => setOperationType(e.target.value)} style={{ ...fieldStyle, cursor: "pointer", background: "rgba(15,35,71,.9)" }}><option value="هر دو">هر دو (واریز و برداشت)</option><option value="واریز">واریز</option><option value="برداشت">برداشت</option></select></div>
            <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 16 }}>
              <div style={{ display: "flex", flexDirection: "column", gap: 6 }}><label style={{ color: "#9bb5d4", fontSize: 12, fontWeight: 600 }}>از مبلغ (ریال)</label><input type="text" value={amountFrom ? fmtR(Number(amountFrom) || 0) : ""} onChange={e => setAmountFrom(String(toN(e.target.value.replace(/[^0-9۰-۹٠-٩]/g, ""))))} placeholder="حداقل مبلغ" dir="ltr" style={{ ...fieldStyle, textAlign: "center" }} /></div>
              <div style={{ display: "flex", flexDirection: "column", gap: 6 }}><label style={{ color: "#9bb5d4", fontSize: 12, fontWeight: 600 }}>تا مبلغ (ریال)</label><input type="text" value={amountTo ? fmtR(Number(amountTo) || 0) : ""} onChange={e => setAmountTo(String(toN(e.target.value.replace(/[^0-9۰-۹٠-٩]/g, ""))))} placeholder="حداکثر مبلغ" dir="ltr" style={{ ...fieldStyle, textAlign: "center" }} /></div>
            </div>
          </div>
        </div>

        <button onClick={handlePrint} style={{ width: "100%", background: "linear-gradient(135deg,#059669,#047857)", color: "#fff", border: "none", borderRadius: 14, padding: "16px 28px", cursor: "pointer", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 16, fontWeight: 800, display: "flex", alignItems: "center", justifyContent: "center", gap: 10, boxShadow: "0 6px 20px rgba(5,150,105,.3)" }}>🖨️ چاپ درخواست صورتحساب</button>
      </div>
    </div>
  );
}

// ══════════════════════════════════════════════════════════════════════════════
// REQ SAFTE PAGE — درخواست سفته
// ══════════════════════════════════════════════════════════════════════════════
function ReqSaftePage({ setPage, onPrint }: { setPage: (p: Page) => void; onPrint: (data: any) => void }) {
  const [mode, setMode] = useState<"" | "fromKhazane" | "sellToCustomer">("");
  const safteRows = loadSafte();
  const safteTypes = loadSafteTypes();
  const stg: Settings = load(SETTINGS_KEY, defaultSettings);
  const [reqQtys, setReqQtys] = useState<Record<number, string>>({});
  const [newSafteValue, setNewSafteValue] = useState("");
  const [newSafteQty, setNewSafteQty] = useState("");


  if (mode === "") {
    return (
      <div className="page-section">
        <div style={{ display: "flex", alignItems: "center", gap: 12, marginBottom: 28 }}>
          <div style={{ width: 42, height: 42, background: "linear-gradient(135deg,#60a5fa,#2563eb)", borderRadius: 10, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 22 }}>📋</div>
          <div><h2 style={{ color: "#f0d98a", fontSize: 22, fontWeight: 800 }}>درخواست سفته</h2><p style={{ color: "#5a7a9a", fontSize: 12 }}>انتخاب نوع درخواست</p></div>
        </div>
        <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 20, maxWidth: 600 }}>
          <button onClick={() => setMode("fromKhazane")} style={{ background: "linear-gradient(145deg,rgba(15,35,71,.9),rgba(10,22,40,.95))", border: "2px solid rgba(96,165,250,.3)", borderRadius: 18, padding: "32px 22px", cursor: "pointer", transition: "all .3s", display: "flex", flexDirection: "column", alignItems: "center", gap: 14, textAlign: "center", fontFamily: "'Vazirmatn',Tahoma,sans-serif" }} onMouseEnter={e => { (e.currentTarget as HTMLElement).style.transform = "translateY(-6px)"; (e.currentTarget as HTMLElement).style.borderColor = "rgba(96,165,250,.7)"; (e.currentTarget as HTMLElement).style.boxShadow = "0 12px 35px rgba(96,165,250,.2)"; }} onMouseLeave={e => { (e.currentTarget as HTMLElement).style.transform = "translateY(0)"; (e.currentTarget as HTMLElement).style.borderColor = "rgba(96,165,250,.3)"; (e.currentTarget as HTMLElement).style.boxShadow = "none"; }}>
            <div style={{ width: 56, height: 56, background: "rgba(96,165,250,.15)", border: "1px solid rgba(96,165,250,.3)", borderRadius: 14, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 28 }}>🏦</div>
            <div><div style={{ color: "#93c5fd", fontWeight: 800, fontSize: 16 }}>درخواست سفته از خزانه</div><div style={{ color: "#5a7a9a", fontSize: 12, marginTop: 4 }}>ثبت درخواست تأمین سفته از خزانه‌داری</div></div>
          </button>
          <button onClick={() => setPage("safte" as Page)} style={{ background: "linear-gradient(145deg,rgba(15,35,71,.9),rgba(10,22,40,.95))", border: "2px solid rgba(201,168,76,.3)", borderRadius: 18, padding: "32px 22px", cursor: "pointer", transition: "all .3s", display: "flex", flexDirection: "column", alignItems: "center", gap: 14, textAlign: "center", fontFamily: "'Vazirmatn',Tahoma,sans-serif" }} onMouseEnter={e => { (e.currentTarget as HTMLElement).style.transform = "translateY(-6px)"; (e.currentTarget as HTMLElement).style.borderColor = "rgba(201,168,76,.7)"; (e.currentTarget as HTMLElement).style.boxShadow = "0 12px 35px rgba(201,168,76,.2)"; }} onMouseLeave={e => { (e.currentTarget as HTMLElement).style.transform = "translateY(0)"; (e.currentTarget as HTMLElement).style.borderColor = "rgba(201,168,76,.3)"; (e.currentTarget as HTMLElement).style.boxShadow = "none"; }}>
            <div style={{ width: 56, height: 56, background: "rgba(201,168,76,.15)", border: "1px solid rgba(201,168,76,.3)", borderRadius: 14, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 28 }}>💰</div>
            <div><div style={{ color: "#f0d98a", fontWeight: 800, fontSize: 16 }}>فروش سفته به مشتری</div><div style={{ color: "#5a7a9a", fontSize: 12, marginTop: 4 }}>فروش سفته از موجودی صندوق به مشتری</div></div>
          </button>
        </div>
      </div>
    );
  }

  // حالت درخواست از خزانه
  const allItems = [
    ...safteRows.map(r => ({ id: r.id, label: r.label, stock: r.stock || 0, value: r.value })),
  ];

  const handleAddNew = () => {
    if (!newSafteValue || toN(newSafteValue) <= 0) return;
    const val = toN(newSafteValue);
    const exists = allItems.find(i => i.value === val);
    if (exists) { alert("این مبلغ سفته قبلاً وجود دارد"); return; }
    const label = fmtR(val) + " ریالی";
    const newType: SafteType = { id: Date.now(), label, value: val };
    const updatedTypes = [...safteTypes, newType];
    saveSafteTypes(updatedTypes);
    const newRow: SafteRow = { id: newType.id, label, value: val, stock: 0, jeldList: [], activeJeldId: null };
    const updatedRows = [...safteRows, newRow];
    saveSafte(updatedRows);
    setReqQtys(p => ({ ...p, [newType.id]: newSafteQty }));
    setNewSafteValue(""); setNewSafteQty("");
    // Force re-render
    window.location.reload();
  };

  const reqItems = allItems.filter(i => toN(reqQtys[i.id] || "") > 0);

  const handlePrint = () => {
    if (reqItems.length === 0) { alert("لطفاً تعداد برگ درخواستی را وارد کنید"); return; }
    onPrint({ items: allItems.map(i => ({ ...i, reqQty: toN(reqQtys[i.id] || "") })).filter(i => i.reqQty > 0), branchName: stg.branchName, bankName: stg.bankName, logo: stg.logo, branchCode: stg.branchCode });
    setTimeout(() => window.print(), 200);
  };

  return (
    <div className="page-section">
      <div style={{ display: "flex", alignItems: "center", gap: 12, marginBottom: 28 }}>
        <button onClick={() => setMode("")} style={{ width: 42, height: 42, background: "rgba(255,255,255,.06)", border: "1px solid rgba(201,168,76,.25)", borderRadius: 10, cursor: "pointer", display: "flex", alignItems: "center", justifyContent: "center", fontSize: 20, color: "#c9a84c", fontFamily: "'Vazirmatn',Tahoma,sans-serif" }}>→</button>
        <div style={{ width: 42, height: 42, background: "linear-gradient(135deg,#60a5fa,#2563eb)", borderRadius: 10, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 22 }}>🏦</div>
        <div><h2 style={{ color: "#f0d98a", fontSize: 22, fontWeight: 800 }}>درخواست سفته از خزانه</h2><p style={{ color: "#5a7a9a", fontSize: 12 }}>ثبت درخواست تأمین سفته از خزانه‌داری</p></div>
      </div>

      {/* جدول سفته‌های موجود */}
      <div style={{ background: "rgba(10,22,40,.7)", border: "1px solid rgba(201,168,76,.2)", borderRadius: 16, overflow: "hidden", marginBottom: 20 }}>
        <div style={{ background: "linear-gradient(90deg,rgba(201,168,76,.2),rgba(201,168,76,.05))", borderBottom: "1px solid rgba(201,168,76,.2)", padding: "14px 20px", color: "#f0d98a", fontWeight: 800, fontSize: 15 }}>📋 سفته‌های موجود در صندوق</div>
        <div style={{ overflowX: "auto" }}>
          <table className="cash-table">
            <thead><tr><th style={{ minWidth: 150 }}>مبلغ سفته</th><th style={{ width: 130 }}>تعداد برگ موجود</th><th style={{ width: 150 }}>تعداد برگ درخواستی از خزانه</th></tr></thead>
            <tbody>
              {allItems.length === 0 ? <tr><td colSpan={3} style={{ textAlign: "center", color: "#5a7a9a", padding: 32 }}>سفته‌ای در صندوق ثبت نشده</td></tr> : allItems.map(item => (
                <tr key={item.id} className="r-note">
                  <td style={{ color: "#c9a84c", fontWeight: 700 }}>{item.label}</td>
                  <td style={{ color: item.stock > 0 ? "#86efac" : "#f87171", fontWeight: 700 }}>{fmtR(item.stock)} برگ</td>
                  <td><input type="number" value={reqQtys[item.id] || ""} onChange={e => setReqQtys(p => ({ ...p, [item.id]: e.target.value }))} placeholder="تعداد" style={{ background: "rgba(255,255,255,.09)", border: "1px solid rgba(96,165,250,.3)", borderRadius: 6, color: "#e8d5a3", padding: "8px 12px", width: 100, textAlign: "center", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 13 }} /></td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      </div>

      {/* اضافه کردن سفته جدید */}
      <div style={{ background: "rgba(10,22,40,.7)", border: "1px solid rgba(5,150,105,.25)", borderRadius: 16, padding: 20, marginBottom: 24 }}>
        <div style={{ color: "#86efac", fontWeight: 700, fontSize: 14, marginBottom: 14 }}>➕ درخواست سفته جدید (مبلغی که در لیست نیست)</div>
        <div style={{ display: "flex", gap: 10, alignItems: "flex-end", flexWrap: "wrap" }}>
          <div style={{ display: "flex", flexDirection: "column", gap: 4 }}>
            <label style={{ color: "#9bb5d4", fontSize: 11 }}>مبلغ سفته (ریال)</label>
            <input type="text" value={newSafteValue ? fmtR(toN(newSafteValue)) : ""} onChange={e => setNewSafteValue(String(toN(e.target.value.replace(/[^0-9۰-۹٠-٩]/g, ""))))} placeholder="مثال: ۱۰۰,۰۰۰" dir="ltr" style={{ background: "rgba(255,255,255,.08)", border: "1px solid rgba(5,150,105,.3)", borderRadius: 8, color: "#e8d5a3", padding: "10px 14px", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 13, textAlign: "center", width: 160 }} />
          </div>
          <div style={{ display: "flex", flexDirection: "column", gap: 4 }}>
            <label style={{ color: "#9bb5d4", fontSize: 11 }}>تعداد برگ درخواستی</label>
            <input type="number" value={newSafteQty} onChange={e => setNewSafteQty(e.target.value)} placeholder="تعداد" style={{ background: "rgba(255,255,255,.08)", border: "1px solid rgba(5,150,105,.3)", borderRadius: 8, color: "#e8d5a3", padding: "10px 14px", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 13, textAlign: "center", width: 100 }} />
          </div>
          <button onClick={handleAddNew} style={{ background: "linear-gradient(135deg,#059669,#047857)", color: "#fff", border: "none", borderRadius: 8, padding: "10px 24px", cursor: "pointer", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 13, fontWeight: 700, whiteSpace: "nowrap" }}>✔ افزودن</button>
        </div>
      </div>

      {/* دکمه چاپ */}
      <button onClick={handlePrint} style={{ width: "100%", maxWidth: 500, background: reqItems.length > 0 ? "linear-gradient(135deg,#059669,#047857)" : "rgba(255,255,255,.05)", color: reqItems.length > 0 ? "#fff" : "#5a7a9a", border: "none", borderRadius: 14, padding: "16px 28px", cursor: reqItems.length > 0 ? "pointer" : "not-allowed", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 16, fontWeight: 800, display: "flex", alignItems: "center", justifyContent: "center", gap: 10, boxShadow: reqItems.length > 0 ? "0 6px 20px rgba(5,150,105,.3)" : "none" }}>🖨️ چاپ نامه درخواست سفته از خزانه</button>
    </div>
  );
}

// ══════════════════════════════════════════════════════════════════════════════
// REQ EBTAL PAGE — درخواست ابطال لاشه چک
// ══════════════════════════════════════════════════════════════════════════════
function ReqEbtalPage({ onPrint }: { onPrint: (data: any) => void }) {
  const [mode, setMode] = useState<"" | "blank" | "filled">("");
  const [filledStep, setFilledStep] = useState<1 | 2>(1);
  const [nationalId, setNationalId] = useState("");
  const [name, setName] = useState("");
  const [accountNo, setAccountNo] = useState("");
  const [chequeCount, setChequeCount] = useState("");
  const [chequeNums, setChequeNums] = useState<string[]>(Array(20).fill(""));

  const updCheque = (idx: number, val: string) => setChequeNums(p => p.map((v, i) => i === idx ? val : v));

  const resetFilledForm = () => {
    setFilledStep(1);
    setNationalId("");
    setName("");
    setAccountNo("");
    setChequeCount("");
    setChequeNums(Array(20).fill(""));
  };

  const handleNationalIdCheck = () => {
    const normalized = String(toN(nationalId));
    if (!normalized) { alert("لطفاً کد ملی را وارد کنید"); return; }
    setNationalId(normalized);
    const c = findCustomer(normalized);
    if (c) {
      setName(c.name || "");
      setAccountNo(c.accountNo || "");
    }
    setFilledStep(2);
  };

  // انتخاب نوع
  if (mode === "") {
    return (
      <div className="page-section">
        <div style={{ display: "flex", alignItems: "center", gap: 12, marginBottom: 28 }}>
          <div style={{ width: 42, height: 42, background: "linear-gradient(135deg,#f87171,#dc2626)", borderRadius: 10, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 22 }}>❌</div>
          <div><h2 style={{ color: "#f0d98a", fontSize: 22, fontWeight: 800 }}>درخواست ابطال لاشه چک</h2><p style={{ color: "#5a7a9a", fontSize: 12 }}>انتخاب نوع فرم</p></div>
        </div>
        <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 20, maxWidth: 600 }}>
          <button onClick={() => { setMode("blank"); onPrint({ type: "blank", name: "", accountNo: "", chequeCount: "", chequeNums: Array(20).fill("") }); setTimeout(() => window.print(), 200); }} style={{ background: "linear-gradient(145deg,rgba(15,35,71,.9),rgba(10,22,40,.95))", border: "2px solid rgba(167,139,250,.3)", borderRadius: 18, padding: "32px 22px", cursor: "pointer", transition: "all .3s", display: "flex", flexDirection: "column", alignItems: "center", gap: 14, textAlign: "center", fontFamily: "'Vazirmatn',Tahoma,sans-serif" }} onMouseEnter={e => { (e.currentTarget as HTMLElement).style.transform = "translateY(-6px)"; (e.currentTarget as HTMLElement).style.borderColor = "rgba(167,139,250,.7)"; }} onMouseLeave={e => { (e.currentTarget as HTMLElement).style.transform = "translateY(0)"; (e.currentTarget as HTMLElement).style.borderColor = "rgba(167,139,250,.3)"; }}>
            <div style={{ width: 56, height: 56, background: "rgba(167,139,250,.15)", border: "1px solid rgba(167,139,250,.3)", borderRadius: 14, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 28 }}>📄</div>
            <div><div style={{ color: "#a78bfa", fontWeight: 800, fontSize: 16 }}>فرم خام</div><div style={{ color: "#5a7a9a", fontSize: 12, marginTop: 4 }}>چاپ فرم خالی برای تکمیل دستی</div></div>
          </button>
          <button onClick={() => setMode("filled")} style={{ background: "linear-gradient(145deg,rgba(15,35,71,.9),rgba(10,22,40,.95))", border: "2px solid rgba(5,150,105,.3)", borderRadius: 18, padding: "32px 22px", cursor: "pointer", transition: "all .3s", display: "flex", flexDirection: "column", alignItems: "center", gap: 14, textAlign: "center", fontFamily: "'Vazirmatn',Tahoma,sans-serif" }} onMouseEnter={e => { (e.currentTarget as HTMLElement).style.transform = "translateY(-6px)"; (e.currentTarget as HTMLElement).style.borderColor = "rgba(5,150,105,.7)"; }} onMouseLeave={e => { (e.currentTarget as HTMLElement).style.transform = "translateY(0)"; (e.currentTarget as HTMLElement).style.borderColor = "rgba(5,150,105,.3)"; }}>
            <div style={{ width: 56, height: 56, background: "rgba(5,150,105,.15)", border: "1px solid rgba(5,150,105,.3)", borderRadius: 14, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 28 }}>📝</div>
            <div><div style={{ color: "#34d399", fontWeight: 800, fontSize: 16 }}>فرم چاپی</div><div style={{ color: "#5a7a9a", fontSize: 12, marginTop: 4 }}>وارد کردن اطلاعات و چاپ فرم تکمیل‌شده</div></div>
          </button>
        </div>
      </div>
    );
  }

  // فرم چاپی — مرحله‌ای
  return (
    <div className="page-section">
      <div style={{ display: "flex", alignItems: "center", gap: 12, marginBottom: 28 }}>
        <button onClick={() => { if (filledStep === 1) setMode(""); else resetFilledForm(); }} style={{ width: 42, height: 42, background: "rgba(255,255,255,.06)", border: "1px solid rgba(201,168,76,.25)", borderRadius: 10, cursor: "pointer", display: "flex", alignItems: "center", justifyContent: "center", fontSize: 20, color: "#c9a84c", fontFamily: "'Vazirmatn',Tahoma,sans-serif" }}>→</button>
        <div style={{ width: 42, height: 42, background: "linear-gradient(135deg,#f87171,#dc2626)", borderRadius: 10, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 22 }}>📝</div>
        <div><h2 style={{ color: "#f0d98a", fontSize: 22, fontWeight: 800 }}>فرم چاپی ابطال برگ چک</h2><p style={{ color: "#5a7a9a", fontSize: 12 }}>{filledStep === 1 ? "ابتدا کد ملی را وارد کنید" : "اطلاعات را بررسی و تکمیل کنید"}</p></div>
      </div>

      <div style={{ maxWidth: 600, margin: "0 auto" }}>
        {filledStep === 1 ? (
          <div style={{ background: "rgba(10,22,40,.7)", border: "2px solid rgba(201,168,76,.3)", borderRadius: 16, padding: 22 }}>
            <div style={{ display: "flex", flexDirection: "column", gap: 8, marginBottom: 14 }}>
              <label style={{ color: "#9bb5d4", fontSize: 12, fontWeight: 700 }}>کد ملی مشتری</label>
              <input type="text" value={nationalId} onChange={e => setNationalId(normalizeNationalId(e.target.value))} placeholder="۰۱۲۳۴۵۶۷۸۹" dir="ltr" inputMode="numeric" maxLength={10} style={{ background: "rgba(255,255,255,.08)", border: "1px solid rgba(201,168,76,.25)", borderRadius: 10, color: "#e8d5a3", padding: "12px 16px", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 16, textAlign: "center" }} />
            </div>
            <div style={{ color: "#5a7a9a", fontSize: 12, lineHeight: 1.9, marginBottom: 16 }}>اگر این مشتری در بخش مشتریان ثبت شده باشد، نام و شماره حساب در مرحله بعد به‌صورت خودکار پر می‌شود.</div>
            <button onClick={handleNationalIdCheck} className="action-btn btn-enter" style={{ width: "100%", justifyContent: "center", padding: "14px 24px", fontSize: 14 }}>بررسی و ادامه</button>
          </div>
        ) : (
          <>
            <div style={{ background: "rgba(10,22,40,.7)", border: "2px solid rgba(201,168,76,.3)", borderRadius: 16, padding: 20, marginBottom: 20 }}>
              <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr 1fr", gap: 14, marginBottom: 16 }}>
                <div style={{ display: "flex", flexDirection: "column", gap: 5 }}>
                  <label style={{ color: "#9bb5d4", fontSize: 11, fontWeight: 600 }}>کد ملی</label>
                  <input type="text" value={nationalId} readOnly dir="ltr" style={{ background: "rgba(255,255,255,.04)", border: "1px solid rgba(201,168,76,.2)", borderRadius: 8, color: "#e8d5a3", padding: "10px 14px", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 13, textAlign: "center" }} />
                </div>
                <div style={{ display: "flex", flexDirection: "column", gap: 5 }}>
                  <label style={{ color: "#9bb5d4", fontSize: 11, fontWeight: 600 }}>نام و نام خانوادگی</label>
                  <input type="text" value={name} onChange={e => setName(e.target.value)} style={{ background: "rgba(255,255,255,.08)", border: "1px solid rgba(201,168,76,.25)", borderRadius: 8, color: "#e8d5a3", padding: "10px 14px", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 13 }} />
                </div>
                <div style={{ display: "flex", flexDirection: "column", gap: 5 }}>
                  <label style={{ color: "#9bb5d4", fontSize: 11, fontWeight: 600 }}>شماره حساب</label>
                  <input type="text" value={accountNo} onChange={e => setAccountNo(e.target.value)} dir="ltr" style={{ background: "rgba(255,255,255,.08)", border: "1px solid rgba(201,168,76,.25)", borderRadius: 8, color: "#e8d5a3", padding: "10px 14px", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 13, textAlign: "center" }} />
                </div>
                <div style={{ display: "flex", flexDirection: "column", gap: 5 }}>
                  <label style={{ color: "#9bb5d4", fontSize: 11, fontWeight: 600 }}>تعداد برگ</label>
                  <input type="number" value={chequeCount} onChange={e => setChequeCount(e.target.value)} style={{ background: "rgba(255,255,255,.08)", border: "1px solid rgba(201,168,76,.25)", borderRadius: 8, color: "#e8d5a3", padding: "10px 14px", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 13, textAlign: "center" }} />
                </div>
              </div>
              <div style={{ color: "#f0d98a", fontWeight: 700, fontSize: 13, marginBottom: 10 }}>شماره چک‌ها</div>
              <div style={{ display: "grid", gridTemplateColumns: "repeat(4,1fr)", gap: 8 }}>
                {chequeNums.map((v, i) => (
                  <div key={i} style={{ display: "flex", alignItems: "center", gap: 4 }}>
                    <span style={{ color: "#5a7a9a", fontSize: 10, minWidth: 16 }}>{i + 1}</span>
                    <input type="text" value={v} onChange={e => updCheque(i, e.target.value)} dir="ltr" placeholder="—" style={{ background: "rgba(255,255,255,.07)", border: "1px solid rgba(201,168,76,.2)", borderRadius: 6, color: "#e8d5a3", padding: "6px 8px", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 12, textAlign: "center", width: "100%" }} />
                  </div>
                ))}
              </div>
            </div>

            <button onClick={() => { onPrint({ type: "filled", name, nationalId, accountNo, chequeCount, chequeNums }); setTimeout(() => window.print(), 200); }} style={{ width: "100%", background: "linear-gradient(135deg,#059669,#047857)", color: "#fff", border: "none", borderRadius: 14, padding: "16px 28px", cursor: "pointer", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 16, fontWeight: 800, display: "flex", alignItems: "center", justifyContent: "center", gap: 10, boxShadow: "0 6px 20px rgba(5,150,105,.3)" }}>🖨️ چاپ فرم ابطال چک</button>
          </>
        )}
      </div>
    </div>
  );
}

// ══════════════════════════════════════════════════════════════════════════════
// SAHME ERS PAGE — سهم ارث
// ══════════════════════════════════════════════════════════════════════════════
function SahmeErsPage({ onPrintSanad, onPrintErs }: { onPrintSanad: (data: any) => void; onPrintErs: (data: any) => void }) {
  const stg: Settings = load(SETTINGS_KEY, defaultSettings);
  const [ersStep, setErsStep] = useState<1 | 2>(1);
  const [showPrintOptions, setShowPrintOptions] = useState(false);
  const [nationalId, setNationalId] = useState("");
  const [name, setName] = useState("");
  const [gender, setGender] = useState("مرد");
  const [nationality, setNationality] = useState("ایرانی");
  const [deathDate, setDeathDate] = useState("");
  const [taxReceiptNo, setTaxReceiptNo] = useState("");
  const [accounts, setAccounts] = useState<{ accountNo: string; balanceDeath: string; balanceClose: string; balanceAfter: string }[]>([]);
  const [heirs, setHeirs] = useState<{ name: string; nationalId: string; degree: "طبقه اول" | "طبقه دوم" | "طبقه سوم" | "فاقد طبقه"; relation: string; accountNo: string; shareRatio: string }[]>([]);

  const fieldStyle: React.CSSProperties = { background: "rgba(255,255,255,.08)", border: "1px solid rgba(201,168,76,.25)", borderRadius: 8, color: "#e8d5a3", padding: "10px 14px", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 13, width: "100%" };

  const addAccount = () => setAccounts(p => [...p, { accountNo: "", balanceDeath: "", balanceClose: "", balanceAfter: "" }]);
  const updAccount = (idx: number, k: string, v: string) => setAccounts(p => p.map((a, i) => i === idx ? { ...a, [k]: v } : a));
  const removeAccount = (idx: number) => setAccounts(p => p.filter((_, i) => i !== idx));
  const totalClosedBalance = accounts.reduce((sum, acc) => sum + toN(acc.balanceAfter), 0);

  const relationOptions: Record<"طبقه اول" | "طبقه دوم" | "طبقه سوم" | "فاقد طبقه", string[]> = {
    "طبقه اول": ["پدر", "مادر", "فرزند پسر", "فرزند دختر", "فرزندانِ فرزندان"],
    "طبقه دوم": ["برادر", "خواهر", "پدربزرگ", "مادربزرگ", "فرزندان برادر و خواهر"],
    "طبقه سوم": ["عمه", "خاله", "دایی", "عمو", "فرزندان آن‌ها"],
    "فاقد طبقه": ["همسر (شوهر)", "همسر زن"],
  };

  const addHeir = () => setHeirs(p => [...p, { name: "", nationalId: "", degree: "طبقه اول", relation: "پدر", accountNo: "", shareRatio: "" }]);
  const updHeir = (idx: number, k: string, v: string) => {
    setHeirs(p => p.map((h, i) => {
      if (i !== idx) return h;
      if (k === "degree") {
        const degree = v as "طبقه اول" | "طبقه دوم" | "طبقه سوم" | "فاقد طبقه";
        return { ...h, degree, relation: relationOptions[degree][0] };
      }
      return { ...h, [k]: v };
    }));
  };
  const removeHeir = (idx: number) => setHeirs(p => p.filter((_, i) => i !== idx));

  const handleSanad = (idx: number) => {
    const acc = accounts[idx];
    const absMablagh = toN(acc.balanceAfter);
    const balanceCloseNum = toN(acc.balanceClose);
    if (absMablagh <= 0) { alert("مبلغ بعد از بستن وارد نشده"); return; }
    onPrintSanad({
      row: { nameSarfasl: `حساب متوفی`, codeSarfasl: acc.accountNo, codeSibaei: "", mablagh: String(absMablagh) },
      isPositive: true,
      absMablagh,
      type: "sarfasl",
      counterName: "واسط بین سیبا و سایما",
      counterCode: "12150106",
      counterSibaei: "dc07",
      accountNo: "",
      accountName: "",
      desc: `بستن حساب متوفی ${name} (${nationalId}) جهت انجام عملیات پرداخت به وراث — حساب ${acc.accountNo} — مانده زمان بستن سپرده: ${fmtR(balanceCloseNum)} ریال — مانده بعد از بستن: ${fmtR(absMablagh)} ریال`,
      debtorMode: "inheritance",
      deceasedAccountNo: acc.accountNo,
      balanceClose: balanceCloseNum,
      balanceAfter: absMablagh,
    });
    setTimeout(() => window.print(), 300);
  };

  const docs = [
    "اصل کارت ملی و شناسنامه متوفی",
    "برگه انحصار وراثت",
    "گواهی فوت",
    "برگه پرداخت مالیات",
    "ارائه دفترچه، کارت، اوراق سپرده",
    "کپی کارت ملی ورثه",
    "وکالت‌نامه نماینده وراث",
    "تسویه بدهی‌های بانک ملی",
  ];

  return (
    <div className="page-section">
      <div style={{ display: "flex", alignItems: "center", gap: 12, marginBottom: 28 }}>
        <div style={{ width: 42, height: 42, background: "linear-gradient(135deg,#a78bfa,#7c3aed)", borderRadius: 10, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 22 }}>📜</div>
        <div><h2 style={{ color: "#f0d98a", fontSize: 22, fontWeight: 800 }}>سهم ارث</h2><p style={{ color: "#5a7a9a", fontSize: 12 }}>مدیریت حساب‌های متوفی و پرداخت سهم‌الارث</p></div>
      </div>

      {/* لیست مدارک */}
      <div style={{ background: "rgba(10,22,40,.7)", border: "1px solid rgba(167,139,250,.25)", borderRadius: 16, padding: 20, marginBottom: 20 }}>
        <div style={{ color: "#a78bfa", fontWeight: 800, fontSize: 15, marginBottom: 14, display: "flex", alignItems: "center", gap: 8 }}>📋 لیست مدارک مورد نیاز</div>
        <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 8 }}>
          {docs.map((doc, i) => (
            <div key={i} style={{ display: "flex", alignItems: "center", gap: 8, background: "rgba(255,255,255,.04)", borderRadius: 8, padding: "8px 12px" }}>
              <span style={{ color: "#a78bfa", fontSize: 14 }}>☐</span>
              <span style={{ color: "#e8d5a3", fontSize: 12 }}>{doc}</span>
            </div>
          ))}
        </div>
      </div>

      {/* مشخصات متوفی */}
      <div style={{ background: "rgba(10,22,40,.7)", border: "2px solid rgba(220,38,38,.25)", borderRadius: 16, padding: 20, marginBottom: 20 }}>
        <div style={{ color: "#f87171", fontWeight: 800, fontSize: 15, marginBottom: 14, display: "flex", alignItems: "center", gap: 8 }}>👤 مشخصات متوفی</div>
        <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr 1fr 1fr 1fr", gap: 12 }}>
          <div style={{ display: "flex", flexDirection: "column", gap: 4 }}>
            <label style={{ color: "#9bb5d4", fontSize: 11 }}>کد ملی</label>
            <input type="text" value={nationalId} onChange={e => setNationalId(normalizeNationalId(e.target.value))} dir="ltr" inputMode="numeric" maxLength={10} placeholder="۰۱۲۳۴۵۶۷۸۹" style={{ ...fieldStyle, textAlign: "center" }} />
          </div>
          <div style={{ display: "flex", flexDirection: "column", gap: 4 }}>
            <label style={{ color: "#9bb5d4", fontSize: 11 }}>نام و نام خانوادگی</label>
            <input type="text" value={name} onChange={e => setName(e.target.value)} style={fieldStyle} />
          </div>
          <div style={{ display: "flex", flexDirection: "column", gap: 4 }}>
            <label style={{ color: "#9bb5d4", fontSize: 11 }}>جنسیت</label>
            <select value={gender} onChange={e => setGender(e.target.value)} style={{ ...fieldStyle, cursor: "pointer", background: "rgba(15,35,71,.9)" }}><option value="مرد">مرد</option><option value="زن">زن</option></select>
          </div>
          <div style={{ display: "flex", flexDirection: "column", gap: 4 }}>
            <label style={{ color: "#9bb5d4", fontSize: 11 }}>تابعیت</label>
            <input type="text" value={nationality} onChange={e => setNationality(e.target.value)} style={fieldStyle} />
          </div>
          <div style={{ display: "flex", flexDirection: "column", gap: 4 }}>
            <label style={{ color: "#9bb5d4", fontSize: 11 }}>تاریخ فوت</label>
            <input type="text" value={deathDate} onChange={e => setDeathDate(formatDateTyping(e.target.value))} placeholder="مثال: ۱۴۰۳/۰۶/۱۵" style={fieldStyle} />
          </div>
        </div>
      </div>

      {/* اطلاعات حساب‌های مرحومه */}
      <div style={{ background: "rgba(10,22,40,.7)", border: "2px solid rgba(201,168,76,.3)", borderRadius: 16, overflow: "hidden", marginBottom: 20 }}>
        <div style={{ background: "linear-gradient(90deg,rgba(201,168,76,.2),rgba(201,168,76,.05))", borderBottom: "1px solid rgba(201,168,76,.2)", padding: "14px 20px", display: "flex", justifyContent: "space-between", alignItems: "center" }}>
          <div style={{ color: "#f0d98a", fontWeight: 800, fontSize: 15 }}>🏦 اطلاعات حساب‌های مرحومه</div>
          <span style={{ color: "#5a7a9a", fontSize: 11 }}>{accounts.length} حساب</span>
        </div>
        <div style={{ overflowX: "auto" }}>
          <table className="cash-table">
            <thead>
              <tr>
                <th style={{ width: 40 }}>#</th>
                <th style={{ minWidth: 140 }}>شماره حساب</th>
                <th style={{ minWidth: 150 }}>مانده تا تاریخ فوت (ریال)</th>
                <th style={{ minWidth: 150 }}>مانده زمان بستن (ریال)</th>
                <th style={{ minWidth: 160 }}>مانده بعد از بستن عملیات (ریال)</th>
                <th style={{ width: 120 }}>عملیات</th>
              </tr>
            </thead>
            <tbody>
              {accounts.length === 0 ? (
                <tr><td colSpan={6} style={{ textAlign: "center", color: "#5a7a9a", padding: 32, fontSize: 13 }}>حسابی ثبت نشده — دکمه «افزودن حساب» را بزنید</td></tr>
              ) : <>
                {accounts.map((acc, idx) => (
                  <tr key={idx} className="r-note">
                    <td style={{ color: "#5a7a9a" }}>{idx + 1}</td>
                    <td><input type="text" value={acc.accountNo} onChange={e => updAccount(idx, "accountNo", e.target.value)} dir="ltr" placeholder="شماره حساب" style={{ background: "rgba(255,255,255,.08)", border: "1px solid rgba(201,168,76,.2)", borderRadius: 6, color: "#e8d5a3", padding: "6px 10px", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 12, width: 120, textAlign: "center" }} /></td>
                    <td><input type="text" value={toN(acc.balanceDeath) > 0 ? fmtR(toN(acc.balanceDeath)) : acc.balanceDeath} onChange={e => updAccount(idx, "balanceDeath", String(toN(e.target.value.replace(/[^0-9۰-۹٠-٩]/g, ""))))} dir="ltr" placeholder="مانده" style={{ background: "rgba(255,255,255,.08)", border: "1px solid rgba(201,168,76,.2)", borderRadius: 6, color: "#e8d5a3", padding: "6px 10px", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 12, width: 120, textAlign: "center" }} /></td>
                    <td><input type="text" value={toN(acc.balanceClose) > 0 ? fmtR(toN(acc.balanceClose)) : acc.balanceClose} onChange={e => updAccount(idx, "balanceClose", String(toN(e.target.value.replace(/[^0-9۰-۹٠-٩]/g, ""))))} dir="ltr" placeholder="مانده" style={{ background: "rgba(255,255,255,.08)", border: "1px solid rgba(201,168,76,.2)", borderRadius: 6, color: "#e8d5a3", padding: "6px 10px", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 12, width: 120, textAlign: "center" }} /></td>
                    <td><input type="text" value={toN(acc.balanceAfter) > 0 ? fmtR(toN(acc.balanceAfter)) : acc.balanceAfter} onChange={e => updAccount(idx, "balanceAfter", String(toN(e.target.value.replace(/[^0-9۰-۹٠-٩]/g, ""))))} dir="ltr" placeholder="مانده" style={{ background: "rgba(255,255,255,.08)", border: "1px solid rgba(96,165,250,.3)", borderRadius: 6, color: "#86efac", padding: "6px 10px", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 12, width: 130, textAlign: "center", fontWeight: 700 }} /></td>
                    <td>
                      <div style={{ display: "flex", gap: 4 }}>
                        <button onClick={() => handleSanad(idx)} style={{ background: "linear-gradient(135deg,#2563eb,#1d4ed8)", color: "#fff", border: "none", borderRadius: 6, padding: "5px 10px", cursor: "pointer", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 10, fontWeight: 700, whiteSpace: "nowrap" }}>📋 صدور سند</button>
                        <button onClick={() => removeAccount(idx)} style={{ background: "rgba(220,38,38,.15)", border: "1px solid rgba(220,38,38,.2)", color: "#f87171", borderRadius: 6, padding: "5px 8px", cursor: "pointer", fontSize: 11 }}>×</button>
                      </div>
                    </td>
                  </tr>
                ))}
                <tr className="grand-row">
                  <td colSpan={4} style={{ textAlign: "right", paddingRight: 20 }}>💰 جمع کل حساب‌های بسته شده</td>
                  <td style={{ color: "#f0d98a", fontWeight: 800 }}>{totalClosedBalance > 0 ? fmtR(totalClosedBalance) + " ریال" : "—"}</td>
                  <td></td>
                </tr>
              </>}
            </tbody>
          </table>
        </div>
        <div style={{ padding: "12px 20px", borderTop: "1px solid rgba(255,255,255,.05)" }}>
          <button onClick={addAccount} className="action-btn btn-enter" style={{ padding: "10px 20px" }}>➕ افزودن حساب</button>
        </div>
      </div>

      {/* اطلاعات وراث */}
      <div style={{ background: "rgba(10,22,40,.7)", border: "2px solid rgba(96,165,250,.3)", borderRadius: 16, overflow: "hidden", marginBottom: 20 }}>
        <div style={{ background: "linear-gradient(90deg,rgba(96,165,250,.2),rgba(96,165,250,.05))", borderBottom: "1px solid rgba(96,165,250,.2)", padding: "14px 20px", display: "flex", justifyContent: "space-between", alignItems: "center" }}>
          <div style={{ color: "#93c5fd", fontWeight: 800, fontSize: 15 }}>👨‍👩‍👧‍👦 اطلاعات وراث</div>
          <span style={{ color: "#5a7a9a", fontSize: 11 }}>{heirs.length} وارث</span>
        </div>
        <div style={{ overflowX: "auto" }}>
          <table className="cash-table">
            <thead>
              <tr>
                <th style={{ width: 40 }}>#</th>
                <th style={{ minWidth: 170 }}>نام و نام خانوادگی</th>
                <th style={{ minWidth: 120 }}>کد ملی</th>
                <th style={{ minWidth: 120 }}>نوع طبقه نسبتی</th>
                <th style={{ minWidth: 140 }}>نسبت با متوفی</th>
                <th style={{ minWidth: 150 }}>شماره حساب جهت واریز ارثیه</th>
                <th style={{ width: 70 }}>حذف</th>
              </tr>
            </thead>
            <tbody>
              {heirs.length === 0 ? (
                <tr><td colSpan={7} style={{ textAlign: "center", color: "#5a7a9a", padding: 32, fontSize: 13 }}>وارثی ثبت نشده — دکمه «افزودن وارث» را بزنید</td></tr>
              ) : heirs.map((heir, idx) => (
                <tr key={idx} className={idx % 2 === 0 ? "r-note" : "r-ic"}>
                  <td style={{ color: "#5a7a9a" }}>{idx + 1}</td>
                  <td><input type="text" value={heir.name} onChange={e => updHeir(idx, "name", e.target.value)} style={{ background: "rgba(255,255,255,.08)", border: "1px solid rgba(201,168,76,.2)", borderRadius: 6, color: "#e8d5a3", padding: "6px 10px", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 12, width: "100%" }} /></td>
                  <td><input type="text" value={heir.nationalId} onChange={e => updHeir(idx, "nationalId", normalizeNationalId(e.target.value))} dir="ltr" inputMode="numeric" maxLength={10} style={{ background: "rgba(255,255,255,.08)", border: "1px solid rgba(201,168,76,.2)", borderRadius: 6, color: "#e8d5a3", padding: "6px 10px", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 12, width: 110, textAlign: "center" }} /></td>
                  <td><select value={heir.degree} onChange={e => updHeir(idx, "degree", e.target.value)} style={{ background: "rgba(15,35,71,.9)", border: "1px solid rgba(201,168,76,.25)", borderRadius: 6, color: "#e8d5a3", padding: "6px 10px", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 12, width: 110, cursor: "pointer" }}><option value="طبقه اول">طبقه اول</option><option value="طبقه دوم">طبقه دوم</option><option value="طبقه سوم">طبقه سوم</option><option value="فاقد طبقه">فاقد طبقه</option></select></td>
                  <td><select value={heir.relation} onChange={e => updHeir(idx, "relation", e.target.value)} style={{ background: "rgba(15,35,71,.9)", border: "1px solid rgba(201,168,76,.25)", borderRadius: 6, color: "#e8d5a3", padding: "6px 10px", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 12, width: 150, cursor: "pointer" }}>{relationOptions[heir.degree].map((opt) => <option key={opt} value={opt}>{opt}</option>)}</select></td>
                  <td><input type="text" value={heir.accountNo} onChange={e => updHeir(idx, "accountNo", e.target.value)} dir="ltr" placeholder="شماره حساب" style={{ background: "rgba(255,255,255,.08)", border: "1px solid rgba(96,165,250,.2)", borderRadius: 6, color: "#e8d5a3", padding: "6px 10px", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 12, width: 140, textAlign: "center" }} /></td>
                  <td><button onClick={() => removeHeir(idx)} style={{ background: "rgba(220,38,38,.15)", border: "1px solid rgba(220,38,38,.2)", color: "#f87171", borderRadius: 6, padding: "5px 8px", cursor: "pointer", fontSize: 11 }}>×</button></td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
        <div style={{ padding: "12px 20px", borderTop: "1px solid rgba(255,255,255,.05)" }}>
          <button onClick={addHeir} className="action-btn btn-enter" style={{ padding: "10px 20px" }}>➕ افزودن وارث</button>
        </div>
      </div>

      {/* دکمه ادامه عملیات */}
      {ersStep === 1 && heirs.length > 0 && accounts.length > 0 && (
        <button onClick={() => setErsStep(2)} style={{ width: "100%", background: "linear-gradient(135deg,#c9a84c,#a07830)", color: "#fff", border: "none", borderRadius: 14, padding: "16px 28px", cursor: "pointer", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 16, fontWeight: 800, display: "flex", alignItems: "center", justifyContent: "center", gap: 10, boxShadow: "0 6px 20px rgba(201,168,76,.3)", marginBottom: 20 }}>ادامه عملیات — بررسی و تعیین سهم ←</button>
      )}

      {/* مرحله ۲: بررسی و تعیین سهم */}
      {ersStep === 2 && (() => {
        const totalAmount = totalClosedBalance;
        const hasDescendants = heirs.some(h => ["فرزند پسر", "فرزند دختر", "فرزندانِ فرزندان"].includes(h.relation));
        const hasSiblingLike = heirs.some(h => ["برادر", "خواهر", "فرزندان برادر و خواهر"].includes(h.relation));

        const husbandHeirs = heirs.filter(h => h.relation === "همسر (شوهر)");
        const wifeHeirs = heirs.filter(h => h.relation === "همسر زن");
        const motherHeirs = heirs.filter(h => h.relation === "مادر");
        const fatherHeirs = heirs.filter(h => h.relation === "پدر");
        const sons = heirs.filter(h => h.relation === "فرزند پسر");
        const daughters = heirs.filter(h => h.relation === "فرزند دختر");

        const husbandPool = husbandHeirs.length > 0 ? totalAmount * (hasDescendants ? 1 / 4 : 1 / 2) : 0;
        const husbandEach = husbandHeirs.length > 0 ? husbandPool / husbandHeirs.length : 0;
        const wifePool = wifeHeirs.length > 0 ? totalAmount * (hasDescendants ? 1 / 8 : 1 / 4) : 0;
        const wifeEach = wifeHeirs.length > 0 ? wifePool / wifeHeirs.length : 0;
        const spousePool = husbandPool + wifePool;

        const motherPool = motherHeirs.length > 0 ? totalAmount * ((hasDescendants || hasSiblingLike) ? 1 / 6 : 1 / 3) : 0;
        const motherEach = motherHeirs.length > 0 ? motherPool / motherHeirs.length : 0;

        let fatherPool = 0;
        if (fatherHeirs.length > 0) {
          fatherPool = hasDescendants ? totalAmount * (1 / 6) : Math.max(totalAmount - spousePool - motherPool, 0);
        }
        const fatherEach = fatherHeirs.length > 0 ? fatherPool / fatherHeirs.length : 0;

        const remainderForChildren = Math.max(totalAmount - spousePool - motherPool - fatherPool, 0);
        const childShareUnits = sons.length * 2 + daughters.length;
        const oneUnit = childShareUnits > 0 ? remainderForChildren / childShareUnits : 0;

        const computedHeirs = heirs.map((heir) => {
          let shareAmount = 0;
          let shareLabel = "—";
          if (heir.relation === "همسر (شوهر)") {
            shareAmount = husbandEach;
            shareLabel = hasDescendants ? "1/4" : "1/2";
            if (husbandHeirs.length > 1) shareLabel += ` ÷ ${husbandHeirs.length}`;
          } else if (heir.relation === "همسر زن") {
            shareAmount = wifeEach;
            shareLabel = hasDescendants ? "1/8" : "1/4";
            if (wifeHeirs.length > 1) shareLabel += ` ÷ ${wifeHeirs.length}`;
          } else if (heir.relation === "مادر") {
            shareAmount = motherEach;
            shareLabel = (hasDescendants || hasSiblingLike) ? "1/6" : "1/3";
          } else if (heir.relation === "پدر") {
            shareAmount = fatherEach;
            shareLabel = hasDescendants ? "1/6" : "باقی‌مانده";
          } else if (heir.relation === "فرزند پسر") {
            shareAmount = oneUnit * 2;
            shareLabel = childShareUnits > 0 ? `2 از ${childShareUnits} سهم` : "—";
          } else if (heir.relation === "فرزند دختر") {
            shareAmount = oneUnit;
            shareLabel = childShareUnits > 0 ? `1 از ${childShareUnits} سهم` : "—";
          }
          const percent = totalAmount > 0 ? (shareAmount / totalAmount) * 100 : 0;
          return { ...heir, shareAmount: Math.round(shareAmount), sharePercent: percent, shareLabel };
        });

        const totalDistributed = computedHeirs.reduce((s, h) => s + h.shareAmount, 0);
        const remaining = Math.max(totalAmount - totalDistributed, 0);
        const totalDist = totalDistributed;
        const rows20 = Array.from({ length: 20 }, (_, i) => computedHeirs[i] || null);
        const accList = accounts.map((a) => a.accountNo).filter(Boolean).join(" — ");
        const effectiveDegree = heirs.some(h => h.degree === "طبقه اول") ? "طبقه اول" : heirs.some(h => h.degree === "طبقه دوم") ? "طبقه دوم" : heirs.some(h => h.degree === "طبقه سوم") ? "طبقه سوم" : "فاقد طبقه";
        const taxRate = effectiveDegree === "طبقه اول" ? 3 : effectiveDegree === "طبقه دوم" ? 6 : effectiveDegree === "طبقه سوم" ? 12 : 0;
        const taxAmount = Math.round(totalAmount * taxRate / 100);

        return (
          <div style={{ animation: "fadeIn .35s ease" }}>
            <div style={{ display: "flex", alignItems: "center", gap: 12, marginBottom: 20 }}>
              <button onClick={() => setErsStep(1)} style={{ width: 42, height: 42, background: "rgba(255,255,255,.06)", border: "1px solid rgba(201,168,76,.25)", borderRadius: 10, cursor: "pointer", display: "flex", alignItems: "center", justifyContent: "center", fontSize: 20, color: "#c9a84c", fontFamily: "'Vazirmatn',Tahoma,sans-serif" }}>→</button>
              <div style={{ width: 42, height: 42, background: "linear-gradient(135deg,#34d399,#059669)", borderRadius: 10, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 22 }}>✅</div>
              <div><h2 style={{ color: "#f0d98a", fontSize: 20, fontWeight: 800 }}>بررسی و تعیین سهم‌الارث</h2><p style={{ color: "#5a7a9a", fontSize: 12 }}>سهم وراث بر اساس فرمول قانونی محاسبه شد</p></div>
            </div>

            <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr 1fr", gap: 14, marginBottom: 20 }}>
              <div style={{ background: "rgba(255,255,255,.04)", borderRadius: 10, padding: "10px 14px" }}><span style={{ color: "#6a8aaa", fontSize: 12 }}>متوفی: </span><b style={{ color: "#e8d5a3" }}>{name}</b></div>
              <div style={{ background: "rgba(255,255,255,.04)", borderRadius: 10, padding: "10px 14px" }}><span style={{ color: "#6a8aaa", fontSize: 12 }}>کد ملی: </span><b style={{ color: "#93c5fd", direction: "ltr" }}>{nationalId}</b></div>
              <div style={{ background: "rgba(201,168,76,.1)", border: "1px solid rgba(201,168,76,.2)", borderRadius: 10, padding: "10px 14px" }}><span style={{ color: "#6a8aaa", fontSize: 12 }}>جمع کل ارثیه: </span><b style={{ color: "#f0d98a" }}>{fmtR(totalAmount)} ریال</b></div>
            </div>

            <div style={{ background: "rgba(10,22,40,.7)", border: "2px solid rgba(5,150,105,.3)", borderRadius: 16, overflow: "hidden", marginBottom: 20 }}>
              <div style={{ background: "linear-gradient(90deg,rgba(5,150,105,.2),rgba(5,150,105,.05))", borderBottom: "1px solid rgba(5,150,105,.2)", padding: "14px 20px", color: "#34d399", fontWeight: 800, fontSize: 15 }}>💰 تعیین سهم‌الارث وراث</div>
              <div style={{ overflowX: "auto" }}>
                <table className="cash-table">
                  <thead>
                    <tr>
                      <th style={{ width: 40 }}>#</th>
                      <th style={{ minWidth: 150 }}>نام وارث</th>
                      <th style={{ minWidth: 100 }}>کد ملی</th>
                      <th style={{ minWidth: 100 }}>طبقه</th>
                      <th style={{ minWidth: 110 }}>نسبت</th>
                      <th style={{ minWidth: 120 }}>حساب واریز</th>
                      <th style={{ minWidth: 130 }}>نسبت سهم</th>
                      <th style={{ minWidth: 140 }}>مبلغ سهم (ریال)</th>
                      <th style={{ width: 130 }}>عملیات</th>
                    </tr>
                  </thead>
                  <tbody>
                    {computedHeirs.map((heir, idx) => (
                      <tr key={idx} className={idx % 2 === 0 ? "r-note" : "r-ic"}>
                        <td style={{ color: "#5a7a9a" }}>{idx + 1}</td>
                        <td style={{ color: "#e8d5a3", fontWeight: 700 }}>{heir.name || "—"}</td>
                        <td style={{ color: "#93c5fd", direction: "ltr" }}>{heir.nationalId || "—"}</td>
                        <td style={{ color: "#a78bfa" }}>{heir.degree}</td>
                        <td style={{ color: "#c9a84c" }}>{heir.relation}</td>
                        <td style={{ color: "#9bb5d4", direction: "ltr" }}>{heir.accountNo || "—"}</td>
                        <td style={{ color: heir.shareAmount > 0 ? "#93c5fd" : "#5a7a9a", fontWeight: 700 }}>{heir.shareLabel}{heir.shareAmount > 0 ? ` (${heir.sharePercent.toFixed(2)}%)` : ""}</td>
                        <td style={{ color: heir.shareAmount > 0 ? "#86efac" : "#5a7a9a", fontWeight: 700 }}>{heir.shareAmount > 0 ? fmtR(heir.shareAmount) : "—"}</td>
                        <td>
                          {heir.shareAmount > 0 && (
                            <button onClick={() => {
                              onPrintSanad({
                                row: { nameSarfasl: "واسط بین سیبا و سایما", codeSarfasl: "12150106", codeSibaei: "dc07", mablagh: String(heir.shareAmount) },
                                isPositive: true,
                                absMablagh: heir.shareAmount,
                                type: "customer",
                                counterName: "",
                                counterCode: "",
                                counterSibaei: "",
                                accountNo: heir.accountNo,
                                accountName: heir.name,
                                desc: `واریز سهم‌الارث ${heir.name} (${heir.relation} — ${heir.degree}) از ماترک ${name} (${nationalId}) به حساب ${heir.accountNo} — مبلغ ${fmtR(heir.shareAmount)} ریال`,
                              });
                              setTimeout(() => window.print(), 300);
                            }} style={{ background: "linear-gradient(135deg,#059669,#047857)", color: "#fff", border: "none", borderRadius: 6, padding: "5px 10px", cursor: "pointer", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 10, fontWeight: 700, whiteSpace: "nowrap" }}>📋 صدور سند واریز</button>
                          )}
                        </td>
                      </tr>
                    ))}
                    <tr className="grand-row">
                      <td colSpan={7} style={{ textAlign: "right", paddingRight: 20 }}>جمع سهم‌های توزیع‌شده</td>
                      <td style={{ color: "#f0d98a", fontWeight: 800 }}>{fmtR(totalDistributed)} ریال</td>
                      <td></td>
                    </tr>
                    {remaining > 0 && (
                      <tr className="sub-row">
                        <td colSpan={7} style={{ textAlign: "right", paddingRight: 20 }}>مانده تخصیص‌نیافته</td>
                        <td style={{ color: "#f87171", fontWeight: 800 }}>{fmtR(remaining)} ریال</td>
                        <td></td>
                      </tr>
                    )}
                  </tbody>
                </table>
              </div>
              <div style={{ padding: "10px 20px", borderTop: "1px solid rgba(255,255,255,.05)", color: "#5a7a9a", fontSize: 12, lineHeight: 1.9 }}>
                💡 ابتدا سهم همسر، سپس سهم‌های ثابت پدر و مادر، و در نهایت باقی‌مانده بین فرزندان بر اساس قاعده «پسر دو برابر دختر» محاسبه می‌شود.
              </div>
            </div>

            <div style={{ background: "rgba(255,255,255,.04)", borderRadius: 10, padding: "12px 14px", marginBottom: 14 }}>
              <label style={{ color: "#9bb5d4", fontSize: 12, fontWeight: 700, display: "block", marginBottom: 6 }}>شماره قبض مالیات</label>
              <input type="text" value={taxReceiptNo} onChange={e => setTaxReceiptNo(e.target.value)} placeholder="شماره قبض پرداخت مالیات" dir="ltr" style={{ ...fieldStyle, textAlign: "center" }} />
              <div style={{ color: "#5a7a9a", fontSize: 11, marginTop: 6 }}>نرخ مالیات محاسبه‌شده بر اساس طبقه: <b style={{ color: "#f0d98a" }}>{taxRate}%</b> — مبلغ مالیات: <b style={{ color: "#f0d98a" }}>{fmtR(taxAmount)} ریال</b></div>
            </div>

            <div style={{ position: "relative" }}>
              <button onClick={() => setShowPrintOptions((p) => !p)} style={{ width: "100%", background: "linear-gradient(135deg,#2563eb,#1d4ed8)", color: "#fff", border: "none", borderRadius: 14, padding: "16px 28px", cursor: "pointer", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 16, fontWeight: 800, display: "flex", alignItems: "center", justifyContent: "center", gap: 10, boxShadow: "0 6px 20px rgba(37,99,235,.3)" }}>🖨️ گزینه‌های چاپ</button>
              {showPrintOptions && (
                <div style={{ position: "absolute", top: "calc(100% + 10px)", right: 0, left: 0, background: "linear-gradient(145deg,#0d1f3c,#111827)", border: "1px solid rgba(201,168,76,.3)", borderRadius: 14, padding: 10, display: "flex", flexDirection: "column", gap: 8, zIndex: 40, boxShadow: "0 10px 30px rgba(0,0,0,.45)" }}>
                  <button onClick={() => { setShowPrintOptions(false); onPrintErs({ mode: "print1", name, nationalId, stg, heirs: computedHeirs, totalAmount, totalDist, rows20, accList }); setTimeout(() => window.print(), 300); }} style={{ background: "linear-gradient(135deg,#059669,#047857)", color: "#fff", border: "none", borderRadius: 10, padding: "12px 16px", cursor: "pointer", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 14, fontWeight: 700 }}>چاپ ۱</button>
                  <button onClick={() => { setShowPrintOptions(false); onPrintErs({ mode: "print2", name, nationalId, stg, heirs: computedHeirs, totalAmount, totalDist, rows20, accList, accounts, gender, nationality, deathDate, taxRate, taxAmount, taxReceiptNo }); setTimeout(() => window.print(), 300); }} style={{ background: "linear-gradient(135deg,#c9a84c,#a07830)", color: "#fff", border: "none", borderRadius: 10, padding: "12px 16px", cursor: "pointer", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 14, fontWeight: 700 }}>چاپ ۲</button>
                </div>
              )}
            </div>
          </div>
        );
      })()}

      {/* Print View سهم الارث A4 Landscape */}
      {false && (() => {
        const totalAmount = totalClosedBalance;
        const hasDesc = heirs.some(h => ["فرزند پسر", "فرزند دختر", "فرزندانِ فرزندان"].includes(h.relation));
        const hHeirs = heirs.filter(h => h.relation === "همسر (شوهر)");
        const wHeirs = heirs.filter(h => h.relation === "همسر زن");
        const hPool = hHeirs.length > 0 ? totalAmount * (hasDesc ? 1/4 : 1/2) : 0;
        const wPool = wHeirs.length > 0 ? totalAmount * (hasDesc ? 1/8 : 1/4) : 0;
        const mPool = heirs.some(h => h.relation === "مادر") ? totalAmount * (hasDesc ? 1/6 : 1/3) : 0;
        const fPool = heirs.some(h => h.relation === "پدر") ? (hasDesc ? totalAmount * 1/6 : Math.max(totalAmount - hPool - wPool - mPool, 0)) : 0;
        const rem = Math.max(totalAmount - hPool - wPool - mPool - fPool, 0);
        const sn = heirs.filter(h => h.relation === "فرزند پسر").length;
        const dg = heirs.filter(h => h.relation === "فرزند دختر").length;
        const cu = sn * 2 + dg;
        const ou = cu > 0 ? rem / cu : 0;
        const computed = heirs.map(h => {
          let amt = 0;
          if (h.relation === "همسر (شوهر)") amt = hHeirs.length > 0 ? hPool / hHeirs.length : 0;
          else if (h.relation === "همسر زن") amt = wHeirs.length > 0 ? wPool / wHeirs.length : 0;
          else if (h.relation === "مادر") amt = mPool;
          else if (h.relation === "پدر") amt = fPool;
          else if (h.relation === "فرزند پسر") amt = ou * 2;
          else if (h.relation === "فرزند دختر") amt = ou;
          return { ...h, amt: Math.round(amt) };
        });
        const rows20 = Array.from({ length: 20 }, (_, i) => computed[i] || null);
        const totalDist = computed.reduce((s, h) => s + h.amt, 0);
        const accList = accounts.map(a => a.accountNo).filter(Boolean).join(" — ");

        return (
          <div className="print-view">
            <style>{`@media print{@page{size:A4 landscape;margin:4mm 5mm;}}`}</style>
            <div style={{ fontFamily: "'Vazirmatn','Tahoma',sans-serif", direction: "rtl", background: "#fff", color: "#000", padding: 6, width: "100%", fontSize: 9 }}>
              {/* هدر */}
              <div style={{ display: "flex", border: "1px solid #000", marginBottom: 0 }}>
                <div style={{ flex: 1, background: "#d4edda", padding: "6px 10px", borderLeft: "1px solid #000" }}>
                  <div style={{ fontWeight: 700, fontSize: 10 }}>سهم‌الارث مرحوم {name} — کد ملی: {nationalId}</div>
                  <div style={{ color: "#c00", fontWeight: 800, fontSize: 13, marginTop: 4 }}>تعداد ورثه: {heirs.length} نفر</div>
                </div>
                <div style={{ flex: 2, background: "#d6eaf8", padding: "6px 10px" }}>
                  <div style={{ display: "flex", justifyContent: "space-between", fontSize: 9, marginBottom: 4 }}><span>تاریخ: {todayStr()}</span><span>ثبت در سایما</span></div>
                  <div style={{ border: "1px solid #000", borderRadius: 4, padding: "4px 8px", fontSize: 8, textAlign: "center" }}>لیست حساب‌های مورد بررسی متوفی: {accList || "—"}</div>
                </div>
              </div>

              {/* جدول اصلی */}
              <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 8, textAlign: "center" }}>
                <thead>
                  <tr>
                    <th colSpan={9} style={{ background: "#1a3a6b", color: "#fff", padding: "4px", border: "1px solid #000", fontSize: 9 }}>اطلاعات ورثه و مبالغ</th>
                    <th colSpan={9} style={{ background: "#d4a017", color: "#000", padding: "4px", border: "1px solid #000", fontSize: 9 }}>کد قالب ورود ۱۲۰۱۵۶۰۰</th>
                    <th colSpan={9} style={{ background: "#a8d8c8", color: "#000", padding: "4px", border: "1px solid #000", fontSize: 9 }}>کد قالب کوانته ۱۲۰۱۳۲۰۰</th>
                  </tr>
                  <tr style={{ background: "#1a3a6b", color: "#fff" }}>
                    <th style={{ border: "1px solid #000", padding: 3, width: 22 }}>ردیف</th>
                    <th style={{ border: "1px solid #000", padding: 3, minWidth: 70 }}>نام و نام خانوادگی</th>
                    <th style={{ border: "1px solid #000", padding: 3, minWidth: 40 }}>نسب و سبب</th>
                    <th style={{ border: "1px solid #000", padding: 3, minWidth: 55 }}>کد ملی</th>
                    <th style={{ border: "1px solid #000", padding: 3, minWidth: 55 }}>حساب سیبا</th>
                    <th style={{ border: "1px solid #000", padding: 3 }}>مبلغ قبل مالیات</th>
                    <th style={{ border: "1px solid #000", padding: 3, width: 30 }}>نرخ مالیات</th>
                    <th style={{ border: "1px solid #000", padding: 3 }}>مالیات</th>
                    <th style={{ border: "1px solid #000", padding: 3 }}>مبلغ</th>
                    {/* زرد */}
                    <th style={{ border: "1px solid #000", padding: 3, background: "#f5e6b8", width: 25 }}>کنترل</th>
                    <th style={{ border: "1px solid #000", padding: 3, background: "#f5e6b8", width: 25 }}>برگه</th>
                    <th style={{ border: "1px solid #000", padding: 3, background: "#f5e6b8", width: 25 }}>سند</th>
                    <th style={{ border: "1px solid #000", padding: 3, background: "#f5e6b8" }}>بستانکار</th>
                    <th style={{ border: "1px solid #000", padding: 3, background: "#f5e6b8" }}>بدهکار</th>
                    <th style={{ border: "1px solid #000", padding: 3, background: "#f5e6b8", fontSize: 7 }}>۱۲۱۵۰۱۰۶</th>
                    <th style={{ border: "1px solid #000", padding: 3, background: "#f5e6b8", fontSize: 7 }}>۲۶۴۰۱۴۰۱</th>
                    <th style={{ border: "1px solid #000", padding: 3, background: "#f5e6b8", fontSize: 7 }}>بس موقت سهم‌الارث</th>
                    <th style={{ border: "1px solid #000", padding: 3, background: "#f5e6b8" }}>واسطه</th>
                    {/* سبز */}
                    <th style={{ border: "1px solid #000", padding: 3, background: "#b2dfdb", width: 25 }}>کنترل</th>
                    <th style={{ border: "1px solid #000", padding: 3, background: "#b2dfdb", width: 25 }}>برگه</th>
                    <th style={{ border: "1px solid #000", padding: 3, background: "#b2dfdb", width: 25 }}>سند</th>
                    <th style={{ border: "1px solid #000", padding: 3, background: "#b2dfdb" }}>بستانکار</th>
                    <th style={{ border: "1px solid #000", padding: 3, background: "#b2dfdb" }}>بدهکار</th>
                    <th style={{ border: "1px solid #000", padding: 3, background: "#b2dfdb", fontSize: 7 }}>۱۲۱۵۰۱۰۶</th>
                    <th style={{ border: "1px solid #000", padding: 3, background: "#b2dfdb", fontSize: 7 }}>۲۶۴۰۱۴۰۱</th>
                    <th style={{ border: "1px solid #000", padding: 3, background: "#b2dfdb", fontSize: 7 }}>بس موقت سهم‌الارث</th>
                    <th style={{ border: "1px solid #000", padding: 3, background: "#b2dfdb" }}>واسطه</th>
                  </tr>
                </thead>
                <tbody>
                  {rows20.map((heir, i) => (
                    <tr key={i}>
                      <td style={{ border: "1px solid #000", padding: 2, background: "#eef4fb" }}>{i + 1}</td>
                      <td style={{ border: "1px solid #000", padding: 2, background: "#eef4fb", textAlign: "right", fontSize: 8 }}>{heir?.name || ""}</td>
                      <td style={{ border: "1px solid #000", padding: 2, background: "#eef4fb" }}>{heir?.relation || ""}</td>
                      <td style={{ border: "1px solid #000", padding: 2, background: "#eef4fb", direction: "ltr" }}>{heir?.nationalId || ""}</td>
                      <td style={{ border: "1px solid #000", padding: 2, background: "#eef4fb", direction: "ltr" }}>{heir?.accountNo || ""}</td>
                      <td style={{ border: "1px solid #000", padding: 2, background: "#eef4fb" }}>{heir?.amt ? fmtR(heir.amt) : ""}</td>
                      <td style={{ border: "1px solid #000", padding: 2, background: "#eef4fb" }}></td>
                      <td style={{ border: "1px solid #000", padding: 2, background: "#eef4fb" }}></td>
                      <td style={{ border: "1px solid #000", padding: 2, background: "#eef4fb", fontWeight: 700 }}>{heir?.amt ? fmtR(heir.amt) : ""}</td>
                      {/* زرد */}
                      {Array(9).fill(0).map((_, ci) => <td key={`y${ci}`} style={{ border: "1px solid #000", padding: 2, background: "#fef9e7" }}></td>)}
                      {/* سبز */}
                      {Array(9).fill(0).map((_, ci) => <td key={`g${ci}`} style={{ border: "1px solid #000", padding: 2, background: "#e8f8f5" }}></td>)}
                    </tr>
                  ))}
                </tbody>
              </table>

              {/* فوتر */}
              <div style={{ display: "flex", border: "1px solid #000", borderTop: "none", background: "#d6eaf8", padding: "6px 10px", alignItems: "center" }}>
                <div style={{ flex: 1, display: "flex", gap: 12 }}>
                  <div style={{ border: "1px solid #000", padding: "3px 8px", borderRadius: 4 }}>سهم‌الارث: </div>
                  <div style={{ border: "1px solid #000", padding: "3px 8px", borderRadius: 4 }}>مالیات: </div>
                </div>
                <div style={{ flex: 1, textAlign: "center", fontWeight: 800, fontSize: 10 }}>{stg.bankName} — {stg.branchName}</div>
                <div style={{ flex: 1, display: "flex", justifyContent: "flex-end", gap: 8, alignItems: "center" }}>
                  <span style={{ fontWeight: 700 }}>جمع کل:</span>
                  <div style={{ border: "1px solid #000", padding: "3px 12px", borderRadius: 4, fontWeight: 800, minWidth: 80, textAlign: "center" }}>{totalDist > 0 ? fmtR(totalDist) : ""}</div>
                </div>
              </div>
            </div>
          </div>
        );
      })()}

      {/* اطلاعات شعبه */}
      <div style={{ display: "flex", gap: 12, fontSize: 12 }}>
        <div style={{ flex: 1, background: "rgba(255,255,255,.04)", borderRadius: 8, padding: "8px 12px" }}><span style={{ color: "#6a8aaa" }}>شعبه: </span><b style={{ color: "#e8d5a3" }}>{stg.branchName}</b></div>
        <div style={{ flex: 1, background: "rgba(255,255,255,.04)", borderRadius: 8, padding: "8px 12px" }}><span style={{ color: "#6a8aaa" }}>تاریخ: </span><b style={{ color: "#e8d5a3" }}>{todayStr()}</b></div>
      </div>
    </div>
  );
}

// ══════════════════════════════════════════════════════════════════════════════
// VAGOZARI CHEQUE PAGE — واگذاری چک
// ══════════════════════════════════════════════════════════════════════════════
interface VagozariChequeRow { date: string; chequeNo: string; accountNo: string; bankName: string; branchCode: string; amount: string; }

function VagozariChequePage({ onSetPrint }: { onSetPrint: (content: React.ReactNode | null) => void }) {
  const stg: Settings = load(SETTINGS_KEY, defaultSettings);
  const [zinaf, setZinaf] = useState({ nationalId: "", name: "", accountNo: "", phone: "", address: "" });
  const [avarande, setAvarande] = useState({ nationalId: "", name: "", phone: "" });
  const [hasAvarande, setHasAvarande] = useState(false);
  const [cheques, setCheques] = useState<VagozariChequeRow[]>([{ date: "", chequeNo: "", accountNo: "", bankName: "", branchCode: "", amount: "" }]);
  const [showPrint, setShowPrint] = useState(false);

  const autoFillZinaf = (nid: string) => {
    setZinaf(p => ({ ...p, nationalId: nid }));
    if (normalizeNationalId(nid).length === 10) {
      const c = findCustomer(nid);
      if (c) setZinaf({ nationalId: normalizeNationalId(nid), name: c.name || "", accountNo: c.accountNo || "", phone: c.mobile || c.phone || "", address: c.address || "" });
    }
  };
  const autoFillAvarande = (nid: string) => {
    setAvarande(p => ({ ...p, nationalId: nid }));
    if (normalizeNationalId(nid).length === 10) {
      const c = findCustomer(nid);
      if (c) setAvarande({ nationalId: normalizeNationalId(nid), name: c.name || "", phone: c.mobile || c.phone || "" });
    }
  };

  const addRow = () => setCheques(p => [...p, { date: "", chequeNo: "", accountNo: "", bankName: "", branchCode: "", amount: "" }]);
  const removeRow = (i: number) => setCheques(p => p.filter((_, idx) => idx !== i));
  const updateRow = (i: number, field: keyof VagozariChequeRow, val: string) => setCheques(p => p.map((r, idx) => idx === i ? { ...r, [field]: val } : r));

  const totalAmount = cheques.reduce((s, r) => s + toN(r.amount), 0);
  const chequeCount = cheques.filter(r => r.chequeNo.trim()).length;
  const delivererName = hasAvarande && avarande.name.trim() ? avarande.name : zinaf.name;

  const fieldStyle: React.CSSProperties = { background: "rgba(255,255,255,.07)", border: "1px solid rgba(201,168,76,.25)", borderRadius: 8, color: "#e8d5a3", padding: "10px 14px", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 13, width: "100%" };

  const printContent = () => (
    <div style={{ fontFamily: "'Vazirmatn','Tahoma',sans-serif", direction: "rtl", background: "#fff", color: "#1E3A5F", padding: "10px 14px", fontSize: 12 }}>
      <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 16, borderBottom: "2px solid #0F2347", paddingBottom: 10 }}>
        <div style={{ display: "flex", alignItems: "center", gap: 8 }}><div style={{ width: 36, height: 36, background: "#0F2347", borderRadius: 8, display: "flex", alignItems: "center", justifyContent: "center", color: "#F5E6C0", fontSize: 18 }}>🏦</div><div><div style={{ fontWeight: 800, fontSize: 14 }}>فرم واگذاری چک</div><div style={{ fontSize: 9, color: "#6B7C93" }}>Cheque Assignment Form</div></div></div>
        <div style={{ textAlign: "left", fontSize: 10 }}><div>{stg.bankName}</div><div>{stg.branchName} {stg.branchCode && `(${stg.branchCode})`}</div><div>تاریخ: {todayStr()}</div></div>
      </div>
      <div style={{ lineHeight: 2.6, fontSize: 12, textAlign: "justify", marginBottom: 16 }}>وجه چک{chequeCount > 1 ? "‌های" : ""} مشروحه در جدول ذیل را پس از وصول به حساب ذینفع به اطلاعات ذیل:</div>
      <div style={{ border: "1px solid #0F2347", borderRadius: 8, padding: "10px 14px", marginBottom: 12 }}>
        <div style={{ fontWeight: 800, fontSize: 11, marginBottom: 8, color: "#0F2347", borderBottom: "1px solid #ddd", paddingBottom: 4 }}>اطلاعات ذینفع</div>
        <div style={{ display: "flex", gap: 20, fontSize: 11, flexWrap: "wrap" }}><div>نام: <b>{zinaf.name}</b></div><div>کد ملی: <b style={{ direction: "ltr", display: "inline-block" }}>{zinaf.nationalId}</b></div><div>شماره حساب: <b style={{ direction: "ltr", display: "inline-block" }}>{zinaf.accountNo}</b></div><div>تلفن: <b style={{ direction: "ltr", display: "inline-block" }}>{zinaf.phone}</b></div><div>منظور گردد</div></div>
      </div>
      {hasAvarande && avarande.name.trim() && (<div style={{ border: "1px solid #6B7C93", borderRadius: 8, padding: "10px 14px", marginBottom: 12 }}><div style={{ fontWeight: 800, fontSize: 11, marginBottom: 8, color: "#6B7C93", borderBottom: "1px solid #ddd", paddingBottom: 4 }}>اطلاعات آورنده چک</div><div style={{ display: "grid", gridTemplateColumns: "1fr 1fr 1fr", gap: "4px 20px", fontSize: 11 }}><div>نام: <b>{avarande.name}</b></div><div>کد ملی: <b style={{ direction: "ltr", display: "inline-block" }}>{avarande.nationalId}</b></div><div>تلفن: <b style={{ direction: "ltr", display: "inline-block" }}>{avarande.phone}</b></div></div></div>)}
      <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 11, marginBottom: 16 }}><thead><tr style={{ background: "#0F2347", color: "#F5E6C0" }}><th style={{ border: "1px solid #0F2347", padding: "6px 4px" }}>ردیف</th><th style={{ border: "1px solid #0F2347", padding: "6px 4px" }}>تاریخ چک</th><th style={{ border: "1px solid #0F2347", padding: "6px 4px" }}>شماره چک</th><th style={{ border: "1px solid #0F2347", padding: "6px 4px" }}>شماره حساب</th><th style={{ border: "1px solid #0F2347", padding: "6px 4px" }}>نام بانک</th><th style={{ border: "1px solid #0F2347", padding: "6px 4px" }}>کد شعبه</th><th style={{ border: "1px solid #0F2347", padding: "6px 4px" }}>مبلغ (ریال)</th></tr></thead><tbody>{cheques.filter(r => r.chequeNo.trim()).map((r, i) => (<tr key={i} style={{ background: i % 2 === 1 ? "#f0f4f8" : "#fff" }}><td style={{ border: "1px solid #ccc", padding: "5px 4px", textAlign: "center" }}>{i + 1}</td><td style={{ border: "1px solid #ccc", padding: "5px 4px", textAlign: "center" }}>{r.date}</td><td style={{ border: "1px solid #ccc", padding: "5px 4px", textAlign: "center", direction: "ltr" }}>{r.chequeNo}</td><td style={{ border: "1px solid #ccc", padding: "5px 4px", textAlign: "center", direction: "ltr" }}>{r.accountNo}</td><td style={{ border: "1px solid #ccc", padding: "5px 4px", textAlign: "center" }}>{r.bankName}</td><td style={{ border: "1px solid #ccc", padding: "5px 4px", textAlign: "center", direction: "ltr" }}>{r.branchCode}</td><td style={{ border: "1px solid #ccc", padding: "5px 4px", textAlign: "center", fontWeight: 700 }}>{toN(r.amount) > 0 ? fmtR(toN(r.amount)) : ""}</td></tr>))}<tr style={{ background: "#e8f0fe", fontWeight: 800 }}><td colSpan={6} style={{ border: "1px solid #ccc", padding: "6px 10px", textAlign: "right" }}>جمع کل</td><td style={{ border: "1px solid #ccc", padding: "6px 4px", textAlign: "center" }}>{fmtR(totalAmount)}</td></tr></tbody></table>
      <div style={{ border: "2px solid #B8860B", borderRadius: 8, padding: "14px 18px", lineHeight: 2.6, fontSize: 11, textAlign: "justify", marginBottom: 20 }}>اینجانب <b style={{ borderBottom: "1px solid #0F2347", padding: "0 4px" }}>{delivererName}</b> تأیید می‌کنم که تعداد <b style={{ borderBottom: "1px solid #0F2347", padding: "0 4px" }}>{chequeCount}</b> فقره چک به جمع مبلغی <b style={{ borderBottom: "1px solid #0F2347", padding: "0 4px" }}>{fmtR(totalAmount)} ریال</b> طبق مشخصات جدول بالا را جهت وصول به بانک تحویل و رسید آن را دریافت نموده‌ام.</div>
      <div style={{ display: "flex", justifyContent: "space-between", gap: 40, marginTop: 30 }}><div style={{ flex: 1, textAlign: "center" }}><div style={{ fontSize: 10, color: "#6B7C93", fontWeight: 700, marginBottom: 40 }}>امضای تحویل‌دهنده</div><div style={{ borderTop: "1px solid #333", paddingTop: 6, fontSize: 10 }}>{delivererName}</div></div><div style={{ flex: 1, textAlign: "center" }}><div style={{ fontSize: 10, color: "#6B7C93", fontWeight: 700, marginBottom: 40 }}>امضای تحویل‌گیرنده (متصدی بانک)</div><div style={{ borderTop: "1px solid #333", paddingTop: 6, fontSize: 10 }}>مهر و امضا</div></div></div>
      <div style={{ marginTop: 24, padding: "10px 14px", border: "1px solid #B8860B", borderRadius: 6, background: "#fef9e7", fontSize: 10, lineHeight: 2, color: "#8B6508" }}><b>نکته مهم:</b> درصورت وصول نشدن و یا انصراف از ارسال، آوردن رسید الزامی می‌باشد. در غیر اینصورت بانک هیچ مسئولیتی در قبال چک ندارد.</div>
      <div style={{ marginTop: 16, textAlign: "center", fontSize: 9, color: "#6B7C93" }}>{stg.bankName} — {stg.branchName} — تاریخ: {todayStr()}</div>
    </div>
  );

  return (
    <div className="page-section">
      <div style={{ display: "flex", alignItems: "center", gap: 12, marginBottom: 28 }}>
        <div style={{ width: 42, height: 42, background: "linear-gradient(135deg,#38bdf8,#0284c7)", borderRadius: 10, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 22 }}>📤</div>
        <div><h2 style={{ color: "#f0d98a", fontSize: 22, fontWeight: 800 }}>واگذاری چک</h2><p style={{ color: "#5a7a9a", fontSize: 12 }}>ثبت اطلاعات ذینفع، آورنده و چک‌های واگذاری</p></div>
      </div>

      {/* کادر ذینفع */}
      <div style={{ background: "rgba(10,22,40,.7)", border: "1px solid rgba(201,168,76,.2)", borderRadius: 16, padding: 20, marginBottom: 18 }}>
        <div style={{ color: "#f0d98a", fontWeight: 800, fontSize: 15, marginBottom: 16 }}>👤 اطلاعات ذینفع</div>
        <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 14 }}>
          <div style={{ display: "flex", flexDirection: "column", gap: 4 }}><label style={{ color: "#9bb5d4", fontSize: 11 }}>کد ملی</label><input type="text" value={zinaf.nationalId} onChange={e => autoFillZinaf(e.target.value)} placeholder="کد ملی ۱۰ رقمی" dir="ltr" inputMode="numeric" maxLength={10} style={fieldStyle} /></div>
          <div style={{ display: "flex", flexDirection: "column", gap: 4 }}><label style={{ color: "#9bb5d4", fontSize: 11 }}>نام و نام خانوادگی</label><input type="text" value={zinaf.name} onChange={e => setZinaf(p => ({ ...p, name: e.target.value }))} placeholder="نام کامل" style={fieldStyle} /></div>
          <div style={{ display: "flex", flexDirection: "column", gap: 4 }}><label style={{ color: "#9bb5d4", fontSize: 11 }}>شماره حساب</label><input type="text" value={zinaf.accountNo} onChange={e => setZinaf(p => ({ ...p, accountNo: e.target.value }))} placeholder="شماره حساب" dir="ltr" style={fieldStyle} /></div>
          <div style={{ display: "flex", flexDirection: "column", gap: 4 }}><label style={{ color: "#9bb5d4", fontSize: 11 }}>تلفن</label><input type="text" value={zinaf.phone} onChange={e => setZinaf(p => ({ ...p, phone: e.target.value }))} placeholder="شماره تلفن" dir="ltr" style={fieldStyle} /></div>

        </div>
      </div>

      {/* آورنده */}
      <div style={{ background: "rgba(10,22,40,.7)", border: "1px solid rgba(96,165,250,.2)", borderRadius: 16, padding: 20, marginBottom: 18 }}>
        <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 16 }}>
          <div style={{ color: "#60a5fa", fontWeight: 800, fontSize: 15 }}>🚶 اطلاعات آورنده چک</div>
          <button onClick={() => setHasAvarande(!hasAvarande)} style={{ background: hasAvarande ? "linear-gradient(135deg,#059669,#047857)" : "rgba(255,255,255,.06)", border: `1px solid ${hasAvarande ? "rgba(5,150,105,.5)" : "rgba(255,255,255,.1)"}`, color: hasAvarande ? "#fff" : "#9bb5d4", borderRadius: 8, padding: "6px 16px", cursor: "pointer", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 12, fontWeight: 700 }}>{hasAvarande ? "✓ فعال" : "غیرفعال"}</button>
        </div>
        {hasAvarande && (
          <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr 1fr", gap: 14 }}>
            <div style={{ display: "flex", flexDirection: "column", gap: 4 }}><label style={{ color: "#9bb5d4", fontSize: 11 }}>کد ملی آورنده</label><input type="text" value={avarande.nationalId} onChange={e => autoFillAvarande(e.target.value)} placeholder="کد ملی" dir="ltr" inputMode="numeric" maxLength={10} style={fieldStyle} /></div>
            <div style={{ display: "flex", flexDirection: "column", gap: 4 }}><label style={{ color: "#9bb5d4", fontSize: 11 }}>نام و نام خانوادگی</label><input type="text" value={avarande.name} onChange={e => setAvarande(p => ({ ...p, name: e.target.value }))} placeholder="نام آورنده" style={fieldStyle} /></div>
            <div style={{ display: "flex", flexDirection: "column", gap: 4 }}><label style={{ color: "#9bb5d4", fontSize: 11 }}>تلفن</label><input type="text" value={avarande.phone} onChange={e => setAvarande(p => ({ ...p, phone: e.target.value }))} placeholder="تلفن" dir="ltr" style={fieldStyle} /></div>
          </div>
        )}
        {!hasAvarande && <div style={{ color: "#5a7a9a", fontSize: 12 }}>اگر آورنده چک شخص دیگری غیر از ذینفع است، این بخش را فعال کنید.</div>}
      </div>

      {/* جدول چک‌ها */}
      <div style={{ background: "rgba(10,22,40,.7)", border: "1px solid rgba(201,168,76,.2)", borderRadius: 16, overflow: "hidden", marginBottom: 18 }}>
        <div style={{ background: "linear-gradient(90deg,rgba(201,168,76,.2),rgba(201,168,76,.05))", borderBottom: "1px solid rgba(201,168,76,.2)", padding: "14px 20px", display: "flex", justifyContent: "space-between", alignItems: "center" }}>
          <span style={{ color: "#f0d98a", fontWeight: 800, fontSize: 15 }}>📋 اطلاعات چک‌ها</span>
          <button onClick={addRow} style={{ background: "linear-gradient(135deg,#059669,#047857)", color: "#fff", border: "none", borderRadius: 8, padding: "8px 18px", cursor: "pointer", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 12, fontWeight: 700 }}>➕ ردیف جدید</button>
        </div>
        <div style={{ overflowX: "auto" }}>
          <table className="cash-table" style={{ fontSize: 12 }}>
            <thead><tr>
              <th style={{ width: 40 }}>#</th>
              <th style={{ minWidth: 100 }}>تاریخ چک</th>
              <th style={{ minWidth: 120 }}>شماره چک</th>
              <th style={{ minWidth: 120 }}>شماره حساب</th>
              <th style={{ minWidth: 100 }}>نام بانک</th>
              <th style={{ minWidth: 80 }}>کد شعبه</th>
              <th style={{ minWidth: 120 }}>مبلغ (ریال)</th>
              <th style={{ width: 50 }}>حذف</th>
            </tr></thead>
            <tbody>
              {cheques.map((r, i) => (
                <tr key={i} className={i % 2 === 0 ? "r-note" : "r-ic"}>
                  <td style={{ color: "#5a7a9a" }}>{i + 1}</td>
                  <td><input type="text" value={r.date} onChange={e => updateRow(i, "date", formatDateTyping(e.target.value))} placeholder="۱۴۰۴/۰۱/۰۱" style={{ background: "transparent", border: "1px solid rgba(201,168,76,.2)", borderRadius: 6, color: "#e8d5a3", padding: "6px 8px", width: "100%", textAlign: "center", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 12 }} /></td>
                  <td><input type="text" value={r.chequeNo} onChange={e => updateRow(i, "chequeNo", e.target.value)} placeholder="شماره" dir="ltr" style={{ background: "transparent", border: "1px solid rgba(201,168,76,.2)", borderRadius: 6, color: "#e8d5a3", padding: "6px 8px", width: "100%", textAlign: "center", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 12 }} /></td>
                  <td><input type="text" value={r.accountNo} onChange={e => updateRow(i, "accountNo", e.target.value)} placeholder="حساب" dir="ltr" style={{ background: "transparent", border: "1px solid rgba(201,168,76,.2)", borderRadius: 6, color: "#e8d5a3", padding: "6px 8px", width: "100%", textAlign: "center", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 12 }} /></td>
                  <td><input type="text" value={r.bankName} onChange={e => updateRow(i, "bankName", e.target.value)} placeholder="بانک" style={{ background: "transparent", border: "1px solid rgba(201,168,76,.2)", borderRadius: 6, color: "#e8d5a3", padding: "6px 8px", width: "100%", textAlign: "center", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 12 }} /></td>
                  <td><input type="text" value={r.branchCode} onChange={e => updateRow(i, "branchCode", e.target.value)} placeholder="کد" dir="ltr" style={{ background: "transparent", border: "1px solid rgba(201,168,76,.2)", borderRadius: 6, color: "#e8d5a3", padding: "6px 8px", width: "100%", textAlign: "center", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 12 }} /></td>
                  <td><input type="text" value={r.amount} onChange={e => updateRow(i, "amount", e.target.value)} placeholder="مبلغ" dir="ltr" style={{ background: "transparent", border: "1px solid rgba(201,168,76,.2)", borderRadius: 6, color: "#e8d5a3", padding: "6px 8px", width: "100%", textAlign: "center", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 12 }} /></td>
                  <td>{cheques.length > 1 && <button onClick={() => removeRow(i)} style={{ background: "rgba(220,38,38,.15)", border: "1px solid rgba(220,38,38,.2)", color: "#f87171", borderRadius: 6, padding: "3px 10px", cursor: "pointer", fontSize: 11, fontWeight: 700 }}>×</button>}</td>
                </tr>
              ))}
              {totalAmount > 0 && <tr className="grand-row"><td colSpan={6} style={{ textAlign: "right", paddingRight: 20 }}>💰 جمع کل</td><td style={{ fontWeight: 800 }}>{fmtR(totalAmount)}</td><td></td></tr>}
            </tbody>
          </table>
        </div>
      </div>

      {/* دکمه چاپ */}
      <div style={{ display: "flex", gap: 12 }}>
        <button onClick={() => { setShowPrint(true); onSetPrint(printContent()); }} disabled={!zinaf.name.trim() || chequeCount === 0} className="action-btn btn-print" style={{ opacity: !zinaf.name.trim() || chequeCount === 0 ? 0.4 : 1 }}>🖨️ پیش‌نمایش و چاپ</button>
      </div>

      {/* پیش‌نمایش در overlay */}
      {showPrint && (
        <div className="wiz-overlay" onClick={() => { setShowPrint(false); onSetPrint(null); }}>
          <div className="wiz-modal" style={{ maxWidth: 800, maxHeight: "92vh", overflow: "hidden", display: "flex", flexDirection: "column" }} onClick={e => e.stopPropagation()}>
            <div style={{ padding: "14px 22px", background: "rgba(0,0,0,.2)", borderBottom: "1px solid rgba(255,255,255,.06)", display: "flex", justifyContent: "space-between", alignItems: "center" }}>
              <div style={{ color: "#f0d98a", fontWeight: 800, fontSize: 16 }}>📤 پیش‌نمایش فرم واگذاری چک</div>
              <div style={{ display: "flex", gap: 8 }}>
                <button onClick={() => { onSetPrint(printContent()); setTimeout(() => window.print(), 200); }} className="wiz-btn wiz-btn-next" style={{ display: "flex", alignItems: "center", gap: 6 }}>🖨️ چاپ</button>
                <button onClick={() => { setShowPrint(false); onSetPrint(null); }} className="wiz-btn wiz-btn-cancel">بستن</button>
              </div>
            </div>
            <div style={{ overflow: "auto", flex: 1, padding: 16, background: "#f8f9fa", borderRadius: "0 0 20px 20px" }}>
              {printContent()}
            </div>
          </div>
        </div>
      )}

    </div>
  );
}

// ══════════════════════════════════════════════════════════════════════════════
// REQUESTS PAGE — درخواست‌ها
// ══════════════════════════════════════════════════════════════════════════════
function RequestsPage({ setPage, favorites, toggleFavorite }: { setPage: (p: Page) => void; favorites: string[]; toggleFavorite: (id: string) => void }) {
  const [showChequeItems, setShowChequeItems] = useState(false);

  const chequeItems = [
    { icon: "❌", title: "درخواست ابطال لاشه چک", color: "#f87171", page: "reqEbtal" },
    { icon: "✅", title: "درخواست رفع سوء اثر", color: "#34d399", page: "rafeso" },
    { icon: "📤", title: "واگذاری چک", color: "#38bdf8", page: "vagozariCheque" },
    { icon: "🔒", title: "درخواست مسدودی چک", color: "#f472b6", page: "" },
    { icon: "🔍", title: "۵۹۳ درخواست دسته چک (مفقودی)", color: "#f87171", page: "" },
    { icon: "📝", title: "۵۰۵ درخواست دسته چک (افتتاح)", color: "#86efac", page: "" },
  ];

  const otherItems = [
    { icon: "📋", title: "صدور سند", color: "#34d399", page: "sanad" },
    { icon: "📜", title: "درخواست فرم ضمانت نامه", color: "#c9a84c", page: "" },
    { icon: "📋", title: "درخواست سفته", color: "#60a5fa", page: "reqSafte" },
    { icon: "🔄", title: "درخواست تغییر کد شعبه", color: "#a78bfa", page: "" },
    { icon: "📊", title: "درخواست صورت حساب", color: "#fb923c", page: "soratHesab" },
    { icon: "📰", title: "درخواست مطبوعات ۱۴۵۵", color: "#38bdf8", page: "" },
    { icon: "🔀", title: "درخواست انتقال امتیاز طرح‌ها", color: "#fbbf24", page: "" },
    { icon: "📜", title: "سهم ارث", color: "#a78bfa", page: "sahmeErs" },
  ];

  const renderBtn = (item: { icon: string; title: string; color: string; page: string }, idx: number) => {
    const favKey = item.page ? `req_${item.page}` : `req_${item.title}`;
    const isFav = favorites.includes(favKey);
    return (
    <div key={idx} style={{ position: "relative" }}>
      <button
        onClick={(e) => { e.stopPropagation(); toggleFavorite(favKey); }}
        title={isFav ? "حذف از میانبرها" : "افزودن به میانبرها"}
        style={{ position: "absolute", top: 8, left: 8, zIndex: 10, background: "none", border: "none", cursor: "pointer", fontSize: 18, transition: "all .2s", filter: isFav ? "drop-shadow(0 0 6px rgba(250,204,21,.6))" : "none", transform: isFav ? "scale(1.2)" : "scale(1)" }}
      >{isFav ? "⭐" : "☆"}</button>
      <button onClick={() => { if (item.page) setPage(item.page as Page); }} style={{
        width: "100%",
        background: "linear-gradient(145deg,rgba(15,35,71,.9),rgba(10,22,40,.95))",
        border: `1px solid ${isFav ? "rgba(250,204,21,.35)" : `${item.color}33`}`, borderRadius: 16, padding: "22px 20px", cursor: "pointer",
        transition: "all .3s", display: "flex", alignItems: "center", gap: 14,
        textAlign: "right", fontFamily: "'Vazirmatn',Tahoma,sans-serif",
      }}
      onMouseEnter={e => { (e.currentTarget as HTMLElement).style.transform = "translateY(-4px)"; (e.currentTarget as HTMLElement).style.borderColor = `${item.color}88`; (e.currentTarget as HTMLElement).style.boxShadow = `0 8px 25px ${item.color}20`; }}
      onMouseLeave={e => { (e.currentTarget as HTMLElement).style.transform = "translateY(0)"; (e.currentTarget as HTMLElement).style.borderColor = isFav ? "rgba(250,204,21,.35)" : `${item.color}33`; (e.currentTarget as HTMLElement).style.boxShadow = "none"; }}
      >
        <div style={{ width: 48, height: 48, background: `${item.color}18`, border: `1px solid ${item.color}44`, borderRadius: 12, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 24, flexShrink: 0 }}>{item.icon}</div>
        <div style={{ flex: 1 }}><div style={{ color: "#e8d5a3", fontWeight: 700, fontSize: 14 }}>{item.title}</div><div style={{ color: "#5a7a9a", fontSize: 11, marginTop: 3 }}>کلیک برای ثبت درخواست</div></div>
        <span style={{ color: item.color, fontSize: 16, flexShrink: 0 }}>←</span>
      </button>
    </div>
    );
  };

  // صفحه زیرمجموعه چک
  if (showChequeItems) {
    return (
      <div className="page-section">
        <div style={{ display: "flex", alignItems: "center", gap: 12, marginBottom: 28 }}>
          <button onClick={() => setShowChequeItems(false)} style={{ width: 42, height: 42, background: "rgba(255,255,255,.06)", border: "1px solid rgba(201,168,76,.25)", borderRadius: 10, cursor: "pointer", display: "flex", alignItems: "center", justifyContent: "center", fontSize: 20, color: "#c9a84c", fontFamily: "'Vazirmatn',Tahoma,sans-serif" }}>→</button>
          <div style={{ width: 42, height: 42, background: "linear-gradient(135deg,#f87171,#dc2626)", borderRadius: 10, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 22 }}>📑</div>
          <div><h2 style={{ color: "#f0d98a", fontSize: 22, fontWeight: 800 }}>درخواست‌های مربوط به چک</h2><p style={{ color: "#5a7a9a", fontSize: 12 }}>ابطال، رفع سوء اثر، مسدودی و درخواست دسته چک</p></div>
        </div>
        <div style={{ display: "flex", alignItems: "center", gap: 8, marginBottom: 20, fontSize: 12, color: "#5a7a9a" }}>
          <span style={{ cursor: "pointer", color: "#c9a84c" }} onClick={() => setShowChequeItems(false)}>درخواست‌ها</span><span>◀</span><span style={{ color: "#f0d98a", fontWeight: 700 }}>درخواست‌های مربوط به چک</span>
        </div>
        <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fill,minmax(260px,1fr))", gap: 16 }}>
          {chequeItems.map((item, idx) => renderBtn(item, idx))}
        </div>
      </div>
    );
  }

  return (
    <div className="page-section">
      <div style={{ display: "flex", alignItems: "center", gap: 12, marginBottom: 28 }}>
        <div style={{ width: 42, height: 42, background: "linear-gradient(135deg,#c9a84c,#a07830)", borderRadius: 10, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 22 }}>📩</div>
        <div><h2 style={{ color: "#f0d98a", fontSize: 22, fontWeight: 800 }}>درخواست‌ها</h2><p style={{ color: "#5a7a9a", fontSize: 12 }}>فرم‌های درخواست خدمات بانکی</p></div>
      </div>

      <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fill,minmax(260px,1fr))", gap: 16 }}>
        {/* باکس درخواست‌های چک */}
        <button onClick={() => setShowChequeItems(true)} style={{
          background: "linear-gradient(145deg,rgba(15,35,71,.9),rgba(10,22,40,.95))",
          border: "2px solid rgba(248,113,113,.3)", borderRadius: 16, padding: "22px 20px", cursor: "pointer",
          transition: "all .3s", display: "flex", alignItems: "center", gap: 14,
          textAlign: "right", fontFamily: "'Vazirmatn',Tahoma,sans-serif",
        }}
        onMouseEnter={e => { (e.currentTarget as HTMLElement).style.transform = "translateY(-4px)"; (e.currentTarget as HTMLElement).style.borderColor = "rgba(248,113,113,.7)"; (e.currentTarget as HTMLElement).style.boxShadow = "0 8px 25px rgba(248,113,113,.2)"; }}
        onMouseLeave={e => { (e.currentTarget as HTMLElement).style.transform = "translateY(0)"; (e.currentTarget as HTMLElement).style.borderColor = "rgba(248,113,113,.3)"; (e.currentTarget as HTMLElement).style.boxShadow = "none"; }}
        >
          <div style={{ width: 48, height: 48, background: "rgba(248,113,113,.15)", border: "1px solid rgba(248,113,113,.3)", borderRadius: 12, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 24, flexShrink: 0 }}>📑</div>
          <div style={{ flex: 1 }}>
            <div style={{ color: "#f87171", fontWeight: 800, fontSize: 14 }}>درخواست‌های مربوط به چک</div>
            <div style={{ color: "#5a7a9a", fontSize: 11, marginTop: 3 }}>ابطال، رفع سوء، مسدودی، دسته چک</div>
          </div>
          <div style={{ display: "flex", flexDirection: "column", alignItems: "center", gap: 2 }}>
            <span style={{ background: "rgba(248,113,113,.2)", color: "#f87171", padding: "2px 8px", borderRadius: 6, fontSize: 10, fontWeight: 700 }}>{chequeItems.length} مورد</span>
            <span style={{ color: "#f87171", fontSize: 16 }}>←</span>
          </div>
        </button>

        {/* بقیه درخواست‌ها */}
        {otherItems.map((item, idx) => renderBtn(item, idx))}
      </div>
    </div>
  );
}

// ══════════════════════════════════════════════════════════════════════════════
// CALC PAGE — محاسبات
// ══════════════════════════════════════════════════════════════════════════════
function CalcPage() {
  const [mode, setMode] = useState<"" | "seporde" | "tashilat" | "date">("");
  const [dateMode, setDateMode] = useState<"" | "convert" | "age" | "distance">("");
  const [dateInput, setDateInput] = useState("");
  const [convertType, setConvertType] = useState<"toShamsi" | "toMiladi">("toShamsi");
  const [ageInput, setAgeInput] = useState("");
  const [distInput, setDistInput] = useState("");
  const [distDays, setDistDays] = useState("");
  const [principal, setPrincipal] = useState("");
  const [rate, setRate] = useState("");
  const [months, setMonths] = useState("");

  const fieldStyle: React.CSSProperties = { background: "rgba(255,255,255,.08)", border: "1px solid rgba(201,168,76,.3)", borderRadius: 10, color: "#e8d5a3", padding: "12px 16px", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 14, width: "100%", textAlign: "center" };

  const p = toN(principal);
  const r = toN(rate);
  const m = toN(months);

  // محاسبه سپرده
  // سود ماهانه = مبلغ × درصد سود ÷ 365 × 30
  // سود کل = سود ماهانه × تعداد ماه
  const monthlySepordeProfit = p > 0 && r > 0 ? (p * (r / 100) / 365) * 30 : 0;
  const sepordeProfit = m > 0 ? Math.round(monthlySepordeProfit * m) : 0;
  const sepordeTotal = p + sepordeProfit;

  // محاسبه تسهیلات — قسط ثابت
  const monthlyRate = r > 0 ? (r / 100) / 12 : 0;
  const installment = p > 0 && monthlyRate > 0 && m > 0
    ? Math.round((p * monthlyRate * Math.pow(1 + monthlyRate, m)) / (Math.pow(1 + monthlyRate, m) - 1))
    : 0;
  const totalPayback = installment * m;
  const totalProfit = totalPayback - p;

  if (mode === "") {
    return (
      <div className="page-section">
        <div style={{ display: "flex", alignItems: "center", gap: 12, marginBottom: 28 }}>
          <div style={{ width: 42, height: 42, background: "linear-gradient(135deg,#c9a84c,#a07830)", borderRadius: 10, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 22 }}>🔢</div>
          <div><h2 style={{ color: "#f0d98a", fontSize: 22, fontWeight: 800 }}>محاسبات</h2><p style={{ color: "#5a7a9a", fontSize: 12 }}>محاسبه سود سپرده و اقساط تسهیلات</p></div>
        </div>
        <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fill,minmax(220px,1fr))", gap: 20, maxWidth: 900 }}>
          <button onClick={() => { setMode("seporde"); setPrincipal(""); setRate(""); setMonths(""); }} style={{ background: "linear-gradient(145deg,rgba(15,35,71,.9),rgba(10,22,40,.95))", border: "2px solid rgba(5,150,105,.3)", borderRadius: 18, padding: "32px 22px", cursor: "pointer", transition: "all .3s", display: "flex", flexDirection: "column", alignItems: "center", gap: 14, textAlign: "center", fontFamily: "'Vazirmatn',Tahoma,sans-serif" }} onMouseEnter={e => { (e.currentTarget as HTMLElement).style.transform = "translateY(-6px)"; (e.currentTarget as HTMLElement).style.borderColor = "rgba(5,150,105,.7)"; (e.currentTarget as HTMLElement).style.boxShadow = "0 12px 35px rgba(5,150,105,.2)"; }} onMouseLeave={e => { (e.currentTarget as HTMLElement).style.transform = "translateY(0)"; (e.currentTarget as HTMLElement).style.borderColor = "rgba(5,150,105,.3)"; (e.currentTarget as HTMLElement).style.boxShadow = "none"; }}>
            <div style={{ width: 56, height: 56, background: "rgba(5,150,105,.15)", border: "1px solid rgba(5,150,105,.3)", borderRadius: 14, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 28 }}>💰</div>
            <div><div style={{ color: "#34d399", fontWeight: 800, fontSize: 16 }}>محاسبه سپرده</div><div style={{ color: "#5a7a9a", fontSize: 12, marginTop: 4 }}>محاسبه سود سپرده بانکی</div></div>
          </button>
          <button onClick={() => { setMode("tashilat"); setPrincipal(""); setRate(""); setMonths(""); }} style={{ background: "linear-gradient(145deg,rgba(15,35,71,.9),rgba(10,22,40,.95))", border: "2px solid rgba(96,165,250,.3)", borderRadius: 18, padding: "32px 22px", cursor: "pointer", transition: "all .3s", display: "flex", flexDirection: "column", alignItems: "center", gap: 14, textAlign: "center", fontFamily: "'Vazirmatn',Tahoma,sans-serif" }} onMouseEnter={e => { (e.currentTarget as HTMLElement).style.transform = "translateY(-6px)"; (e.currentTarget as HTMLElement).style.borderColor = "rgba(96,165,250,.7)"; (e.currentTarget as HTMLElement).style.boxShadow = "0 12px 35px rgba(96,165,250,.2)"; }} onMouseLeave={e => { (e.currentTarget as HTMLElement).style.transform = "translateY(0)"; (e.currentTarget as HTMLElement).style.borderColor = "rgba(96,165,250,.3)"; (e.currentTarget as HTMLElement).style.boxShadow = "none"; }}>
            <div style={{ width: 56, height: 56, background: "rgba(96,165,250,.15)", border: "1px solid rgba(96,165,250,.3)", borderRadius: 14, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 28 }}>🏦</div>
            <div><div style={{ color: "#93c5fd", fontWeight: 800, fontSize: 16 }}>محاسبه تسهیلات</div><div style={{ color: "#5a7a9a", fontSize: 12, marginTop: 4 }}>محاسبه اقساط وام بانکی</div></div>
          </button>
          <button onClick={() => setMode("date")} style={{ background: "linear-gradient(145deg,rgba(15,35,71,.9),rgba(10,22,40,.95))", border: "2px solid rgba(201,168,76,.3)", borderRadius: 18, padding: "32px 22px", cursor: "pointer", transition: "all .3s", display: "flex", flexDirection: "column", alignItems: "center", gap: 14, textAlign: "center", fontFamily: "'Vazirmatn',Tahoma,sans-serif" }} onMouseEnter={e => { (e.currentTarget as HTMLElement).style.transform = "translateY(-6px)"; (e.currentTarget as HTMLElement).style.borderColor = "rgba(201,168,76,.7)"; (e.currentTarget as HTMLElement).style.boxShadow = "0 12px 35px rgba(201,168,76,.2)"; }} onMouseLeave={e => { (e.currentTarget as HTMLElement).style.transform = "translateY(0)"; (e.currentTarget as HTMLElement).style.borderColor = "rgba(201,168,76,.3)"; (e.currentTarget as HTMLElement).style.boxShadow = "none"; }}>
            <div style={{ width: 56, height: 56, background: "rgba(201,168,76,.15)", border: "1px solid rgba(201,168,76,.3)", borderRadius: 14, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 28 }}>📅</div>
            <div><div style={{ color: "#f0d98a", fontWeight: 800, fontSize: 16 }}>محاسبات تاریخ</div><div style={{ color: "#5a7a9a", fontSize: 12, marginTop: 4 }}>تبدیل، سن و فاصله تاریخ</div></div>
          </button>
        </div>
      </div>
    );
  }

  // ═══ محاسبات تاریخ ═══
  if (mode === "date") {
    const g2j = (gy: number, gm: number, gd: number) => {
      const g_d_m = [0, 31, 59, 90, 120, 151, 181, 212, 243, 273, 304, 334];
      let gy2 = (gm > 2) ? (gy + 1) : gy;
      let days = 355666 + (365 * gy) + Math.floor((gy2 + 3) / 4) - Math.floor((gy2 + 99) / 100) + Math.floor((gy2 + 399) / 400) + gd + g_d_m[gm - 1];
      let jy = -1595 + (33 * Math.floor(days / 12053)); days %= 12053;
      jy += 4 * Math.floor(days / 1461); days %= 1461;
      if (days > 365) { jy += Math.floor((days - 1) / 365); days = (days - 1) % 365; }
      let jm: number, jd: number;
      if (days < 186) { jm = 1 + Math.floor(days / 31); jd = 1 + (days % 31); }
      else { days -= 186; jm = 7 + Math.floor(days / 30); jd = 1 + (days % 30); }
      return { jy, jm, jd };
    };
    const j2g = (jy: number, jm: number, jd: number) => {
      let gy: number;
      if (jy > 979) { gy = 1600; jy -= 979; } else { gy = 621; }
      let days = (365 * jy) + (Math.floor(jy / 33) * 8) + Math.floor((jy % 33 + 3) / 4) + 78 + jd + ((jm < 7) ? (jm - 1) * 31 : ((jm - 7) * 30) + 186);
      gy += 400 * Math.floor(days / 146097); days %= 146097;
      if (days > 36524) { gy += 100 * Math.floor(--days / 36524); days %= 36524; if (days >= 365) days++; }
      gy += 4 * Math.floor(days / 1461); days %= 1461;
      if (days > 365) { gy += Math.floor((days - 1) / 365); days = (days - 1) % 365; }
      let gd: number, gm: number;
      let gi = [0, 31, (gy % 4 === 0 && gy % 100 !== 0) || (gy % 400 === 0) ? 29 : 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31];
      gm = 0; for (gm = 0; gm < 13 && days >= gi[gm]; gm++) days -= gi[gm];
      if (gm === 0) { gm = 12; gy--; }
      gd = days + 1;
      return { gy, gm, gd };
    };
    const jalaliMonthDays = (jy: number, jm: number) => { if (jm <= 6) return 31; if (jm <= 11) return 30; return [1,5,9,13,17,22,26,30].includes(jy % 33) ? 30 : 29; };
    const jalaliToJdn = (jy: number, jm: number, jd: number) => {
      const { gy, gm, gd } = j2g(jy, jm, jd);
      const d = new Date(gy, gm - 1, gd);
      return Math.floor(d.getTime() / 86400000);
    };
    const jdnToJalali = (jdn: number) => {
      const d = new Date(jdn * 86400000);
      return g2j(d.getFullYear(), d.getMonth() + 1, d.getDate());
    };

    const parseDateInput = (val: string): { y: number; m: number; d: number } | null => {
      const parts = val.replace(/[\/\-\.]/g, "/").split("/").map(s => parseInt(s));
      if (parts.length === 3 && parts.every(n => !isNaN(n))) return { y: parts[0], m: parts[1], d: parts[2] };
      return null;
    };

    const fieldStyle: React.CSSProperties = { background: "rgba(255,255,255,.08)", border: "1px solid rgba(201,168,76,.3)", borderRadius: 10, color: "#e8d5a3", padding: "12px 16px", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 14, width: "100%", textAlign: "center" };
    const resultBoxStyle: React.CSSProperties = { background: "rgba(201,168,76,.08)", border: "1px solid rgba(201,168,76,.25)", borderRadius: 12, padding: "16px 20px", marginTop: 16, textAlign: "center" };

    // تبدیل تاریخ
    let convertResult = "";
    const dp = parseDateInput(dateInput);
    if (dp) {
      if (convertType === "toShamsi") {
        const { jy, jm, jd } = g2j(dp.y, dp.m, dp.d);
        convertResult = `${jy}/${String(jm).padStart(2, "0")}/${String(jd).padStart(2, "0")}`;
      } else {
        const { gy, gm, gd } = j2g(dp.y, dp.m, dp.d);
        convertResult = `${gy}/${String(gm).padStart(2, "0")}/${String(gd).padStart(2, "0")}`;
      }
    }

    // محاسبه سن
    let ageResult = "";
    const ap = parseDateInput(ageInput);
    if (ap) {
      const { gy, gm, gd } = j2g(ap.y, ap.m, ap.d);
      const birth = new Date(gy, gm - 1, gd);
      const now = new Date();
      let years = now.getFullYear() - birth.getFullYear();
      let months2 = now.getMonth() - birth.getMonth();
      let days2 = now.getDate() - birth.getDate();
      if (days2 < 0) { months2--; days2 += new Date(now.getFullYear(), now.getMonth(), 0).getDate(); }
      if (months2 < 0) { years--; months2 += 12; }
      ageResult = `${years} سال و ${months2} ماه و ${days2} روز`;
    }

    // فاصله تاریخ
    let distResult = "";
    const ddp = parseDateInput(distInput);
    const ddn = parseInt(distDays);
    if (ddp && !isNaN(ddn)) {
      const { gy, gm, gd } = j2g(ddp.y, ddp.m, ddp.d);
      const base = new Date(gy, gm - 1, gd);
      base.setDate(base.getDate() + ddn);
      const r = g2j(base.getFullYear(), base.getMonth() + 1, base.getDate());
      distResult = `${r.jy}/${String(r.jm).padStart(2, "0")}/${String(r.jd).padStart(2, "0")}`;
    }

    // منوی زیرمجموعه تاریخ
    if (dateMode === "") {
      return (
        <div className="page-section">
          <div style={{ display: "flex", alignItems: "center", gap: 12, marginBottom: 28 }}>
            <button onClick={() => setMode("")} style={{ width: 42, height: 42, background: "rgba(255,255,255,.06)", border: "1px solid rgba(201,168,76,.25)", borderRadius: 10, cursor: "pointer", display: "flex", alignItems: "center", justifyContent: "center", fontSize: 20, color: "#c9a84c", fontFamily: "'Vazirmatn',Tahoma,sans-serif" }}>→</button>
            <div style={{ width: 42, height: 42, background: "linear-gradient(135deg,#c9a84c,#a07830)", borderRadius: 10, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 22 }}>📅</div>
            <div><h2 style={{ color: "#f0d98a", fontSize: 22, fontWeight: 800 }}>محاسبات تاریخ</h2><p style={{ color: "#5a7a9a", fontSize: 12 }}>تبدیل تاریخ، محاسبه سن و فاصله تاریخ</p></div>
          </div>
          <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fill,minmax(220px,1fr))", gap: 20, maxWidth: 900 }}>
            {[
              { id: "convert" as const, icon: "🔄", title: "تبدیل تاریخ", sub: "شمسی به میلادی و بالعکس", color: "#34d399", border: "rgba(5,150,105,.3)" },
              { id: "age" as const, icon: "🎂", title: "محاسبه سن", sub: "محاسبه سن بر اساس تاریخ تولد", color: "#93c5fd", border: "rgba(96,165,250,.3)" },
              { id: "distance" as const, icon: "📏", title: "فاصله تاریخ با روز", sub: "اضافه یا کم کردن روز از تاریخ", color: "#f0d98a", border: "rgba(201,168,76,.3)" },
            ].map(item => (
              <button key={item.id} onClick={() => setDateMode(item.id)} style={{ background: "linear-gradient(145deg,rgba(15,35,71,.9),rgba(10,22,40,.95))", border: `2px solid ${item.border}`, borderRadius: 18, padding: "32px 22px", cursor: "pointer", transition: "all .3s", display: "flex", flexDirection: "column", alignItems: "center", gap: 14, textAlign: "center", fontFamily: "'Vazirmatn',Tahoma,sans-serif" }} onMouseEnter={e => { (e.currentTarget as HTMLElement).style.transform = "translateY(-6px)"; (e.currentTarget as HTMLElement).style.boxShadow = `0 12px 35px ${item.border}`; }} onMouseLeave={e => { (e.currentTarget as HTMLElement).style.transform = "translateY(0)"; (e.currentTarget as HTMLElement).style.boxShadow = "none"; }}>
                <div style={{ width: 56, height: 56, background: `${item.color}22`, border: `1px solid ${item.color}44`, borderRadius: 14, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 28 }}>{item.icon}</div>
                <div><div style={{ color: item.color, fontWeight: 800, fontSize: 16 }}>{item.title}</div><div style={{ color: "#5a7a9a", fontSize: 12, marginTop: 4 }}>{item.sub}</div></div>
              </button>
            ))}
          </div>
        </div>
      );
    }

    return (
      <div className="page-section">
        <div style={{ display: "flex", alignItems: "center", gap: 12, marginBottom: 28 }}>
          <button onClick={() => setDateMode("")} style={{ width: 42, height: 42, background: "rgba(255,255,255,.06)", border: "1px solid rgba(201,168,76,.25)", borderRadius: 10, cursor: "pointer", display: "flex", alignItems: "center", justifyContent: "center", fontSize: 20, color: "#c9a84c", fontFamily: "'Vazirmatn',Tahoma,sans-serif" }}>→</button>
          <div style={{ width: 42, height: 42, background: "linear-gradient(135deg,#c9a84c,#a07830)", borderRadius: 10, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 22 }}>📅</div>
          <div><h2 style={{ color: "#f0d98a", fontSize: 22, fontWeight: 800 }}>{dateMode === "convert" ? "تبدیل تاریخ" : dateMode === "age" ? "محاسبه سن" : "فاصله تاریخ با روز"}</h2></div>
        </div>

        <div style={{ maxWidth: 500, margin: "0 auto" }}>
          {/* تبدیل تاریخ */}
          {dateMode === "convert" && (
            <div style={{ background: "rgba(10,22,40,.7)", border: "1px solid rgba(5,150,105,.2)", borderRadius: 18, padding: 24 }}>
              <div style={{ display: "flex", gap: 8, marginBottom: 20 }}>
                <button onClick={() => setConvertType("toShamsi")} style={{ flex: 1, padding: "10px 16px", borderRadius: 10, border: "none", cursor: "pointer", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 13, fontWeight: 700, background: convertType === "toShamsi" ? "linear-gradient(135deg,#059669,#047857)" : "rgba(255,255,255,.06)", color: convertType === "toShamsi" ? "#fff" : "#9bb5d4" }}>میلادی ← شمسی</button>
                <button onClick={() => setConvertType("toMiladi")} style={{ flex: 1, padding: "10px 16px", borderRadius: 10, border: "none", cursor: "pointer", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 13, fontWeight: 700, background: convertType === "toMiladi" ? "linear-gradient(135deg,#2563eb,#1d4ed8)" : "rgba(255,255,255,.06)", color: convertType === "toMiladi" ? "#fff" : "#9bb5d4" }}>شمسی ← میلادی</button>
              </div>
              <div style={{ marginBottom: 8 }}><label style={{ color: "#9bb5d4", fontSize: 12 }}>{convertType === "toShamsi" ? "تاریخ میلادی (مثال: 2025/07/15)" : "تاریخ شمسی (مثال: 1404/04/24)"}</label></div>
              <input type="text" value={dateInput} onChange={e => setDateInput(formatDateTyping(e.target.value))} placeholder={convertType === "toShamsi" ? "2025/07/15" : "1404/04/24"} dir="ltr" style={fieldStyle} />
              {convertResult && <div style={resultBoxStyle}><div style={{ color: "#5a7a9a", fontSize: 12, marginBottom: 6 }}>{convertType === "toShamsi" ? "تاریخ شمسی معادل:" : "تاریخ میلادی معادل:"}</div><div style={{ color: "#f0d98a", fontSize: 28, fontWeight: 800, direction: "ltr" }}>{convertResult}</div></div>}
            </div>
          )}

          {/* محاسبه سن */}
          {dateMode === "age" && (
            <div style={{ background: "rgba(10,22,40,.7)", border: "1px solid rgba(96,165,250,.2)", borderRadius: 18, padding: 24 }}>
              <div style={{ marginBottom: 8 }}><label style={{ color: "#9bb5d4", fontSize: 12 }}>تاریخ تولد شمسی (مثال: 1370/06/15)</label></div>
              <input type="text" value={ageInput} onChange={e => setAgeInput(formatDateTyping(e.target.value))} placeholder="1370/06/15" dir="ltr" style={fieldStyle} />
              {ageResult && <div style={resultBoxStyle}><div style={{ color: "#5a7a9a", fontSize: 12, marginBottom: 6 }}>سن تا امروز:</div><div style={{ color: "#93c5fd", fontSize: 24, fontWeight: 800 }}>{ageResult}</div></div>}
            </div>
          )}

          {/* فاصله تاریخ با روز */}
          {dateMode === "distance" && (
            <div style={{ background: "rgba(10,22,40,.7)", border: "1px solid rgba(201,168,76,.2)", borderRadius: 18, padding: 24 }}>
              <div style={{ marginBottom: 8 }}><label style={{ color: "#9bb5d4", fontSize: 12 }}>تاریخ شمسی (مثال: 1404/04/24)</label></div>
              <input type="text" value={distInput} onChange={e => setDistInput(formatDateTyping(e.target.value))} placeholder="1404/04/24" dir="ltr" style={fieldStyle} />
              <div style={{ marginTop: 14, marginBottom: 8 }}><label style={{ color: "#9bb5d4", fontSize: 12 }}>تعداد روز (مثبت = بعد، منفی = قبل)</label></div>
              <input type="number" value={distDays} onChange={e => setDistDays(e.target.value)} placeholder="مثال: 10 یا -5" dir="ltr" style={fieldStyle} />
              {distResult && <div style={resultBoxStyle}><div style={{ color: "#5a7a9a", fontSize: 12, marginBottom: 6 }}>تاریخ محاسبه‌شده:</div><div style={{ color: "#f0d98a", fontSize: 28, fontWeight: 800, direction: "ltr" }}>{distResult}</div></div>}
            </div>
          )}
        </div>
      </div>
    );
  }

  const isSeporde = mode === "seporde";
  const accentColor = isSeporde ? "#34d399" : "#93c5fd";
  const borderColor = isSeporde ? "rgba(5,150,105,.3)" : "rgba(96,165,250,.3)";

  return (
    <div className="page-section">
      <div style={{ display: "flex", alignItems: "center", gap: 12, marginBottom: 28 }}>
        <button onClick={() => setMode("")} style={{ width: 42, height: 42, background: "rgba(255,255,255,.06)", border: "1px solid rgba(201,168,76,.25)", borderRadius: 10, cursor: "pointer", display: "flex", alignItems: "center", justifyContent: "center", fontSize: 20, color: "#c9a84c", fontFamily: "'Vazirmatn',Tahoma,sans-serif" }}>→</button>
        <div style={{ width: 42, height: 42, background: isSeporde ? "linear-gradient(135deg,#34d399,#059669)" : "linear-gradient(135deg,#60a5fa,#2563eb)", borderRadius: 10, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 22 }}>{isSeporde ? "💰" : "🏦"}</div>
        <div><h2 style={{ color: "#f0d98a", fontSize: 22, fontWeight: 800 }}>{isSeporde ? "محاسبه سود سپرده" : "محاسبه اقساط تسهیلات"}</h2><p style={{ color: "#5a7a9a", fontSize: 12 }}>{isSeporde ? "محاسبه سود سپرده بانکی" : "محاسبه مبلغ هر قسط وام"}</p></div>
      </div>

      <div style={{ maxWidth: 500, margin: "0 auto" }}>
        <div style={{ background: "rgba(10,22,40,.7)", border: `2px solid ${borderColor}`, borderRadius: 20, padding: 24, marginBottom: 24 }}>
          <div style={{ display: "flex", flexDirection: "column", gap: 16 }}>
            <div style={{ display: "flex", flexDirection: "column", gap: 6 }}>
              <label style={{ color: "#9bb5d4", fontSize: 12, fontWeight: 600 }}>{isSeporde ? "مبلغ سپرده (ریال)" : "مبلغ تسهیلات (ریال)"}</label>
              <input type="text" value={p > 0 ? fmtR(p) : principal} onChange={e => setPrincipal(String(toN(e.target.value.replace(/[^0-9۰-۹٠-٩]/g, ""))))} placeholder="مبلغ را وارد کنید" dir="ltr" style={fieldStyle} />
              {p > 0 && <div style={{ color: accentColor, fontSize: 11, textAlign: "center" }}>{numToWords(p)} ریال</div>}
            </div>
            <div style={{ display: "flex", flexDirection: "column", gap: 6 }}>
              <label style={{ color: "#9bb5d4", fontSize: 12, fontWeight: 600 }}>نرخ سود سالانه (درصد)</label>
              <input type="number" value={rate} onChange={e => setRate(e.target.value)} placeholder="مثال: ۲۳" style={fieldStyle} />
            </div>
            <div style={{ display: "flex", flexDirection: "column", gap: 6 }}>
              <label style={{ color: "#9bb5d4", fontSize: 12, fontWeight: 600 }}>مدت ({isSeporde ? "ماه" : "تعداد اقساط"})</label>
              <input type="number" value={months} onChange={e => setMonths(e.target.value)} placeholder="مثال: ۱۲" style={fieldStyle} />
            </div>
          </div>
        </div>

        {/* نتیجه */}
        {p > 0 && r > 0 && m > 0 && (
          <div style={{ background: "rgba(10,22,40,.7)", border: `2px solid ${borderColor}`, borderRadius: 20, padding: 24, animation: "fadeIn .3s ease" }}>
            <div style={{ color: accentColor, fontWeight: 800, fontSize: 16, marginBottom: 16, textAlign: "center" }}>{isSeporde ? "📊 نتیجه محاسبه سپرده" : "📊 نتیجه محاسبه تسهیلات"}</div>
            <div style={{ display: "flex", flexDirection: "column", gap: 10 }}>
              {isSeporde ? (<>
                <div style={{ display: "flex", justifyContent: "space-between", padding: "10px 14px", background: "rgba(255,255,255,.04)", borderRadius: 10 }}><span style={{ color: "#6a8aaa", fontSize: 13 }}>مبلغ سپرده</span><span style={{ color: "#e8d5a3", fontWeight: 700, direction: "ltr" }}>{fmtR(p)} ریال</span></div>
                <div style={{ display: "flex", justifyContent: "space-between", padding: "10px 14px", background: "rgba(255,255,255,.04)", borderRadius: 10 }}><span style={{ color: "#6a8aaa", fontSize: 13 }}>نرخ سود سالانه</span><span style={{ color: "#e8d5a3", fontWeight: 700 }}>{r}%</span></div>
                <div style={{ display: "flex", justifyContent: "space-between", padding: "10px 14px", background: "rgba(255,255,255,.04)", borderRadius: 10 }}><span style={{ color: "#6a8aaa", fontSize: 13 }}>مدت سپرده</span><span style={{ color: "#e8d5a3", fontWeight: 700 }}>{m} ماه</span></div>
                <div style={{ display: "flex", justifyContent: "space-between", padding: "10px 14px", background: "rgba(96,165,250,.1)", borderRadius: 10, border: "1px solid rgba(96,165,250,.25)" }}><span style={{ color: "#93c5fd", fontSize: 14, fontWeight: 700 }}>سود ماهانه</span><span style={{ color: "#93c5fd", fontWeight: 800, fontSize: 16, direction: "ltr" }}>{fmtR(Math.round(monthlySepordeProfit))} ریال</span></div>
                <div style={{ display: "flex", justifyContent: "space-between", padding: "10px 14px", background: "rgba(5,150,105,.1)", borderRadius: 10, border: "1px solid rgba(5,150,105,.25)" }}><span style={{ color: "#86efac", fontSize: 14, fontWeight: 700 }}>سود کلی قرارداد</span><span style={{ color: "#86efac", fontWeight: 800, fontSize: 16, direction: "ltr" }}>{fmtR(sepordeProfit)} ریال</span></div>
                <div style={{ display: "flex", justifyContent: "space-between", padding: "12px 14px", background: "linear-gradient(90deg,rgba(201,168,76,.2),rgba(201,168,76,.05))", borderRadius: 10, border: "1px solid rgba(201,168,76,.3)" }}><span style={{ color: "#f0d98a", fontSize: 14, fontWeight: 800 }}>💰 مبلغ نهایی</span><span style={{ color: "#f0d98a", fontWeight: 800, fontSize: 18, direction: "ltr" }}>{fmtR(sepordeTotal)} ریال</span></div>
              </>) : (<>
                <div style={{ display: "flex", justifyContent: "space-between", padding: "10px 14px", background: "rgba(255,255,255,.04)", borderRadius: 10 }}><span style={{ color: "#6a8aaa", fontSize: 13 }}>مبلغ تسهیلات</span><span style={{ color: "#e8d5a3", fontWeight: 700, direction: "ltr" }}>{fmtR(p)} ریال</span></div>
                <div style={{ display: "flex", justifyContent: "space-between", padding: "10px 14px", background: "rgba(255,255,255,.04)", borderRadius: 10 }}><span style={{ color: "#6a8aaa", fontSize: 13 }}>نرخ سود سالانه</span><span style={{ color: "#e8d5a3", fontWeight: 700 }}>{r}%</span></div>
                <div style={{ display: "flex", justifyContent: "space-between", padding: "10px 14px", background: "rgba(255,255,255,.04)", borderRadius: 10 }}><span style={{ color: "#6a8aaa", fontSize: 13 }}>تعداد اقساط</span><span style={{ color: "#e8d5a3", fontWeight: 700 }}>{m} ماه</span></div>
                <div style={{ display: "flex", justifyContent: "space-between", padding: "10px 14px", background: "rgba(96,165,250,.1)", borderRadius: 10, border: "1px solid rgba(96,165,250,.25)" }}><span style={{ color: "#93c5fd", fontSize: 14, fontWeight: 700 }}>مبلغ هر قسط</span><span style={{ color: "#93c5fd", fontWeight: 800, fontSize: 16, direction: "ltr" }}>{fmtR(installment)} ریال</span></div>
                <div style={{ display: "flex", justifyContent: "space-between", padding: "10px 14px", background: "rgba(255,255,255,.04)", borderRadius: 10 }}><span style={{ color: "#6a8aaa", fontSize: 13 }}>جمع کل بازپرداخت</span><span style={{ color: "#e8d5a3", fontWeight: 700, direction: "ltr" }}>{fmtR(totalPayback)} ریال</span></div>
                <div style={{ display: "flex", justifyContent: "space-between", padding: "10px 14px", background: "rgba(248,113,113,.08)", borderRadius: 10, border: "1px solid rgba(248,113,113,.2)" }}><span style={{ color: "#f87171", fontSize: 13, fontWeight: 700 }}>سود بانک</span><span style={{ color: "#f87171", fontWeight: 700, direction: "ltr" }}>{fmtR(totalProfit)} ریال</span></div>
                <div style={{ display: "flex", justifyContent: "space-between", padding: "12px 14px", background: "linear-gradient(90deg,rgba(201,168,76,.2),rgba(201,168,76,.05))", borderRadius: 10, border: "1px solid rgba(201,168,76,.3)" }}><span style={{ color: "#f0d98a", fontSize: 14, fontWeight: 800 }}>💰 مبلغ هر قسط</span><span style={{ color: "#f0d98a", fontWeight: 800, fontSize: 18, direction: "ltr" }}>{fmtR(installment)} ریال</span></div>
              </>)}
            </div>
          </div>
        )}
      </div>
    </div>
  );
}

// ══════════════════════════════════════════════════════════════════════════════
// SANAD HESABDARI PAGE — صدور اسناد حسابداری
// ══════════════════════════════════════════════════════════════════════════════
function SanadHesabdariPage({ onPrint }: { onPrint: (data: any) => void }) {
  const stg: Settings = load(SETTINGS_KEY, defaultSettings);
  const sibaeiData: { codeSarfasl: string; codeSibaei: string; nameSarfasl: string }[] = load(SIBAEI_KEY, []);
  const saymaData: { codeSarfasl: string; codeSayma: string; nameSarfasl: string }[] = load("bank_sayma_v1", []);
  const [operationType, setOperationType] = useState("سند سایما");
  const [bedType, setBedType] = useState<"account" | "sarfasl">("sarfasl");
  const [besType, setBesType] = useState<"account" | "sarfasl">("sarfasl");
  const [saymaCode, setSaymaCode] = useState("");
  const [bedAccount, setBedAccount] = useState("");
  const [bedAccountName, setBedAccountName] = useState("");
  const [bedCode, setBedCode] = useState("");
  const [besAccount, setBesAccount] = useState("");
  const [besAccountName, setBesAccountName] = useState("");
  const [besCode, setBesCode] = useState("");
  const [amount, setAmount] = useState("");
  const [desc, setDesc] = useState("");

  const normalize = (v: string) => String(v || "").replace(/[‌\s\-_:/\\|،,.؛;]/g, "").replace(/[ي]/g, "ی").replace(/[ك]/g, "ک").trim();

  const findSibaei = (query: string) => {
    const q = normalize(query);
    if (!q) return null;
    return sibaeiData.find((r) => normalize(r.codeSarfasl) === q || normalize(r.codeSibaei) === q || normalize(r.nameSarfasl).includes(q));
  };

  const findSayma = (query: string) => {
    const q = normalize(query);
    if (!q) return null;
    return saymaData.find((r) => normalize(r.codeSarfasl) === q || normalize(r.codeSayma) === q || normalize(r.nameSarfasl).includes(q));
  };

  const bedLookup = findSibaei(bedCode);
  const besLookup = findSibaei(besCode);
  const saymaLookup = findSayma(saymaCode);
  const amountNum = toN(amount);

  const fieldStyle: React.CSSProperties = { background: "rgba(255,255,255,.08)", border: "1px solid rgba(201,168,76,.3)", borderRadius: 8, color: "#e8d5a3", padding: "10px 14px", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 13, width: "100%" };

  const renderSide = (
    side: "bed" | "bes",
    type: "account" | "sarfasl",
    setType: (t: "account" | "sarfasl") => void,
    account: string, setAccount: (v: string) => void,
    accountName: string, setAccountName: (v: string) => void,
    code: string, setCode: (v: string) => void,
    lookup: typeof bedLookup,
    color: string, borderCol: string
  ) => (
    <div style={{ background: `${color}08`, border: `2px solid ${borderCol}`, borderRadius: 16, padding: 18, marginBottom: 16 }}>
      <div style={{ color, fontWeight: 800, fontSize: 15, marginBottom: 14, textAlign: "center" }}>{side === "bed" ? "بدهکار" : "بستانکار"}</div>
      <div style={{ display: "flex", gap: 6, marginBottom: 14 }}>
        {(["account", "sarfasl"] as const).map((t) => (
          <button key={t} onClick={() => setType(t)} style={{ flex: 1, padding: "8px 6px", borderRadius: 8, cursor: "pointer", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 11, fontWeight: 700, background: type === t ? `${color}25` : "rgba(255,255,255,.05)", color: type === t ? color : "#9bb5d4", border: type === t ? `1px solid ${color}` : "1px solid rgba(255,255,255,.1)", transition: "all .2s" }}>
            {t === "account" ? "شماره حساب" : "کد سرفصل"}
          </button>
        ))}
      </div>
      {type === "account" && (
        <div style={{ display: "flex", flexDirection: "column", gap: 10 }}>
          <div style={{ display: "flex", flexDirection: "column", gap: 4 }}>
            <label style={{ color: "#9bb5d4", fontSize: 11 }}>شماره حساب</label>
            <input type="text" value={account} onChange={(e) => setAccount(e.target.value)} placeholder="شماره حساب" dir="ltr" style={{ ...fieldStyle, textAlign: "center" }} />
          </div>
          <div style={{ display: "flex", flexDirection: "column", gap: 4 }}>
            <label style={{ color: "#9bb5d4", fontSize: 11 }}>نام صاحب حساب</label>
            <input type="text" value={accountName} onChange={(e) => setAccountName(e.target.value)} placeholder="نام و نام خانوادگی" style={fieldStyle} />
          </div>
        </div>
      )}
      {type === "sarfasl" && (
        <div style={{ display: "flex", flexDirection: "column", gap: 10 }}>
          <div style={{ display: "flex", flexDirection: "column", gap: 4 }}>
            <label style={{ color: "#9bb5d4", fontSize: 11 }}>کد سرفصل / کد سیبایی / نام سرفصل</label>
            <input type="text" value={code} onChange={(e) => setCode(e.target.value)} placeholder="جستجو در کدهای سیبایی..." dir="ltr" style={{ ...fieldStyle, textAlign: "center" }} />
          </div>
          {lookup && (
            <div style={{ background: "rgba(255,255,255,.05)", borderRadius: 8, padding: "10px 12px", fontSize: 12, border: `1px solid ${borderCol}` }}>
              <div><span style={{ color: "#6a8aaa" }}>نام سرفصل: </span><b style={{ color: "#e8d5a3" }}>{lookup.nameSarfasl}</b></div>
              <div><span style={{ color: "#6a8aaa" }}>کد سرفصل: </span><b style={{ color: "#93c5fd", direction: "ltr" }}>{lookup.codeSarfasl}</b></div>
              <div><span style={{ color: "#6a8aaa" }}>کد سیبایی: </span><b style={{ color: "#c084fc", direction: "ltr" }}>{lookup.codeSibaei}</b></div>
            </div>
          )}
          {code && !lookup && <div style={{ color: "#f87171", fontSize: 11 }}>⚠️ یافت نشد — در جدول کدهای سیبایی (تنظیمات) جستجو شد</div>}
        </div>
      )}
    </div>
  );

  const handlePrint = () => {
    if (amountNum <= 0) { alert("لطفاً مبلغ را وارد کنید"); return; }
    const bedInfo = bedType === "account" ? { type: "customer" as const, accountNo: bedAccount, accountName: bedAccountName, counterName: "", counterCode: "", counterSibaei: "" } : { type: "sarfasl" as const, counterName: bedLookup?.nameSarfasl || "", counterCode: bedLookup?.codeSarfasl || bedCode, counterSibaei: bedLookup?.codeSibaei || "", accountNo: "", accountName: "" };
    const besInfo = besType === "account" ? { type: "customer" as const, accountNo: besAccount, accountName: besAccountName, counterName: "", counterCode: "", counterSibaei: "" } : { type: "sarfasl" as const, counterName: besLookup?.nameSarfasl || "", counterCode: besLookup?.codeSarfasl || besCode, counterSibaei: besLookup?.codeSibaei || "", accountNo: "", accountName: "" };
    onPrint({
      row: { nameSarfasl: bedInfo.counterName || bedInfo.accountName, codeSarfasl: bedInfo.counterCode || bedInfo.accountNo, codeSibaei: bedInfo.counterSibaei || "", mablagh: String(amountNum) },
      isPositive: true, absMablagh: amountNum, type: bedInfo.type,
      counterName: besInfo.counterName || besInfo.accountName, counterCode: besInfo.counterCode || besInfo.accountNo, counterSibaei: besInfo.counterSibaei,
      accountNo: besInfo.accountNo, accountName: besInfo.accountName, desc,
      saymaInfo: operationType === "سند سایما" && saymaLookup ? { codeSarfasl: saymaLookup.codeSarfasl, nameSarfasl: saymaLookup.nameSarfasl, codeSayma: saymaLookup.codeSayma } : undefined,
    });
    setTimeout(() => window.print(), 300);
  };

  return (
    <div className="page-section">
      <div style={{ display: "flex", alignItems: "center", gap: 12, marginBottom: 28 }}>
        <div style={{ width: 42, height: 42, background: "linear-gradient(135deg,#60a5fa,#2563eb)", borderRadius: 10, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 22 }}>🧮</div>
        <div><h2 style={{ color: "#f0d98a", fontSize: 22, fontWeight: 800 }}>صدور اسناد حسابداری</h2><p style={{ color: "#5a7a9a", fontSize: 12 }}>ثبت سند حسابداری با بدهکار و بستانکار</p></div>
      </div>

      <div style={{ maxWidth: 650, margin: "0 auto" }}>
        {/* نوع عملیات */}
        <div style={{ background: "rgba(10,22,40,.7)", border: "1px solid rgba(201,168,76,.2)", borderRadius: 16, padding: 20, marginBottom: 20 }}>
          <div style={{ display: "flex", alignItems: "center", gap: 12, marginBottom: 14 }}>
            <span style={{ fontSize: 20 }}>📋</span>
            <div style={{ color: "#f0d98a", fontWeight: 700, fontSize: 15 }}>نوع عملیات</div>
          </div>
          <select value={operationType} onChange={(e) => setOperationType(e.target.value)} style={{ ...fieldStyle, cursor: "pointer", background: "rgba(15,35,71,.9)", fontSize: 14, fontWeight: 700 }}>
            <option value="سند سایما">سند سایما</option>
            <option value="سند کارمزد">سند کارمزد</option>
            <option value="واریز حقوق">واریز حقوق</option>
            <option value="انتقالی">انتقالی</option>
          </select>
        </div>

        {/* مبلغ */}
        <div style={{ background: "rgba(10,22,40,.7)", border: "1px solid rgba(201,168,76,.3)", borderRadius: 16, padding: 20, marginBottom: 20 }}>
          <div style={{ display: "flex", alignItems: "center", gap: 12, marginBottom: 14 }}>
            <span style={{ fontSize: 20 }}>💰</span>
            <div style={{ color: "#f0d98a", fontWeight: 700, fontSize: 15 }}>مبلغ سند</div>
          </div>
          <input type="text" value={amountNum > 0 ? fmtR(amountNum) : amount} onChange={(e) => setAmount(String(toN(e.target.value.replace(/[^0-9۰-۹٠-٩]/g, ""))))} placeholder="مبلغ را وارد کنید" dir="ltr" style={{ ...fieldStyle, fontSize: 18, fontWeight: 800, textAlign: "center", color: "#f0d98a" }} />
          {amountNum > 0 && <div style={{ color: "#c9a84c", fontSize: 12, textAlign: "center", marginTop: 8 }}>{numToWords(amountNum)} ریال</div>}
        </div>

        {/* کد قالب سایما — فقط وقتی سند سایما انتخاب شده */}
        {operationType === "سند سایما" && (
          <div style={{ background: "rgba(37,99,235,.08)", border: "2px solid rgba(37,99,235,.3)", borderRadius: 16, padding: 20, marginBottom: 20 }}>
            <div style={{ display: "flex", alignItems: "center", gap: 12, marginBottom: 14 }}>
              <span style={{ fontSize: 20 }}>🔗</span>
              <div style={{ color: "#60a5fa", fontWeight: 700, fontSize: 15 }}>کد قالب سایما</div>
            </div>
            <input type="text" value={saymaCode} onChange={(e) => setSaymaCode(e.target.value)} placeholder="کد قالب سایما را وارد کنید..." dir="ltr" style={{ ...fieldStyle, fontSize: 14, fontWeight: 700, textAlign: "center", border: "1px solid rgba(37,99,235,.3)" }} />
            {saymaLookup && (
              <div style={{ background: "rgba(255,255,255,.05)", borderRadius: 10, padding: "12px 14px", fontSize: 12, border: "1px solid rgba(37,99,235,.25)", marginTop: 12 }}>
                <div><span style={{ color: "#6a8aaa" }}>قالب: </span><b style={{ color: "#93c5fd", direction: "ltr" }}>{saymaLookup.codeSarfasl}</b></div>
                <div><span style={{ color: "#6a8aaa" }}>شرح قالب: </span><b style={{ color: "#e8d5a3" }}>{saymaLookup.nameSarfasl}</b></div>
                <div><span style={{ color: "#6a8aaa" }}>کد قالب: </span><b style={{ color: "#60a5fa", direction: "ltr" }}>{saymaLookup.codeSayma}</b></div>
              </div>
            )}
            {saymaCode && !saymaLookup && <div style={{ color: "#f87171", fontSize: 11, marginTop: 8 }}>⚠️ یافت نشد — در جدول قالب‌های سایما (تنظیمات) جستجو شد</div>}
          </div>
        )}

        {/* بدهکار */}
        {renderSide("bed", bedType, setBedType, bedAccount, setBedAccount, bedAccountName, setBedAccountName, bedCode, setBedCode, bedLookup, "#34d399", "rgba(5,150,105,.3)")}

        {/* بستانکار */}
        {renderSide("bes", besType, setBesType, besAccount, setBesAccount, besAccountName, setBesAccountName, besCode, setBesCode, besLookup, "#f87171", "rgba(220,38,38,.3)")}

        {/* توضیحات */}
        <div style={{ background: "rgba(10,22,40,.7)", border: "1px solid rgba(201,168,76,.2)", borderRadius: 16, padding: 20, marginBottom: 20 }}>
          <div style={{ display: "flex", alignItems: "center", gap: 12, marginBottom: 14 }}>
            <span style={{ fontSize: 20 }}>📝</span>
            <div style={{ color: "#f0d98a", fontWeight: 700, fontSize: 15 }}>توضیحات سند</div>
          </div>
          <textarea value={desc} onChange={(e) => setDesc(e.target.value)} placeholder="توضیحات مربوط به این سند..." rows={3} style={{ ...fieldStyle, resize: "vertical", textAlign: "right" }} />
        </div>

        {/* نوع عملیات نمایشی */}
        <div style={{ background: "rgba(201,168,76,.1)", border: "1px solid rgba(201,168,76,.2)", borderRadius: 10, padding: "10px 16px", marginBottom: 20, display: "flex", justifyContent: "space-between", fontSize: 13 }}>
          <span style={{ color: "#6a8aaa" }}>نوع عملیات:</span>
          <span style={{ color: "#f0d98a", fontWeight: 700 }}>{operationType}</span>
        </div>

        {/* شعبه و تاریخ */}
        <div style={{ display: "flex", gap: 12, marginBottom: 20, fontSize: 12 }}>
          <div style={{ flex: 1, background: "rgba(255,255,255,.04)", borderRadius: 8, padding: "8px 12px" }}><span style={{ color: "#6a8aaa" }}>شعبه: </span><b style={{ color: "#e8d5a3" }}>{stg.branchName}</b></div>
          <div style={{ flex: 1, background: "rgba(255,255,255,.04)", borderRadius: 8, padding: "8px 12px" }}><span style={{ color: "#6a8aaa" }}>تاریخ: </span><b style={{ color: "#e8d5a3" }}>{todayStr()}</b></div>
        </div>

        {/* دکمه چاپ */}
        <button onClick={handlePrint} style={{ width: "100%", background: amountNum > 0 ? "linear-gradient(135deg,#059669,#047857)" : "rgba(255,255,255,.05)", color: amountNum > 0 ? "#fff" : "#5a7a9a", border: "none", borderRadius: 14, padding: "16px 28px", cursor: amountNum > 0 ? "pointer" : "not-allowed", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 16, fontWeight: 800, display: "flex", alignItems: "center", justifyContent: "center", gap: 10, boxShadow: amountNum > 0 ? "0 6px 20px rgba(5,150,105,.3)" : "none" }}>🖨️ چاپ سند حسابداری</button>
      </div>
    </div>
  );
}

// ══════════════════════════════════════════════════════════════════════════════
// SANAD PAGE — صدور سند
// ══════════════════════════════════════════════════════════════════════════════
function SanadPage({ setPage }: { setPage: (p: Page) => void }) {
  return (
    <div className="page-section">
      <div style={{ display: "flex", alignItems: "center", gap: 12, marginBottom: 28 }}>
        <div style={{ width: 42, height: 42, background: "linear-gradient(135deg,#c9a84c,#a07830)", borderRadius: 10, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 22 }}>📋</div>
        <div><h2 style={{ color: "#f0d98a", fontSize: 22, fontWeight: 800 }}>صدور سند</h2><p style={{ color: "#5a7a9a", fontSize: 12 }}>صدور اسناد بانکی و حسابداری</p></div>
      </div>

      <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 20, maxWidth: 600 }}>
        <button onClick={() => setPage("sanadBanki" as Page)} style={{ background: "linear-gradient(145deg,rgba(15,35,71,.9),rgba(10,22,40,.95))", border: "2px solid rgba(201,168,76,.3)", borderRadius: 18, padding: "32px 22px", cursor: "pointer", transition: "all .3s", display: "flex", flexDirection: "column", alignItems: "center", gap: 14, textAlign: "center", fontFamily: "'Vazirmatn',Tahoma,sans-serif" }} onMouseEnter={e => { (e.currentTarget as HTMLElement).style.transform = "translateY(-6px)"; (e.currentTarget as HTMLElement).style.borderColor = "rgba(201,168,76,.7)"; (e.currentTarget as HTMLElement).style.boxShadow = "0 12px 35px rgba(201,168,76,.2)"; }} onMouseLeave={e => { (e.currentTarget as HTMLElement).style.transform = "translateY(0)"; (e.currentTarget as HTMLElement).style.borderColor = "rgba(201,168,76,.3)"; (e.currentTarget as HTMLElement).style.boxShadow = "none"; }}>
          <div style={{ width: 64, height: 64, background: "rgba(201,168,76,.15)", border: "1px solid rgba(201,168,76,.3)", borderRadius: 16, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 32 }}>🏦</div>
          <div><div style={{ color: "#f0d98a", fontWeight: 800, fontSize: 17 }}>صدور اسناد بانکی</div><div style={{ color: "#5a7a9a", fontSize: 12, marginTop: 4 }}>ثبت و صدور اسناد عملیات بانکی</div></div>
        </button>
        <button onClick={() => setPage("sanadHesabdari" as Page)} style={{ background: "linear-gradient(145deg,rgba(15,35,71,.9),rgba(10,22,40,.95))", border: "2px solid rgba(96,165,250,.3)", borderRadius: 18, padding: "32px 22px", cursor: "pointer", transition: "all .3s", display: "flex", flexDirection: "column", alignItems: "center", gap: 14, textAlign: "center", fontFamily: "'Vazirmatn',Tahoma,sans-serif" }} onMouseEnter={e => { (e.currentTarget as HTMLElement).style.transform = "translateY(-6px)"; (e.currentTarget as HTMLElement).style.borderColor = "rgba(96,165,250,.7)"; (e.currentTarget as HTMLElement).style.boxShadow = "0 12px 35px rgba(96,165,250,.2)"; }} onMouseLeave={e => { (e.currentTarget as HTMLElement).style.transform = "translateY(0)"; (e.currentTarget as HTMLElement).style.borderColor = "rgba(96,165,250,.3)"; (e.currentTarget as HTMLElement).style.boxShadow = "none"; }}>
          <div style={{ width: 64, height: 64, background: "rgba(96,165,250,.15)", border: "1px solid rgba(96,165,250,.3)", borderRadius: 16, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 32 }}>🧮</div>
          <div><div style={{ color: "#93c5fd", fontWeight: 800, fontSize: 17 }}>صدور اسناد حسابداری</div><div style={{ color: "#5a7a9a", fontSize: 12, marginTop: 4 }}>ثبت و صدور اسناد حسابداری شعبه</div></div>
        </button>
      </div>
    </div>
  );
}

// ══════════════════════════════════════════════════════════════════════════════
// CHAKAVAK PAGE — چکاوک
// ══════════════════════════════════════════════════════════════════════════════
function ChakavakPage() {
  const [pdfFileName, setPdfFileName] = useState("");
  const [pdfPages, setPdfPages] = useState<{ page: number; text: string; tableRows: string[][]; headers: string[] }[]>([]);
  const [pdfFullText, setPdfFullText] = useState("");
  const [pdfSearch, setPdfSearch] = useState("");
  const [pdfLoading, setPdfLoading] = useState(false);
  const [pdfError, setPdfError] = useState("");
  const [viewMode, setViewMode] = useState<"table" | "text" | "debug">("table");
  const [allRows, setAllRows] = useState<string[][]>([]);
  const [allHeaders, setAllHeaders] = useState<string[]>([]);
  const [debugInfo, setDebugInfo] = useState("");

  type PdfTxtItem = { text: string; x: number; y: number; w: number; h: number; pageNum: number };
  type PdfRowGroup = { pageNum: number; y: number; cells: PdfTxtItem[] };

  const fallbackHeaders = ["شناسه", "نام صاحب حساب", "تاریخ عملیات", "وضعیت", "تاریخ سررسید", "مبلغ", "شعبه", "نام بانک", "کد بانک", "شماره چک", "شماره برگه"];

  const normalizePdfText = (value: string) => String(value || "")
    .replace(/[\u200c\u200f\u202a-\u202e]/g, " ")
    .replace(/\s+/g, " ")
    .trim();

  const groupItemsToRows = (items: PdfTxtItem[]) => {
    const sortedItems = [...items].sort((a, b) => a.y - b.y || b.x - a.x);
    const rows: PdfRowGroup[] = [];
    const yTolerance = 5;
    for (const item of sortedItems) {
      const row = rows.find((r) => Math.abs(r.y - item.y) <= yTolerance);
      if (row) row.cells.push(item);
      else rows.push({ pageNum: item.pageNum, y: item.y, cells: [item] });
    }
    rows.sort((a, b) => a.y - b.y);
    rows.forEach((row) => row.cells.sort((a, b) => b.x - a.x));
    return rows;
  };

  const rowToJoinedText = (row: PdfRowGroup) => normalizePdfText(row.cells.map((c) => c.text).join(" "));

  const isHeaderCandidate = (row: PdfRowGroup) => {
    const text = rowToJoinedText(row);
    const keywords = ["شناسه", "صاحب", "حساب", "تاریخ", "عملیات", "وضعیت", "سررسید", "مبلغ", "شعبه", "بانک", "شماره", "چک", "برگه"];
    const score = keywords.filter((k) => text.includes(k)).length;
    return score >= 4 && text.includes("شماره");
  };

  const mergeHeaderCells = (cells: PdfTxtItem[]) => {
    const groups = [...cells]
      .sort((a, b) => b.x - a.x)
      .map((cell) => ({ texts: [cell.text], xs: [cell.x] }));

    while (groups.length > fallbackHeaders.length) {
      let bestIdx = 0;
      let bestGap = Number.POSITIVE_INFINITY;
      for (let i = 0; i < groups.length - 1; i++) {
        const x1 = groups[i].xs.reduce((s, v) => s + v, 0) / groups[i].xs.length;
        const x2 = groups[i + 1].xs.reduce((s, v) => s + v, 0) / groups[i + 1].xs.length;
        const gap = Math.abs(x1 - x2);
        if (gap < bestGap) {
          bestGap = gap;
          bestIdx = i;
        }
      }
      groups[bestIdx] = {
        texts: [...groups[bestIdx].texts, ...groups[bestIdx + 1].texts],
        xs: [...groups[bestIdx].xs, ...groups[bestIdx + 1].xs],
      };
      groups.splice(bestIdx + 1, 1);
    }

    const headers = groups.map((g) => normalizePdfText(g.texts.join(" "))).filter(Boolean);
    const anchors = groups.map((g) => g.xs.reduce((s, v) => s + v, 0) / g.xs.length);
    return { headers, anchors };
  };

  const assignCellsToColumns = (cells: PdfTxtItem[], anchors: number[]) => {
    const row = new Array(anchors.length).fill("") as string[];
    for (const cell of [...cells].sort((a, b) => b.x - a.x)) {
      let bestCol = 0;
      let bestDist = Number.POSITIVE_INFINITY;
      for (let i = 0; i < anchors.length; i++) {
        const dist = Math.abs(cell.x - anchors[i]);
        if (dist < bestDist) {
          bestDist = dist;
          bestCol = i;
        }
      }
      row[bestCol] = row[bestCol] ? `${row[bestCol]} ${cell.text}` : cell.text;
    }
    return row.map((cell) => normalizePdfText(cell));
  };

  const mergeContinuationRows = (rows: string[][], row: string[]) => {
    const nonEmptyCount = row.filter((cell) => cell.trim()).length;
    const firstCell = row[0]?.trim() || "";
    const secondCell = row[1]?.trim() || "";
    const prev = rows[rows.length - 1];

    if (prev && !firstCell && nonEmptyCount > 0 && (nonEmptyCount <= 2 || !secondCell)) {
      row.forEach((cell, idx) => {
        if (!cell.trim()) return;
        prev[idx] = prev[idx] ? `${prev[idx]} ${cell}`.trim() : cell;
      });
      return;
    }

    rows.push(row);
  };

  const isNoiseRow = (row: string[]) => {
    const joined = normalizePdfText(row.join(" "));
    if (!joined) return true;
    if (/^صفحه\s*\d+/i.test(joined)) return true;
    if (joined.includes("چکاوک") && row.filter((c) => c.trim()).length <= 2) return true;
    if (joined.includes("www.") || joined.includes("http")) return true;
    return false;
  };

  const exportChakavakExcel = () => {
    if (allRows.length === 0) return;
    const headers = allHeaders.length > 0 ? allHeaders : fallbackHeaders;
    const wsData = [headers, ...filteredAllRows.map((row) => headers.map((_, i) => row[i] || ""))];
    const ws = XLSX.utils.aoa_to_sheet(wsData);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Chakavak");
    XLSX.writeFile(wb, `chakavak-${new Date().toISOString().slice(0, 10)}.xlsx`);
  };

  const handlePdfUpload = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;

    setPdfLoading(true);
    setPdfError("");
    setPdfPages([]);
    setPdfFullText("");
    setAllRows([]);
    setAllHeaders([]);
    setDebugInfo("");
    setPdfFileName(file.name);

    try {
      const buffer = await file.arrayBuffer();
      const loadingTask = getDocument({ data: buffer });
      const pdf = await loadingTask.promise;
      const debugLines: string[] = [];
      const pageResults: { page: number; text: string; tableRows: string[][]; headers: string[] }[] = [];
      const fullTextParts: string[] = [];
      const allRowGroups: PdfRowGroup[] = [];

      debugLines.push(`تعداد صفحات PDF: ${pdf.numPages}`);

      for (let pageNum = 1; pageNum <= pdf.numPages; pageNum++) {
        const pg = await pdf.getPage(pageNum);
        const vp = pg.getViewport({ scale: 1 });
        const textContent = await pg.getTextContent();
        const items: PdfTxtItem[] = [];

        for (const rawItem of textContent.items) {
          const it = rawItem as { str?: string; transform?: number[]; width?: number; height?: number };
          const text = normalizePdfText(it?.str || "");
          if (!text) continue;
          const x = Array.isArray(it.transform) ? it.transform[4] : 0;
          const rawY = Array.isArray(it.transform) ? it.transform[5] : 0;
          const w = typeof it.width === "number" ? it.width : 0;
          const h = typeof it.height === "number" ? it.height : 0;
          items.push({ text, x, y: vp.height - rawY, w, h, pageNum });
        }

        const pageRows = groupItemsToRows(items);
        const pageText = pageRows.map((row) => row.cells.map((c) => c.text).join(" ")).join("\n");
        fullTextParts.push(pageText);
        pageResults.push({ page: pageNum, text: pageText, tableRows: [], headers: [] });
        allRowGroups.push(...pageRows);

        debugLines.push(`صفحه ${pageNum}: ${items.length} آیتم متنی / ${pageRows.length} سطر تشخیص‌داده‌شده`);
      }

      let headerRowIndex = allRowGroups.findIndex(isHeaderCandidate);
      if (headerRowIndex < 0) {
        let bestIndex = -1;
        let bestCount = 0;
        allRowGroups.slice(0, 20).forEach((row, idx) => {
          const count = row.cells.length;
          if (count > bestCount) {
            bestCount = count;
            bestIndex = idx;
          }
        });
        headerRowIndex = bestIndex;
        debugLines.push(`هدر دقیق پیدا نشد؛ سطر پرستون‌تر به‌عنوان هدر انتخاب شد: ${headerRowIndex}`);
      }

      if (headerRowIndex < 0) {
        setPdfPages(pageResults);
        setPdfFullText(fullTextParts.join("\n\n"));
        setDebugInfo(debugLines.join("\n"));
        setPdfError("هدر جدول در فایل PDF تشخیص داده نشد. لطفاً تب دیباگ را بررسی کنید.");
        return;
      }

      const headerRow = allRowGroups[headerRowIndex];
      const mergedHeader = mergeHeaderCells(headerRow.cells);
      const finalHeaders = mergedHeader.headers.length >= 3 ? mergedHeader.headers : fallbackHeaders;
      const anchors = mergedHeader.anchors.length >= 3 ? mergedHeader.anchors : headerRow.cells.slice(0, fallbackHeaders.length).map((c) => c.x);

      debugLines.push(`هدر انتخابی: ${rowToJoinedText(headerRow)}`);
      debugLines.push(`تعداد ستون‌ها: ${finalHeaders.length}`);
      debugLines.push(`عناوین ستون‌ها: ${finalHeaders.join(" | ")}`);

      const parsedRows: string[][] = [];
      const rowsPerPage = new Map<number, string[][]>();

      for (let i = headerRowIndex + 1; i < allRowGroups.length; i++) {
        const rowGroup = allRowGroups[i];
        const joined = rowToJoinedText(rowGroup);
        if (!joined) continue;
        if (isHeaderCandidate(rowGroup)) continue;

        const row = assignCellsToColumns(rowGroup.cells, anchors);
        if (isNoiseRow(row)) continue;

        mergeContinuationRows(parsedRows, row);
      }

      parsedRows.forEach((row) => {
        const candidate = allRowGroups.slice(headerRowIndex + 1).find((rg) => {
          const testRow = assignCellsToColumns(rg.cells, anchors);
          return normalizePdfText(testRow.join("|")) === normalizePdfText(row.join("|"));
        });
        const pageNum = candidate?.pageNum ?? 1;
        const current = rowsPerPage.get(pageNum) || [];
        current.push(row);
        rowsPerPage.set(pageNum, current);
      });

      const hydratedPages = pageResults.map((page) => ({
        ...page,
        headers: finalHeaders,
        tableRows: rowsPerPage.get(page.page) || [],
      }));

      debugLines.push(`ردیف‌های نهایی استخراج‌شده: ${parsedRows.length}`);
      if (parsedRows[0]) debugLines.push(`نمونه ردیف اول: ${parsedRows[0].join(" | ")}`);

      setPdfPages(hydratedPages);
      setPdfFullText(fullTextParts.join("\n\n"));
      setAllHeaders(finalHeaders);
      setAllRows(parsedRows);
      setDebugInfo(debugLines.join("\n"));
    } catch (err) {
      console.error(err);
      setPdfError("خطا در خواندن فایل PDF. اگر فایل اسکن‌شده یا رمزدار باشد ممکن است متن قابل استخراج نباشد.");
    } finally {
      setPdfLoading(false);
      e.target.value = "";
    }
  };

  const q = pdfSearch.trim().toLowerCase();
  const filteredAllRows = q ? allRows.filter((row) => row.some((cell) => cell.toLowerCase().includes(q))) : allRows;
  const maxCols = allHeaders.length > 0 ? allHeaders.length : fallbackHeaders.length;

  return (
    <div className="page-section">
      <div style={{ display: "flex", alignItems: "center", gap: 12, marginBottom: 28 }}>
        <div style={{ width: 42, height: 42, background: "linear-gradient(135deg,#c9a84c,#a07830)", borderRadius: 10, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 22 }}>🕊️</div>
        <div>
          <h2 style={{ color: "#f0d98a", fontSize: 22, fontWeight: 800 }}>چکاوک</h2>
          <p style={{ color: "#5a7a9a", fontSize: 12 }}>بارگذاری فایل PDF چکاوک و استخراج جدول دقیق داخل برنامه</p>
        </div>
      </div>

      <div style={{ background: "rgba(10,22,40,.7)", border: "1px solid rgba(201,168,76,.2)", borderRadius: 18, padding: "24px 24px", marginBottom: 20 }}>
        <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", gap: 16, flexWrap: "wrap" }}>
          <div>
            <div style={{ color: "#f0d98a", fontSize: 18, fontWeight: 800, marginBottom: 6 }}>📄 بارگذاری فایل PDF</div>
            <div style={{ color: "#9bb5d4", fontSize: 12, lineHeight: 1.9 }}>فایل PDF چکاوک را انتخاب کنید. سامانه تلاش می‌کند جدول را با همان ستون‌ها و ترتیب سطرها از متن PDF استخراج کند.</div>
          </div>
          <label style={{ background: "linear-gradient(135deg,#2563eb,#1d4ed8)", color: "#fff", padding: "12px 22px", borderRadius: 10, cursor: "pointer", fontSize: 13, fontWeight: 700, display: "flex", alignItems: "center", gap: 8, fontFamily: "'Vazirmatn',Tahoma,sans-serif", boxShadow: "0 4px 14px rgba(37,99,235,.3)", whiteSpace: "nowrap" }}>
            📄 انتخاب فایل PDF
            <input type="file" accept="application/pdf,.pdf" onChange={handlePdfUpload} style={{ display: "none" }} />
          </label>
        </div>

        {pdfFileName && (
          <div style={{ marginTop: 16, padding: "10px 14px", borderRadius: 10, background: "rgba(255,255,255,.04)", border: "1px solid rgba(255,255,255,.08)", display: "flex", justifyContent: "space-between", alignItems: "center", flexWrap: "wrap", gap: 10 }}>
            <span style={{ color: "#c9a84c", fontSize: 13, fontWeight: 700 }}>📁 {pdfFileName}</span>
            <div style={{ display: "flex", gap: 8, fontSize: 11, flexWrap: "wrap" }}>
              <span style={{ color: "#86efac", background: "rgba(134,239,172,.1)", padding: "3px 10px", borderRadius: 6 }}>{pdfPages.length} صفحه</span>
              <span style={{ color: "#93c5fd", background: "rgba(147,197,253,.1)", padding: "3px 10px", borderRadius: 6 }}>{allRows.length} ردیف داده</span>
              <span style={{ color: "#f0d98a", background: "rgba(240,217,138,.1)", padding: "3px 10px", borderRadius: 6 }}>{allHeaders.length || fallbackHeaders.length} ستون</span>
            </div>
          </div>
        )}

        {pdfLoading && (
          <div style={{ marginTop: 16, color: "#93c5fd", fontSize: 13, fontWeight: 700, display: "flex", alignItems: "center", gap: 8 }}>
            <span style={{ animation: "blink 1s ease-in-out infinite" }}>⏳</span> در حال استخراج دقیق جدول از PDF...
          </div>
        )}

        {pdfError && (
          <div style={{ marginTop: 16, padding: "12px 14px", borderRadius: 10, background: "rgba(220,38,38,.1)", border: "1px solid rgba(220,38,38,.25)", color: "#f87171", fontSize: 13, lineHeight: 1.9 }}>
            {pdfError}
          </div>
        )}
      </div>

      {pdfPages.length > 0 && (
        <div style={{ display: "flex", alignItems: "center", gap: 12, marginBottom: 18, flexWrap: "wrap" }}>
          {allRows.length > 0 ? (
            <div style={{ position: "relative", flex: 1, minWidth: 250 }}>
              <input type="text" value={pdfSearch} onChange={(e) => setPdfSearch(e.target.value)} placeholder="🔍 جستجو در جدول استخراج‌شده..." style={{ width: "100%", background: "rgba(255,255,255,.08)", border: "1px solid rgba(201,168,76,.25)", borderRadius: 10, color: "#e8d5a3", padding: "10px 14px", paddingLeft: pdfSearch ? "36px" : "14px", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 13, outline: "none" }} />
              {pdfSearch && <button onClick={() => setPdfSearch("")} style={{ position: "absolute", left: 10, top: "50%", transform: "translateY(-50%)", background: "none", border: "none", color: "#9bb5d4", cursor: "pointer", fontSize: 16 }}>×</button>}
            </div>
          ) : <div style={{ flex: 1 }} />}

          {allRows.length > 0 && (
            <button onClick={exportChakavakExcel} className="action-btn btn-print" style={{ padding: "8px 14px", fontSize: 12 }}>
              📥 خروجی اکسل
            </button>
          )}

          <div style={{ display: "flex", gap: 4 }}>
            <button onClick={() => setViewMode("table")} style={{ padding: "8px 16px", borderRadius: 8, border: "none", cursor: "pointer", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 12, fontWeight: 700, background: viewMode === "table" ? "linear-gradient(135deg,#c9a84c,#a07830)" : "rgba(255,255,255,.06)", color: viewMode === "table" ? "#fff" : "#9bb5d4" }}>📊 جدول</button>
            <button onClick={() => setViewMode("text")} style={{ padding: "8px 16px", borderRadius: 8, border: "none", cursor: "pointer", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 12, fontWeight: 700, background: viewMode === "text" ? "linear-gradient(135deg,#c9a84c,#a07830)" : "rgba(255,255,255,.06)", color: viewMode === "text" ? "#fff" : "#9bb5d4" }}>📝 متن</button>
            <button onClick={() => setViewMode("debug")} style={{ padding: "8px 16px", borderRadius: 8, border: "none", cursor: "pointer", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 12, fontWeight: 700, background: viewMode === "debug" ? "linear-gradient(135deg,#dc2626,#b91c1c)" : "rgba(255,255,255,.06)", color: viewMode === "debug" ? "#fff" : "#9bb5d4" }}>🔧 دیباگ</button>
          </div>
          {q && allRows.length > 0 && <span style={{ color: "#86efac", fontSize: 12, fontWeight: 700 }}>{filteredAllRows.length} نتیجه از {allRows.length} ردیف</span>}
        </div>
      )}

      {allRows.length > 0 && viewMode === "table" && (
        <div style={{ background: "rgba(10,22,40,.7)", border: "1px solid rgba(201,168,76,.2)", borderRadius: 18, overflow: "hidden" }}>
          <div style={{ background: "linear-gradient(90deg,rgba(201,168,76,.2),rgba(201,168,76,.05))", borderBottom: "1px solid rgba(201,168,76,.2)", padding: "14px 18px", display: "flex", justifyContent: "space-between", alignItems: "center" }}>
            <span style={{ color: "#f0d98a", fontWeight: 800, fontSize: 15 }}>📋 جدول استخراجی چکاوک</span>
            <button onClick={() => window.print()} className="action-btn btn-print" style={{ padding: "6px 14px", fontSize: 11 }}>🖨️ چاپ</button>
          </div>
          <div style={{ overflowX: "auto", maxHeight: 600, overflowY: "auto" }}>
            <table className="cash-table" style={{ fontSize: 12, minWidth: "100%" }}>
              <thead>
                <tr>
                  <th style={{ background: "rgba(201,168,76,.2)", color: "#f0d98a", padding: "10px 8px", fontWeight: 800, fontSize: 11, whiteSpace: "nowrap", position: "sticky", top: 0, zIndex: 2 }}>#</th>
                  {(allHeaders.length > 0 ? allHeaders : fallbackHeaders).map((h, i) => (
                    <th key={i} style={{ background: "rgba(201,168,76,.2)", color: "#f0d98a", padding: "10px 8px", fontWeight: 800, fontSize: 11, whiteSpace: "nowrap", position: "sticky", top: 0, zIndex: 2 }}>{h}</th>
                  ))}
                </tr>
              </thead>
              <tbody>
                {filteredAllRows.length === 0 ? (
                  <tr><td colSpan={maxCols + 1} style={{ textAlign: "center", color: "#5a7a9a", padding: "32px 0", fontSize: 13 }}>{q ? `نتیجه‌ای برای «${q}» یافت نشد` : "داده‌ای موجود نیست"}</td></tr>
                ) : (
                  filteredAllRows.map((row, ri) => (
                    <tr key={ri} className={ri % 2 === 0 ? "r-note" : "r-ic"}>
                      <td style={{ color: "#5a7a9a", fontSize: 10, textAlign: "center", minWidth: 32 }}>{ri + 1}</td>
                      {Array.from({ length: maxCols }, (_, ci) => {
                        const cellText = row[ci] || "";
                        const isHighlighted = q && cellText.toLowerCase().includes(q);
                        return <td key={ci} style={{ color: isHighlighted ? "#fbbf24" : "#e8d5a3", fontSize: 11, whiteSpace: "nowrap", padding: "8px 10px", fontWeight: isHighlighted ? 800 : 400, background: isHighlighted ? "rgba(251,191,36,.08)" : undefined }}>{cellText || "—"}</td>;
                      })}
                    </tr>
                  ))
                )}
              </tbody>
            </table>
          </div>
        </div>
      )}

      {pdfPages.length > 0 && viewMode === "text" && (
        <div style={{ background: "rgba(10,22,40,.7)", border: "1px solid rgba(201,168,76,.2)", borderRadius: 18, overflow: "hidden" }}>
          <div style={{ background: "linear-gradient(90deg,rgba(201,168,76,.2),rgba(201,168,76,.05))", borderBottom: "1px solid rgba(201,168,76,.2)", padding: "14px 18px", color: "#f0d98a", fontWeight: 800, fontSize: 15 }}>📝 متن کامل استخراج‌شده</div>
          <div style={{ padding: 18, maxHeight: 600, overflowY: "auto" }}>
            {pdfPages.map((p) => (
              <div key={p.page} style={{ marginBottom: 20 }}>
                <div style={{ color: "#c9a84c", fontSize: 12, fontWeight: 800, marginBottom: 8, padding: "6px 12px", background: "rgba(201,168,76,.08)", borderRadius: 8, display: "inline-block" }}>صفحه {p.page}</div>
                <div style={{ color: "#dbe5f0", fontSize: 13, lineHeight: 2.2, whiteSpace: "pre-wrap", textAlign: "right" }}>{p.text}</div>
              </div>
            ))}
          </div>
        </div>
      )}

      {viewMode === "debug" && debugInfo && (
        <div style={{ background: "rgba(10,22,40,.7)", border: "1px solid rgba(220,38,38,.3)", borderRadius: 18, overflow: "hidden" }}>
          <div style={{ background: "linear-gradient(90deg,rgba(220,38,38,.2),rgba(220,38,38,.05))", borderBottom: "1px solid rgba(220,38,38,.2)", padding: "14px 18px", color: "#f87171", fontWeight: 800, fontSize: 15 }}>🔧 اطلاعات دیباگ استخراج PDF</div>
          <div style={{ padding: 18, maxHeight: 600, overflowY: "auto", color: "#86efac", fontSize: 12, lineHeight: 2.2, whiteSpace: "pre-wrap", fontFamily: "monospace", direction: "ltr", textAlign: "left" }}>
            {debugInfo}
          </div>
        </div>
      )}

      {pdfFullText && allRows.length === 0 && !pdfLoading && viewMode === "table" && (
        <div style={{ background: "rgba(10,22,40,.7)", border: "1px solid rgba(251,191,36,.3)", borderRadius: 18, padding: 24 }}>
          <div style={{ color: "#fbbf24", fontWeight: 800, fontSize: 15, marginBottom: 12 }}>⚠️ جدولی استخراج نشد</div>
          <div style={{ color: "#9bb5d4", fontSize: 13, lineHeight: 2, marginBottom: 16 }}>
            ممکن است ساختار PDF متفاوت باشد، یا فایل از نوع اسکن تصویری باشد. تب «📝 متن» و «🔧 دیباگ» برای بررسی دقیق‌تر در دسترس است.
          </div>
          <div style={{ color: "#5a7a9a", fontSize: 12, lineHeight: 2, background: "rgba(255,255,255,.04)", borderRadius: 10, padding: "12px 16px" }}>
            <div>• اگر فایل اسکن‌شده باشد، متن PDF قابل استخراج دقیق نیست</div>
            <div>• بهترین نتیجه برای PDFهای متنی/دیجیتال به دست می‌آید</div>
            <div>• اگر جدول چند خطی باشد، سیستم سطرهای ادامه‌دار را با ردیف قبلی ادغام می‌کند</div>
          </div>
        </div>
      )}
    </div>
  );
}

// ══════════════════════════════════════════════════════════════════════════════
// CUSTOMER LOOKUP — جستجوی مشتری سراسری
// ══════════════════════════════════════════════════════════════════════════════
function findCustomer(query: string): Customer | null {
  const customers: Customer[] = load(CUSTOMERS_KEY, []);
  const q = query.trim();
  if (!q) return null;
  const normalized = normalizeNationalId(q);
  return customers.find(c => normalizeNationalId(c.nationalId) === normalized || c.name.includes(q)) || null;
}

// ══════════════════════════════════════════════════════════════════════════════
// CUSTOMERS PAGE — مشتریان
// ══════════════════════════════════════════════════════════════════════════════
function CustomersPage() {
  const [customers, setCustomers] = useState<Customer[]>(() => load(CUSTOMERS_KEY, []));
  const [search, setSearch] = useState("");
  const [showForm, setShowForm] = useState(false);
  const [editId, setEditId] = useState<number | null>(null);
  const [customerStep, setCustomerStep] = useState<1 | 2>(1);
  const [nationalIdInput, setNationalIdInput] = useState("");
  const [duplicateCustomer, setDuplicateCustomer] = useState<Customer | null>(null);
  const [form, setForm] = useState<Omit<Customer, "id" | "createdAt">>({ nationalId: "", name: "", fatherName: "", birthDate: "", gender: "مرد", job: "", jobAddress: "", phone: "", mobile: "", address: "", postalCode: "", accountNo: "", note: "" });

  const saveAll = (data: Customer[]) => { setCustomers(data); save(CUSTOMERS_KEY, data); };
  const upd = (k: string, v: string) => setForm(p => ({ ...p, [k]: v }));

  const resetForm = () => { setForm({ nationalId: "", name: "", fatherName: "", birthDate: "", gender: "مرد", job: "", jobAddress: "", phone: "", mobile: "", address: "", postalCode: "", accountNo: "", note: "" }); setEditId(null); setCustomerStep(1); setNationalIdInput(""); };

  const handleCheckNationalId = () => {
    const normalizedNationalId = normalizeNationalId(nationalIdInput);
    if (!isNationalIdValid(normalizedNationalId)) {
      alert("کد ملی باید دقیقاً ۱۰ رقم عددی باشد");
      return;
    }
    const duplicate = customers.find(c => String(toN(c.nationalId)) === normalizedNationalId && c.id !== editId);
    if (duplicate && !editId) {
      setDuplicateCustomer(duplicate);
      return;
    }
    setForm(p => ({ ...p, nationalId: normalizedNationalId }));
    setCustomerStep(2);
  };

  const handleSave = () => {
    const normalizedNationalId = normalizeNationalId(form.nationalId);
    if (!form.name.trim() || !isNationalIdValid(normalizedNationalId)) {
      alert("نام الزامی است و کد ملی باید دقیقاً ۱۰ رقم عددی باشد");
      return;
    }

    const duplicate = customers.find(c => String(toN(c.nationalId)) === normalizedNationalId && c.id !== editId);
    if (duplicate) {
      setDuplicateCustomer(duplicate);
      return;
    }

    const cleanForm = { ...form, nationalId: normalizedNationalId };

    if (editId) {
      saveAll(customers.map(c => c.id === editId ? { ...c, ...cleanForm } : c));
    } else {
      saveAll([{ id: Date.now(), ...cleanForm, createdAt: todayStr() }, ...customers]);
    }
    setShowForm(false);
    resetForm();
  };

  const handleEdit = (c: Customer) => {
    setForm({ nationalId: c.nationalId, name: c.name, fatherName: c.fatherName, birthDate: c.birthDate, gender: c.gender, job: c.job, jobAddress: c.jobAddress, phone: c.phone, mobile: c.mobile, address: c.address, postalCode: c.postalCode, accountNo: c.accountNo, note: c.note });
    setNationalIdInput(c.nationalId);
    setCustomerStep(2);
    setEditId(c.id); setShowForm(true);
  };

  const handleDelete = (id: number) => { if (confirm("آیا مطمئنید؟")) saveAll(customers.filter(c => c.id !== id)); };

  const filtered = search.trim() ? customers.filter(c => c.name.includes(search) || c.nationalId.includes(search) || c.mobile?.includes(search) || c.accountNo?.includes(search)) : customers;

  const fieldStyle: React.CSSProperties = { background: "rgba(255,255,255,.08)", border: "1px solid rgba(201,168,76,.25)", borderRadius: 8, color: "#e8d5a3", padding: "10px 14px", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 13, width: "100%" };

  return (
    <div className="page-section">
      {duplicateCustomer && (
        <div className="confirm-overlay" onClick={() => setDuplicateCustomer(null)}>
          <div className="confirm-box" onClick={e => e.stopPropagation()} style={{ border: "1px solid rgba(220,38,38,.45)", maxWidth: 420 }}>
            <div className="confirm-icon">⚠️</div>
            <div className="confirm-title">مشتری تکراری</div>
            <div className="confirm-msg" style={{ lineHeight: 2 }}>
              این مشتری قبلاً با همین کد ملی ثبت شده است و ثبت تکراری مجاز نیست.<br />
              <span style={{ color: "#e8d5a3", fontWeight: 700 }}>نام:</span> {duplicateCustomer.name}<br />
              <span style={{ color: "#e8d5a3", fontWeight: 700 }}>کد ملی:</span> <span style={{ direction: "ltr", display: "inline-block" }}>{duplicateCustomer.nationalId}</span>
            </div>
            <div className="confirm-btns">
              <button className="confirm-btn-no" onClick={() => setDuplicateCustomer(null)}>بستن</button>
              <button className="confirm-btn-ok" onClick={() => { setDuplicateCustomer(null); setShowForm(false); resetForm(); }} style={{ background: "linear-gradient(135deg,#2563eb,#1d4ed8)" }}>انصراف از ثبت</button>
            </div>
          </div>
        </div>
      )}
      {showForm && (
        <div className="wiz-overlay" onClick={(e) => { if (e.target === e.currentTarget) { setShowForm(false); resetForm(); } }}>
          <div className="wiz-modal" style={{ maxWidth: 680 }} onClick={e => e.stopPropagation()}>
            <div style={{ padding: "16px 24px", borderBottom: "1px solid rgba(201,168,76,.2)", display: "flex", justifyContent: "space-between", alignItems: "center" }}>
              <div style={{ color: "#f0d98a", fontWeight: 800, fontSize: 16 }}>{editId ? "✏️ ویرایش مشتری" : "➕ ثبت مشتری جدید"}</div>
              <button onClick={() => { setShowForm(false); resetForm(); }} style={{ background: "none", border: "none", color: "#9bb5d4", fontSize: 20, cursor: "pointer" }}>✕</button>
            </div>
            <div style={{ padding: "20px 24px", overflowY: "auto", maxHeight: "70vh" }}>
              {customerStep === 1 ? (
                <div style={{ maxWidth: 420, margin: "0 auto", display: "flex", flexDirection: "column", gap: 16 }}>
                  <div style={{ color: "#f0d98a", fontWeight: 700, fontSize: 14, textAlign: "center" }}>مرحله ۱: بررسی کد ملی</div>
                  <div style={{ background: "rgba(201,168,76,.08)", border: "1px solid rgba(201,168,76,.2)", borderRadius: 14, padding: 18 }}>
                    <div style={{ display: "flex", flexDirection: "column", gap: 6, marginBottom: 12 }}>
                      <label style={{ color: "#9bb5d4", fontSize: 12, fontWeight: 700 }}>کد ملی مشتری *</label>
                      <input type="text" value={nationalIdInput} onChange={e => setNationalIdInput(normalizeNationalId(e.target.value))} placeholder="کد ملی ۱۰ رقمی" dir="ltr" inputMode="numeric" maxLength={10} style={{ ...fieldStyle, textAlign: "center", fontSize: 16, fontWeight: 700 }} />
                    </div>
                    <div style={{ color: "#5a7a9a", fontSize: 11, lineHeight: 1.9 }}>ابتدا کد ملی را وارد کنید. اگر این کد ملی قبلاً در لیست مشتریان ثبت شده باشد، ثبت تکراری انجام نخواهد شد.</div>
                  </div>
                </div>
              ) : (
                <>
                  <div style={{ color: "#f0d98a", fontWeight: 700, fontSize: 13, marginBottom: 12 }}>👤 اطلاعات هویتی</div>
                  <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr 1fr", gap: 12, marginBottom: 20 }}>
                    <div style={{ display: "flex", flexDirection: "column", gap: 4 }}><label style={{ color: "#9bb5d4", fontSize: 11 }}>نام و نام خانوادگی *</label><input type="text" value={form.name} onChange={e => upd("name", e.target.value)} style={fieldStyle} /></div>
                    <div style={{ display: "flex", flexDirection: "column", gap: 4 }}><label style={{ color: "#9bb5d4", fontSize: 11 }}>کد ملی *</label><input type="text" value={form.nationalId} onChange={e => upd("nationalId", e.target.value)} dir="ltr" style={{ ...fieldStyle, textAlign: "center", background: "rgba(255,255,255,.04)" }} readOnly /></div>
                    <div style={{ display: "flex", flexDirection: "column", gap: 4 }}><label style={{ color: "#9bb5d4", fontSize: 11 }}>نام پدر</label><input type="text" value={form.fatherName} onChange={e => upd("fatherName", e.target.value)} style={fieldStyle} /></div>
                    <div style={{ display: "flex", flexDirection: "column", gap: 4 }}><label style={{ color: "#9bb5d4", fontSize: 11 }}>تاریخ تولد</label><input type="text" value={form.birthDate} onChange={e => upd("birthDate", formatDateTyping(e.target.value))} placeholder="مثال: ۱۳۷۰/۰۱/۰۱" style={fieldStyle} /></div>
                    <div style={{ display: "flex", flexDirection: "column", gap: 4 }}><label style={{ color: "#9bb5d4", fontSize: 11 }}>جنسیت</label><select value={form.gender} onChange={e => upd("gender", e.target.value)} style={{ ...fieldStyle, cursor: "pointer", background: "rgba(15,35,71,.9)" }}><option value="مرد">مرد</option><option value="زن">زن</option></select></div>
                    <div style={{ display: "flex", flexDirection: "column", gap: 4 }}><label style={{ color: "#9bb5d4", fontSize: 11 }}>شماره حساب</label><input type="text" value={form.accountNo} onChange={e => upd("accountNo", e.target.value)} dir="ltr" style={{ ...fieldStyle, textAlign: "center" }} /></div>
                  </div>
                  <div style={{ color: "#60a5fa", fontWeight: 700, fontSize: 13, marginBottom: 12 }}>💼 اطلاعات شغلی</div>
                  <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 12, marginBottom: 20 }}>
                    <div style={{ display: "flex", flexDirection: "column", gap: 4 }}><label style={{ color: "#9bb5d4", fontSize: 11 }}>شغل</label><input type="text" value={form.job} onChange={e => upd("job", e.target.value)} style={fieldStyle} /></div>
                    <div style={{ display: "flex", flexDirection: "column", gap: 4 }}><label style={{ color: "#9bb5d4", fontSize: 11 }}>آدرس محل کار</label><input type="text" value={form.jobAddress} onChange={e => upd("jobAddress", e.target.value)} style={fieldStyle} /></div>
                  </div>
                  <div style={{ color: "#a78bfa", fontWeight: 700, fontSize: 13, marginBottom: 12 }}>📞 تماس و آدرس</div>
                  <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr 1fr", gap: 12, marginBottom: 20 }}>
                    <div style={{ display: "flex", flexDirection: "column", gap: 4 }}><label style={{ color: "#9bb5d4", fontSize: 11 }}>تلفن ثابت</label><input type="text" value={form.phone} onChange={e => upd("phone", e.target.value)} dir="ltr" style={{ ...fieldStyle, textAlign: "center" }} /></div>
                    <div style={{ display: "flex", flexDirection: "column", gap: 4 }}><label style={{ color: "#9bb5d4", fontSize: 11 }}>موبایل</label><input type="text" value={form.mobile} onChange={e => upd("mobile", e.target.value)} dir="ltr" style={{ ...fieldStyle, textAlign: "center" }} /></div>
                    <div style={{ display: "flex", flexDirection: "column", gap: 4 }}><label style={{ color: "#9bb5d4", fontSize: 11 }}>کد پستی</label><input type="text" value={form.postalCode} onChange={e => upd("postalCode", e.target.value)} dir="ltr" style={{ ...fieldStyle, textAlign: "center" }} /></div>
                  </div>
                  <div style={{ display: "flex", flexDirection: "column", gap: 4, marginBottom: 20 }}><label style={{ color: "#9bb5d4", fontSize: 11 }}>نشانی</label><input type="text" value={form.address} onChange={e => upd("address", e.target.value)} style={fieldStyle} /></div>
                  <div style={{ display: "flex", flexDirection: "column", gap: 4 }}><label style={{ color: "#9bb5d4", fontSize: 11 }}>یادداشت</label><textarea value={form.note} onChange={e => upd("note", e.target.value)} rows={2} style={{ ...fieldStyle, resize: "vertical" }} /></div>
                </>
              )}
            </div>
            <div className="wiz-footer">
              <button className="wiz-btn wiz-btn-cancel" onClick={() => { setShowForm(false); resetForm(); }}>انصراف</button>
              {customerStep === 1 ? (
                <button className="wiz-btn wiz-btn-next" onClick={handleCheckNationalId}>بررسی و ادامه</button>
              ) : (
                <div style={{ display: "flex", gap: 10 }}>
                  {!editId && <button className="wiz-btn wiz-btn-prev" onClick={() => setCustomerStep(1)}>← بازگشت</button>}
                  <button className="wiz-btn wiz-btn-finish" onClick={handleSave}>{editId ? "✏️ ذخیره تغییرات" : "✔ ثبت مشتری"}</button>
                </div>
              )}
            </div>
          </div>
        </div>
      )}

      <div style={{ display: "flex", alignItems: "center", gap: 12, marginBottom: 28 }}>
        <div style={{ width: 42, height: 42, background: "linear-gradient(135deg,#c9a84c,#a07830)", borderRadius: 10, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 22 }}>👥</div>
        <div><h2 style={{ color: "#f0d98a", fontSize: 22, fontWeight: 800 }}>مشتریان</h2><p style={{ color: "#5a7a9a", fontSize: 12 }}>ثبت، جستجو و مدیریت اطلاعات مشتریان</p></div>
      </div>

      <div style={{ display: "flex", gap: 12, marginBottom: 20, alignItems: "center", flexWrap: "wrap" }}>
        <button className="action-btn btn-enter" onClick={() => { resetForm(); setShowForm(true); }}>➕ ثبت مشتری جدید</button>
        <div style={{ flex: 1 }} />
        <input type="text" value={search} onChange={e => setSearch(e.target.value)} placeholder="🔍 جستجو: نام، کد ملی، موبایل، حساب..." style={{ background: "rgba(255,255,255,.07)", border: "1px solid rgba(201,168,76,.25)", borderRadius: 8, color: "#e8d5a3", padding: "9px 16px", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 13, width: 300 }} />
        <span style={{ color: "#5a7a9a", fontSize: 12 }}>{customers.length} مشتری</span>
      </div>

      <div style={{ background: "rgba(10,22,40,.7)", border: "1px solid rgba(201,168,76,.2)", borderRadius: 16, overflow: "hidden" }}>
        <div style={{ overflowX: "auto", maxHeight: 500, overflowY: "auto" }}>
          <table className="cash-table">
            <thead style={{ position: "sticky", top: 0, zIndex: 2 }}><tr><th style={{ width: 40 }}>#</th><th style={{ minWidth: 140 }}>نام</th><th style={{ minWidth: 110 }}>کد ملی</th><th style={{ minWidth: 100 }}>موبایل</th><th style={{ minWidth: 100 }}>شغل</th><th style={{ minWidth: 100 }}>حساب</th><th style={{ minWidth: 80 }}>تاریخ ثبت</th><th style={{ width: 100 }}>عملیات</th></tr></thead>
            <tbody>
              {filtered.length === 0 ? <tr><td colSpan={8} style={{ textAlign: "center", color: "#5a7a9a", padding: 32, fontSize: 13 }}>{search ? "نتیجه‌ای یافت نشد" : "هیچ مشتری ثبت نشده — دکمه «ثبت مشتری جدید» را بزنید"}</td></tr> : filtered.map((c, i) => (
                <tr key={c.id} className={i % 2 === 0 ? "r-note" : "r-ic"}>
                  <td style={{ color: "#5a7a9a" }}>{i + 1}</td>
                  <td style={{ color: "#e8d5a3", fontWeight: 700 }}>{c.name}</td>
                  <td style={{ color: "#93c5fd", direction: "ltr" }}>{c.nationalId}</td>
                  <td style={{ color: "#9bb5d4", direction: "ltr" }}>{c.mobile || "—"}</td>
                  <td style={{ color: "#9bb5d4" }}>{c.job || "—"}</td>
                  <td style={{ color: "#9bb5d4", direction: "ltr" }}>{c.accountNo || "—"}</td>
                  <td style={{ color: "#7dd3fc", fontSize: 11 }}>{c.createdAt}</td>
                  <td>
                    <div style={{ display: "flex", gap: 4 }}>
                      <button onClick={() => handleEdit(c)} style={{ background: "rgba(37,99,235,.2)", border: "1px solid rgba(37,99,235,.3)", color: "#60a5fa", borderRadius: 5, padding: "2px 8px", cursor: "pointer", fontSize: 11, fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontWeight: 700 }}>✏️</button>
                      <button onClick={() => handleDelete(c.id)} style={{ background: "rgba(220,38,38,.15)", border: "1px solid rgba(220,38,38,.2)", color: "#f87171", borderRadius: 5, padding: "2px 8px", cursor: "pointer", fontSize: 11, fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontWeight: 700 }}>×</button>
                    </div>
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      </div>
    </div>
  );
}

// ══════════════════════════════════════════════════════════════════════════════
// ══════════════════════════════════════════════════════════════════════════════
// BRANCH INFO PAGE — اطلاعات شعب

// ══════════════════════════════════════════════════════════════════════════════
// BRANCH INFO PAGE — اطلاعات شعب
// ══════════════════════════════════════════════════════════════════════════════
const BRANCH_INFO_KEY = "bank_branch_info_v1";

function defaultBranches(): BranchRecord[] {
  return [
    { id: 1, branchCode: "1001", branchName: "شعبه مرکزی", province: "تهران", address: "تهران، خیابان ولیعصر، روبروی پارک ملت", departments: [{ id: 101, departmentName: "واحد تسهیلات", phone: "021-88776601" }, { id: 102, departmentName: "واحد صندوق", phone: "021-88776602" }, { id: 103, departmentName: "رئیس شعبه", phone: "021-88776600" }, { id: 104, departmentName: "معاون شعبه", phone: "021-88776603" }], createdAt: todayStr() },
    { id: 2, branchCode: "1002", branchName: "شعبه آزادی", province: "تهران", address: "تهران، میدان آزادی، ساختمان بانک", departments: [{ id: 201, departmentName: "واحد تسهیلات", phone: "021-66554401" }, { id: 202, departmentName: "واحد صندوق", phone: "021-66554402" }, { id: 203, departmentName: "رئیس شعبه", phone: "021-66554400" }], createdAt: todayStr() },
    { id: 3, branchCode: "2001", branchName: "شعبه اصفهان", province: "اصفهان", address: "اصفهان، خیابان چهارباغ، نبش آمادگاه", departments: [{ id: 301, departmentName: "واحد تسهیلات", phone: "031-32225501" }, { id: 302, departmentName: "رئیس شعبه", phone: "031-32225500" }], createdAt: todayStr() },
  ];
}

function BranchInfoPage() {
  const [branches, setBranches] = useState<BranchRecord[]>(() => load<BranchRecord[]>(BRANCH_INFO_KEY, defaultBranches()));
  const [search, setSearch] = useState("");
  const [showForm, setShowForm] = useState(false);
  const [editing, setEditing] = useState<BranchRecord | null>(null);
  const [detailView, setDetailView] = useState<BranchRecord | null>(null);
  const [confirmDelete, setConfirmDelete] = useState<number | null>(null);
  const [pageIdx, setPageIdx] = useState(0);
  const pageSize = 15;
  const saveBranches = (next: BranchRecord[]) => { setBranches(next); save(BRANCH_INFO_KEY, next); };
  const filtered = useMemo(() => { if (!search.trim()) return branches; const q = search.toLowerCase().trim(); return branches.filter((b) => [b.branchCode, b.branchName, b.province, b.address].join(" ").toLowerCase().includes(q)); }, [branches, search]);
  const paged = useMemo(() => { const start = pageIdx * pageSize; return filtered.slice(start, start + pageSize); }, [filtered, pageIdx]);
  const totalPages = Math.max(1, Math.ceil(filtered.length / pageSize));
  const handleSubmit = (data: BranchRecord) => { if (editing) { saveBranches(branches.map((b) => (b.id === editing.id ? data : b))); } else { saveBranches([{ ...data, id: Date.now() }, ...branches]); } setShowForm(false); setEditing(null); };
  const handleDelete = (id: number) => { saveBranches(branches.filter((b) => b.id !== id)); setConfirmDelete(null); };
  const handleExcelUpload = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    const reader = new FileReader();
    reader.onload = (ev) => {
      try {
        const data = new Uint8Array(ev.target?.result as ArrayBuffer);
        const wb = XLSX.read(data, { type: "array" });
        const ws = wb.Sheets[wb.SheetNames[0]];
        const raw: string[][] = XLSX.utils.sheet_to_json(ws, { header: 1, defval: "" });
        const headers = (raw[0] || []).map((h) => String(h).toLowerCase().trim());
        const findIdx = (...names: string[]) => headers.findIndex((h) => names.some((n) => h.includes(n.toLowerCase()) || n.toLowerCase().includes(h)));
        const idxCode = findIdx("کد شعبه", "code", "کد");
        const idxName = findIdx("نام شعبه", "نام", "name");
        const idxProvince = findIdx("استان", "province");
        const idxAddress = findIdx("آدرس", "address", "ادرس");
        const idxDept = findIdx("بخش", "شماره", "تلفن", "department");

        const rows = raw.slice(1);
        const items: BranchRecord[] = rows.map((row, rIdx) => {
          const rawDepts = String(row[idxDept >= 0 ? idxDept : 4] ?? "").trim();
          const parsedDepts: BranchDepartment[] = [];
          if (rawDepts) {
            rawDepts.split(/\||–|\n/).forEach((part, dIdx) => {
              const p = part.trim();
              if (!p) return;
              const subParts = p.split(/:/);
              if (subParts.length >= 2) {
                parsedDepts.push({ id: Date.now() + rIdx * 100 + dIdx, departmentName: subParts[0].trim(), phone: subParts.slice(1).join(":").trim() });
              } else {
                parsedDepts.push({ id: Date.now() + rIdx * 100 + dIdx, departmentName: p, phone: "" });
              }
            });
          }
          return {
            id: Date.now() + Math.floor(Math.random() * 100000) + rIdx,
            branchCode: String(row[idxCode >= 0 ? idxCode : 0] ?? "").trim(),
            branchName: String(row[idxName >= 0 ? idxName : 1] ?? "").trim(),
            province: String(row[idxProvince >= 0 ? idxProvince : 2] ?? "").trim(),
            address: String(row[idxAddress >= 0 ? idxAddress : 3] ?? "").trim(),
            departments: parsedDepts,
            createdAt: todayStr()
          };
        }).filter((r) => r.branchCode || r.branchName);

        if (items.length === 0) {
          alert("هیچ رکورد معتبری در فایل یافت نشد");
          return;
        }
        saveBranches([...items, ...branches]);
        alert(`✅ ${items.length} شعبه با موفقیت از فایل اکسل بارگذاری شد`);
      } catch (err) {
        alert("خطا در خواندن فایل اکسل");
        console.error(err);
      }
    };
    reader.readAsArrayBuffer(file);
    e.target.value = "";
  };

  const downloadSampleExcel = () => {
    const sampleData = [
      ["کد شعبه", "نام شعبه", "استان", "آدرس شعبه", "بخش‌ها و شماره‌ها (اختیاری)"],
      ["1001", "شعبه مرکزی", "تهران", "خیابان ولیعصر، روبروی پارک ملت", "واحد تسهیلات: 021-88776601 | واحد صندوق: 021-88776602 | رئیس شعبه: 021-88776600"],
      ["1002", "شعبه آزادی", "تهران", "میدان آزادی، نبش خیابان آزادی", "رئیس شعبه: 021-66554400 | معاون شعبه: 021-66554401"],
      ["2001", "شعبه اصفهان", "اصفهان", "خیابان چهارباغ عباسی", "واحد تسهیلات: 031-32225501"]
    ];
    const ws = XLSX.utils.aoa_to_sheet(sampleData);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "قالب نمونه شعب");
    
    // Highly robust browser Blob download for iframe sandbox environment
    const wbout = XLSX.write(wb, { bookType: "xlsx", type: "array" });
    const blob = new Blob([wbout], { type: "application/octet-stream" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = "sample-branches.xlsx";
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    URL.revokeObjectURL(url);
  };

  const exportExcel = () => { const wsData = [["ردیف", "کد شعبه", "نام شعبه", "استان", "آدرس شعبه", "بخش‌ها و شماره‌ها"], ...filtered.map((b, i) => [i + 1, b.branchCode, b.branchName, b.province, b.address, (b.departments || []).map((d) => `${d.departmentName}: ${d.phone}`).join(" | ")])]; const ws = XLSX.utils.aoa_to_sheet(wsData); const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, ws, "شعب"); XLSX.writeFile(wb, `branches-${new Date().toISOString().slice(0, 10)}.xlsx`); };

  return (
    <div style={{ maxWidth: 1280, margin: "0 auto", direction: "rtl" }}>
      {/* Header */}
      <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", marginBottom: 24, flexWrap: "wrap", gap: 12 }}>
        <div style={{ display: "flex", alignItems: "center", gap: 14 }}>
          <div style={{ width: 56, height: 56, borderRadius: 16, background: "linear-gradient(135deg,#2563eb,#1e40af)", display: "flex", alignItems: "center", justifyContent: "center", fontSize: 28, boxShadow: "0 8px 24px rgba(37,99,235,.35)" }}>🏢</div>
          <div><h2 style={{ color: "#f0d98a", fontSize: 22, fontWeight: 800, margin: 0 }}>اطلاعات شعب</h2><p style={{ color: "#5a7a9a", fontSize: 12, marginTop: 4 }}>{filtered.length} شعبه{search ? ` (از ${branches.length})` : " ثبت شده"}</p></div>
        </div>
        <div style={{ display: "flex", gap: 8, flexWrap: "wrap" }}>
          <button onClick={() => { setEditing(null); setShowForm(true); }} className="action-btn btn-enter"><span>➕</span> افزودن شعبه</button>
          <button onClick={downloadSampleExcel} className="action-btn" style={{ background: "rgba(250,204,21,.15)", color: "#facc15", border: "1px solid rgba(250,204,21,.3)" }}><span>📥</span> دانلود قالب نمونه اکسل</button>
          <label className="action-btn" style={{ background: "linear-gradient(135deg,#059669,#047857)", color: "#fff", boxShadow: "0 4px 14px rgba(5,150,105,.3)", cursor: "pointer", display: "flex", alignItems: "center", gap: 6 }}><span>📤</span> بارگذاری اکسل<input type="file" accept=".xlsx,.xls,.csv" onChange={handleExcelUpload} style={{ display: "none" }} /></label>
          <button onClick={exportExcel} className="action-btn btn-print"><span>📥</span> خروجی اکسل</button>
        </div>
      </div>

      {/* Guide Info Box */}
      <div style={{ background: "linear-gradient(145deg,rgba(37,99,235,.12),rgba(30,64,175,.05))", border: "1px solid rgba(96,165,250,.3)", borderRadius: 14, padding: "14px 18px", marginBottom: 18, display: "flex", alignItems: "center", gap: 14, flexWrap: "wrap" }}>
        <div style={{ fontSize: 26 }}>💡</div>
        <div style={{ flex: 1, minWidth: 260, fontSize: 12, lineHeight: 1.8, color: "#93c5fd" }}>
          <b style={{ color: "#fff", fontSize: 13 }}>راهنمای بارگذاری فایل اکسل شعب:</b><br />
          فایل اکسل شما باید در ردیف اول (عنوان ستون‌ها) شامل ستون‌های: <b>«کد شعبه»</b>، <b>«نام شعبه»</b>، <b>«استان»</b> و <b>«آدرس شعبه»</b> باشد.<br />
          برای ورود یکجای زیرمجموعه‌ها، ستونی با عنوان <b>«بخش‌ها و شماره‌ها»</b> اضافه کنید و فرمت آن را به صورت <code>نام بخش: شماره | نام بخش دوم: شماره دوم</code> بنویسید (یا دکمه «دانلود قالب نمونه اکسل» را کلیک کنید).
        </div>
      </div>
      {/* Search */}
      <div style={{ background: "rgba(255,255,255,.04)", border: "1px solid rgba(201,168,76,.15)", borderRadius: 14, padding: 16, marginBottom: 18 }}>
        <div style={{ position: "relative", maxWidth: 520 }}>
          <span style={{ position: "absolute", right: 14, top: "50%", transform: "translateY(-50%)", color: "#5a7a9a", fontSize: 16 }}>🔍</span>
          <input value={search} onChange={(e) => { setSearch(e.target.value); setPageIdx(0); }} placeholder="جستجو بر اساس کد شعبه، نام شعبه، استان، آدرس..." style={{ width: "100%", background: "rgba(255,255,255,.08)", border: "1px solid rgba(201,168,76,.25)", borderRadius: 10, padding: "12px 44px 12px 14px", color: "#e8d5a3", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 13 }} />
          {search && <button onClick={() => setSearch("")} style={{ position: "absolute", left: 10, top: "50%", transform: "translateY(-50%)", background: "none", border: "none", color: "#5a7a9a", fontSize: 18, cursor: "pointer" }}>×</button>}
        </div>
      </div>
      {/* Table */}
      <div style={{ background: "rgba(15,35,71,.4)", border: "1px solid rgba(201,168,76,.15)", borderRadius: 16, overflow: "hidden", boxShadow: "0 8px 28px rgba(0,0,0,.3)" }}>
        <div style={{ overflowX: "auto" }}>
          <table className="cash-table" style={{ width: "100%" }}>
            <thead><tr><th style={{ width: 56 }}>ردیف</th><th style={{ width: 100 }}>کد شعبه</th><th style={{ minWidth: 150 }}>نام شعبه</th><th style={{ width: 100 }}>استان</th><th style={{ minWidth: 200 }}>آدرس شعبه</th><th style={{ width: 80 }}>بخش‌ها</th><th style={{ width: 140, textAlign: "center" }}>عملیات</th></tr></thead>
            <tbody>
              {paged.length === 0 ? (<tr><td colSpan={7} style={{ padding: 50, color: "#5a7a9a", textAlign: "center" }}><div style={{ fontSize: 46, marginBottom: 8 }}>🏢</div><div style={{ fontSize: 14, fontWeight: 700 }}>هیچ شعبه‌ای یافت نشد</div><div style={{ fontSize: 12, marginTop: 4 }}>{search ? "فیلتر جستجو را تغییر دهید" : "شعبه جدیدی اضافه کنید"}</div></td></tr>) : (
                paged.map((b, idx) => (<tr key={b.id} className="r-note">
                  <td style={{ color: "#5a7a9a", fontSize: 12, fontWeight: 700 }}>{pageIdx * pageSize + idx + 1}</td>
                  <td style={{ fontWeight: 800, color: "#60a5fa", direction: "ltr", fontFamily: "monospace" }}>{b.branchCode || "—"}</td>
                  <td style={{ color: "#f0d98a", fontWeight: 700, textAlign: "right" }}>{b.branchName || "—"}</td>
                  <td style={{ color: "#a78bfa", fontSize: 12 }}>{b.province || "—"}</td>
                  <td style={{ color: "#9bb5d4", textAlign: "right", maxWidth: 250, whiteSpace: "nowrap", overflow: "hidden", textOverflow: "ellipsis" }} title={b.address}>{b.address || "—"}</td>
                  <td style={{ textAlign: "center" }}><span style={{ background: "rgba(96,165,250,.15)", color: "#60a5fa", padding: "4px 10px", borderRadius: 20, fontSize: 12, fontWeight: 700 }}>{(b.departments || []).length}</span></td>
                  <td><div style={{ display: "flex", gap: 6, justifyContent: "center" }}>
                    <button onClick={() => setDetailView(b)} title="جزئیات" style={{ width: 34, height: 34, borderRadius: 8, background: "rgba(96,165,250,.12)", border: "1px solid rgba(96,165,250,.3)", cursor: "pointer", fontSize: 16 }}>👁️</button>
                    <button onClick={() => { setEditing(b); setShowForm(true); }} title="ویرایش" style={{ width: 34, height: 34, borderRadius: 8, background: "rgba(250,204,21,.1)", border: "1px solid rgba(250,204,21,.3)", cursor: "pointer", fontSize: 16 }}>✏️</button>
                    <button onClick={() => setConfirmDelete(b.id)} title="حذف" style={{ width: 34, height: 34, borderRadius: 8, background: "rgba(220,38,38,.1)", border: "1px solid rgba(220,38,38,.3)", cursor: "pointer", fontSize: 16 }}>🗑️</button>
                  </div></td>
                </tr>))
              )}
            </tbody>
          </table>
        </div>
        {totalPages > 1 && (<div style={{ padding: "14px 18px", borderTop: "1px solid rgba(255,255,255,.06)", display: "flex", justifyContent: "space-between", alignItems: "center", flexWrap: "wrap", gap: 10 }}><div style={{ color: "#5a7a9a", fontSize: 12 }}>نمایش {pageIdx * pageSize + 1} تا {Math.min((pageIdx + 1) * pageSize, filtered.length)} از {filtered.length} شعبه</div><div style={{ display: "flex", gap: 6, alignItems: "center" }}><button disabled={pageIdx === 0} onClick={() => setPageIdx(p => Math.max(0, p - 1))} style={{ padding: "6px 14px", borderRadius: 8, border: "1px solid rgba(255,255,255,.1)", background: pageIdx === 0 ? "rgba(255,255,255,.02)" : "rgba(255,255,255,.06)", color: pageIdx === 0 ? "#5a7a9a" : "#9bb5d4", cursor: pageIdx === 0 ? "not-allowed" : "pointer", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 12 }}>← قبلی</button><span style={{ color: "#f0d98a", fontSize: 12, fontWeight: 700, padding: "0 8px" }}>{pageIdx + 1} / {totalPages}</span><button disabled={pageIdx >= totalPages - 1} onClick={() => setPageIdx(p => Math.min(totalPages - 1, p + 1))} style={{ padding: "6px 14px", borderRadius: 8, border: "1px solid rgba(255,255,255,.1)", background: pageIdx >= totalPages - 1 ? "rgba(255,255,255,.02)" : "rgba(255,255,255,.06)", color: pageIdx >= totalPages - 1 ? "#5a7a9a" : "#9bb5d4", cursor: pageIdx >= totalPages - 1 ? "not-allowed" : "pointer", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 12 }}>بعدی →</button></div></div>)}
      </div>
      {/* Form Modal */}
      {showForm && <BranchFormModal initial={editing} onSubmit={handleSubmit} onCancel={() => { setShowForm(false); setEditing(null); }} />}
      {/* Detail Modal */}
      {detailView && (
        <div style={{ position: "fixed", inset: 0, background: "rgba(0,0,0,.78)", display: "flex", alignItems: "center", justifyContent: "center", zIndex: 1100, padding: 20 }} onClick={() => setDetailView(null)}>
          <div onClick={(e) => e.stopPropagation()} style={{ background: "linear-gradient(145deg,#0d1f3c,#111827)", border: "1px solid rgba(201,168,76,.35)", borderRadius: 18, maxWidth: 620, width: "100%", maxHeight: "90vh", display: "flex", flexDirection: "column", boxShadow: "0 20px 60px rgba(0,0,0,.6)", overflow: "hidden" }}>
            <div style={{ background: "linear-gradient(135deg,#2563eb,#1e40af)", padding: "18px 22px", display: "flex", justifyContent: "space-between", alignItems: "center" }}><div style={{ color: "#fff", fontWeight: 800, fontSize: 16 }}>📋 جزئیات شعبه</div><button onClick={() => setDetailView(null)} style={{ background: "rgba(255,255,255,.15)", border: "none", color: "#fff", fontSize: 20, cursor: "pointer", borderRadius: 6, width: 30, height: 30 }}>×</button></div>
            <div style={{ padding: 22, overflowY: "auto", flex: 1 }}>
              <div style={{ display: "flex", flexDirection: "column", gap: 10, fontSize: 13, marginBottom: 20 }}>
                {[["کد شعبه", detailView.branchCode], ["نام شعبه", detailView.branchName], ["استان", detailView.province], ["آدرس شعبه", detailView.address]].map(([label, value]) => (<div key={label as string} style={{ display: "flex", justifyContent: "space-between", padding: "9px 12px", background: "rgba(255,255,255,.04)", borderRadius: 8, border: "1px solid rgba(255,255,255,.06)" }}><span style={{ color: "#5a7a9a" }}>{label}</span><span style={{ color: "#e8d5a3", fontWeight: 700, maxWidth: "60%", textAlign: "left" }}>{value || "—"}</span></div>))}
              </div>
              <div style={{ marginBottom: 16 }}>
                <div style={{ display: "flex", alignItems: "center", gap: 10, marginBottom: 14 }}>
                  <div style={{ width: 36, height: 36, borderRadius: 10, background: "linear-gradient(135deg,#c9a84c,#a07830)", display: "flex", alignItems: "center", justifyContent: "center", fontSize: 18 }}>📇</div>
                  <div><div style={{ color: "#f0d98a", fontWeight: 800, fontSize: 15 }}>بخش‌های شعبه و شماره تماس</div><div style={{ color: "#5a7a9a", fontSize: 11 }}>{(detailView.departments || []).length} بخش ثبت شده</div></div>
                </div>
                {(!detailView.departments || detailView.departments.length === 0) ? (
                  <div style={{ padding: 30, textAlign: "center", background: "rgba(255,255,255,.03)", border: "1px dashed rgba(201,168,76,.2)", borderRadius: 12 }}><div style={{ fontSize: 36, marginBottom: 8 }}>📭</div><div style={{ color: "#5a7a9a", fontSize: 13 }}>هیچ بخشی ثبت نشده است</div></div>
                ) : (
                  <div style={{ borderRadius: 12, overflow: "hidden", border: "1px solid rgba(201,168,76,.15)" }}>
                    <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 13 }}>
                      <thead><tr><th style={{ background: "rgba(201,168,76,.15)", color: "#f0d98a", padding: "10px 14px", fontWeight: 700, textAlign: "right", borderBottom: "1px solid rgba(201,168,76,.15)", width: 50 }}>ردیف</th><th style={{ background: "rgba(201,168,76,.15)", color: "#f0d98a", padding: "10px 14px", fontWeight: 700, textAlign: "right", borderBottom: "1px solid rgba(201,168,76,.15)" }}>نام بخش کاری</th><th style={{ background: "rgba(201,168,76,.15)", color: "#f0d98a", padding: "10px 14px", fontWeight: 700, textAlign: "center", borderBottom: "1px solid rgba(201,168,76,.15)" }}>شماره تماس</th></tr></thead>
                      <tbody>
                        {detailView.departments.map((dep, i) => (<tr key={dep.id} style={{ background: i % 2 === 0 ? "rgba(15,35,71,.5)" : "rgba(20,20,40,.5)" }}>
                          <td style={{ padding: "10px 14px", color: "#5a7a9a", fontWeight: 700, borderBottom: "1px solid rgba(255,255,255,.04)", textAlign: "center" }}>{i + 1}</td>
                          <td style={{ padding: "10px 14px", color: "#e8d5a3", fontWeight: 700, borderBottom: "1px solid rgba(255,255,255,.04)", textAlign: "right" }}><span style={{ display: "inline-flex", alignItems: "center", gap: 8 }}><span style={{ width: 28, height: 28, borderRadius: 7, background: "linear-gradient(135deg,rgba(96,165,250,.2),rgba(37,99,235,.1))", display: "inline-flex", alignItems: "center", justifyContent: "center", fontSize: 14 }}>🏛️</span>{dep.departmentName}</span></td>
                          <td style={{ padding: "10px 14px", borderBottom: "1px solid rgba(255,255,255,.04)", textAlign: "center" }}><a href={`tel:${dep.phone}`} style={{ color: "#34d399", textDecoration: "none", fontFamily: "monospace", fontSize: 13, direction: "ltr", display: "inline-flex", alignItems: "center", gap: 6 }}>📞 {dep.phone || "—"}</a></td>
                        </tr>))}
                      </tbody>
                    </table>
                  </div>
                )}
              </div>
            </div>
            <div style={{ padding: "14px 22px", borderTop: "1px solid rgba(255,255,255,.06)", display: "flex", gap: 10 }}>
              <button onClick={() => { setEditing(detailView); setDetailView(null); setShowForm(true); }} style={{ flex: 1, padding: 11, borderRadius: 9, background: "linear-gradient(135deg,#facc15,#b45309)", border: "none", color: "#1e293b", cursor: "pointer", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 13, fontWeight: 800 }}>✏️ ویرایش</button>
              <button onClick={() => setDetailView(null)} style={{ padding: "11px 26px", borderRadius: 9, background: "rgba(255,255,255,.06)", border: "1px solid rgba(255,255,255,.1)", color: "#9bb5d4", cursor: "pointer", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 13, fontWeight: 700 }}>بستن</button>
            </div>
          </div>
        </div>
      )}
      {/* Delete Confirm */}
      {confirmDelete !== null && (<div style={{ position: "fixed", inset: 0, background: "rgba(0,0,0,.75)", display: "flex", alignItems: "center", justifyContent: "center", zIndex: 1100, padding: 20 }}><div style={{ background: "linear-gradient(145deg,#0d1f3c,#111827)", border: "1px solid rgba(220,38,38,.3)", borderRadius: 16, padding: 24, maxWidth: 380, width: "100%", textAlign: "center" }}><div style={{ fontSize: 48, marginBottom: 12 }}>⚠️</div><div style={{ color: "#f0d98a", fontSize: 16, fontWeight: 800, marginBottom: 8 }}>حذف شعبه</div><div style={{ color: "#9bb5d4", fontSize: 13, marginBottom: 20 }}>آیا از حذف این شعبه مطمئن هستید؟</div><div style={{ display: "flex", gap: 10 }}><button onClick={() => setConfirmDelete(null)} style={{ flex: 1, padding: "10px", borderRadius: 9, background: "rgba(255,255,255,.06)", border: "1px solid rgba(255,255,255,.1)", color: "#9bb5d4", cursor: "pointer", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 13, fontWeight: 700 }}>انصراف</button><button onClick={() => handleDelete(confirmDelete)} style={{ flex: 1, padding: "10px", borderRadius: 9, background: "linear-gradient(135deg,#dc2626,#991b1b)", border: "none", color: "#fff", cursor: "pointer", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 13, fontWeight: 700 }}>حذف</button></div></div></div>)}
    </div>
  );
}

// ══════════════════════════════════════════════════════════════════════════════
// BRANCH FORM MODAL — فرم افزودن/ویرایش شعبه با بخش‌ها
// ══════════════════════════════════════════════════════════════════════════════
function BranchFormModal({ initial, onSubmit, onCancel }: { initial: BranchRecord | null; onSubmit: (data: BranchRecord) => void; onCancel: () => void }) {
  const [branchCode, setBranchCode] = useState(initial?.branchCode || "");
  const [branchName, setBranchName] = useState(initial?.branchName || "");
  const [province, setProvince] = useState(initial?.province || "");
  const [address, setAddress] = useState(initial?.address || "");
  const [departments, setDepartments] = useState<BranchDepartment[]>(initial?.departments || []);
  const [newDeptName, setNewDeptName] = useState("");
  const [newDeptPhone, setNewDeptPhone] = useState("");
  const [editingDeptId, setEditingDeptId] = useState<number | null>(null);
  const [editDeptName, setEditDeptName] = useState("");
  const [editDeptPhone, setEditDeptPhone] = useState("");
  const addDepartment = () => { if (!newDeptName.trim()) { alert("لطفاً نام بخش کاری را وارد کنید"); return; } setDepartments(prev => [...prev, { id: Date.now(), departmentName: newDeptName.trim(), phone: newDeptPhone.trim() }]); setNewDeptName(""); setNewDeptPhone(""); };
  const removeDepartment = (id: number) => { setDepartments(prev => prev.filter(d => d.id !== id)); };
  const startEditDept = (dep: BranchDepartment) => { setEditingDeptId(dep.id); setEditDeptName(dep.departmentName); setEditDeptPhone(dep.phone); };
  const saveEditDept = () => { if (!editDeptName.trim()) return; setDepartments(prev => prev.map(d => d.id === editingDeptId ? { ...d, departmentName: editDeptName.trim(), phone: editDeptPhone.trim() } : d)); setEditingDeptId(null); setEditDeptName(""); setEditDeptPhone(""); };
  const cancelEditDept = () => { setEditingDeptId(null); setEditDeptName(""); setEditDeptPhone(""); };
  const handleSubmit = (e: React.FormEvent) => { e.preventDefault(); if (!branchCode.trim() || !branchName.trim()) { alert("لطفاً کد شعبه و نام شعبه را وارد کنید"); return; } onSubmit({ id: initial?.id || Date.now(), branchCode: branchCode.trim(), branchName: branchName.trim(), province: province.trim(), address: address.trim(), departments, createdAt: initial?.createdAt || todayStr() }); };
  const fieldStyle: React.CSSProperties = { width: "100%", background: "rgba(255,255,255,.08)", border: "1px solid rgba(201,168,76,.25)", borderRadius: 9, padding: "10px 14px", color: "#e8d5a3", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 13 };
  const labelStyle: React.CSSProperties = { color: "#9bb5d4", fontSize: 12, marginBottom: 6, display: "block", fontWeight: 600 };

  return (
    <div style={{ position: "fixed", inset: 0, background: "rgba(0,0,0,.78)", display: "flex", alignItems: "center", justifyContent: "center", zIndex: 1100, padding: 20 }}>
      <div style={{ background: "linear-gradient(145deg,#0d1f3c,#111827)", border: "1px solid rgba(201,168,76,.35)", borderRadius: 18, width: "100%", maxWidth: 680, maxHeight: "92vh", display: "flex", flexDirection: "column", boxShadow: "0 20px 60px rgba(0,0,0,.6)" }}>
        <div style={{ padding: "18px 22px", borderBottom: "1px solid rgba(255,255,255,.06)", display: "flex", alignItems: "center", justifyContent: "space-between" }}>
          <div style={{ color: "#f0d98a", fontWeight: 800, fontSize: 17 }}>{initial ? "✏️ ویرایش اطلاعات شعبه" : "➕ افزودن شعبه جدید"}</div>
          <button onClick={onCancel} style={{ background: "transparent", border: "none", color: "#5a7a9a", fontSize: 22, cursor: "pointer" }}>×</button>
        </div>
        <form onSubmit={handleSubmit} style={{ padding: 22, overflowY: "auto", display: "flex", flexDirection: "column", gap: 14, flex: 1 }}>
          <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 12 }}>
            <div><label style={labelStyle}>کد شعبه *</label><input value={branchCode} onChange={(e) => setBranchCode(e.target.value)} style={fieldStyle} placeholder="مثلاً 1001" /></div>
            <div><label style={labelStyle}>نام شعبه *</label><input value={branchName} onChange={(e) => setBranchName(e.target.value)} style={fieldStyle} placeholder="مثلاً شعبه مرکزی" /></div>
          </div>
          <div><label style={labelStyle}>نام استان</label><input value={province} onChange={(e) => setProvince(e.target.value)} style={fieldStyle} placeholder="مثلاً تهران" /></div>
          <div><label style={labelStyle}>آدرس شعبه</label><textarea value={address} onChange={(e) => setAddress(e.target.value)} rows={2} style={{ ...fieldStyle, resize: "vertical" }} placeholder="آدرس کامل شعبه" /></div>
          {/* Departments Section */}
          <div style={{ borderTop: "1px solid rgba(201,168,76,.2)", paddingTop: 16, marginTop: 4 }}>
            <div style={{ display: "flex", alignItems: "center", gap: 10, marginBottom: 14 }}>
              <div style={{ width: 32, height: 32, borderRadius: 8, background: "linear-gradient(135deg,#c9a84c,#a07830)", display: "flex", alignItems: "center", justifyContent: "center", fontSize: 16 }}>📇</div>
              <div><div style={{ color: "#f0d98a", fontWeight: 800, fontSize: 14 }}>بخش‌های شعبه و شماره تماس</div><div style={{ color: "#5a7a9a", fontSize: 11 }}>واحدهای کاری شعبه و شماره تماس آنها</div></div>
            </div>
            {departments.length > 0 && (
              <div style={{ borderRadius: 10, overflow: "hidden", border: "1px solid rgba(201,168,76,.15)", marginBottom: 14 }}>
                <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 12 }}>
                  <thead><tr><th style={{ background: "rgba(201,168,76,.12)", color: "#f0d98a", padding: "8px 12px", fontWeight: 700, textAlign: "right", borderBottom: "1px solid rgba(201,168,76,.1)", width: 40 }}>ردیف</th><th style={{ background: "rgba(201,168,76,.12)", color: "#f0d98a", padding: "8px 12px", fontWeight: 700, textAlign: "right", borderBottom: "1px solid rgba(201,168,76,.1)" }}>نام بخش کاری</th><th style={{ background: "rgba(201,168,76,.12)", color: "#f0d98a", padding: "8px 12px", fontWeight: 700, textAlign: "center", borderBottom: "1px solid rgba(201,168,76,.1)" }}>شماره تماس</th><th style={{ background: "rgba(201,168,76,.12)", color: "#f0d98a", padding: "8px 12px", fontWeight: 700, textAlign: "center", borderBottom: "1px solid rgba(201,168,76,.1)", width: 90 }}>عملیات</th></tr></thead>
                  <tbody>
                    {departments.map((dep, i) => (<tr key={dep.id} style={{ background: i % 2 === 0 ? "rgba(15,35,71,.5)" : "rgba(20,20,40,.5)" }}>
                      {editingDeptId === dep.id ? (<>
                        <td style={{ padding: "6px 10px", borderBottom: "1px solid rgba(255,255,255,.04)", textAlign: "center", color: "#5a7a9a" }}>{i + 1}</td>
                        <td style={{ padding: "6px 10px", borderBottom: "1px solid rgba(255,255,255,.04)" }}><input value={editDeptName} onChange={e => setEditDeptName(e.target.value)} style={{ ...fieldStyle, padding: "6px 10px", fontSize: 12 }} /></td>
                        <td style={{ padding: "6px 10px", borderBottom: "1px solid rgba(255,255,255,.04)" }}><input value={editDeptPhone} onChange={e => setEditDeptPhone(e.target.value)} style={{ ...fieldStyle, padding: "6px 10px", fontSize: 12, direction: "ltr", textAlign: "right" }} /></td>
                        <td style={{ padding: "6px 10px", borderBottom: "1px solid rgba(255,255,255,.04)", textAlign: "center" }}><div style={{ display: "flex", gap: 4, justifyContent: "center" }}><button type="button" onClick={saveEditDept} style={{ width: 28, height: 28, borderRadius: 6, background: "rgba(5,150,105,.2)", border: "1px solid rgba(5,150,105,.4)", cursor: "pointer", fontSize: 14 }} title="ذخیره">✅</button><button type="button" onClick={cancelEditDept} style={{ width: 28, height: 28, borderRadius: 6, background: "rgba(220,38,38,.1)", border: "1px solid rgba(220,38,38,.3)", cursor: "pointer", fontSize: 14 }} title="لغو">❌</button></div></td>
                      </>) : (<>
                        <td style={{ padding: "8px 12px", color: "#5a7a9a", fontWeight: 700, borderBottom: "1px solid rgba(255,255,255,.04)", textAlign: "center" }}>{i + 1}</td>
                        <td style={{ padding: "8px 12px", color: "#e8d5a3", fontWeight: 700, borderBottom: "1px solid rgba(255,255,255,.04)", textAlign: "right" }}>{dep.departmentName}</td>
                        <td style={{ padding: "8px 12px", color: "#34d399", borderBottom: "1px solid rgba(255,255,255,.04)", textAlign: "center", fontFamily: "monospace", direction: "ltr" }}>{dep.phone || "—"}</td>
                        <td style={{ padding: "8px 12px", borderBottom: "1px solid rgba(255,255,255,.04)", textAlign: "center" }}><div style={{ display: "flex", gap: 4, justifyContent: "center" }}><button type="button" onClick={() => startEditDept(dep)} style={{ width: 28, height: 28, borderRadius: 6, background: "rgba(250,204,21,.1)", border: "1px solid rgba(250,204,21,.3)", cursor: "pointer", fontSize: 13 }} title="ویرایش">✏️</button><button type="button" onClick={() => removeDepartment(dep.id)} style={{ width: 28, height: 28, borderRadius: 6, background: "rgba(220,38,38,.1)", border: "1px solid rgba(220,38,38,.3)", cursor: "pointer", fontSize: 13 }} title="حذف">🗑️</button></div></td>
                      </>)}
                    </tr>))}
                  </tbody>
                </table>
              </div>
            )}
            {/* Add new department */}
            <div style={{ background: "rgba(96,165,250,.06)", border: "1px solid rgba(96,165,250,.2)", borderRadius: 10, padding: 14 }}>
              <div style={{ color: "#60a5fa", fontSize: 12, fontWeight: 700, marginBottom: 10 }}>➕ افزودن بخش جدید</div>
              <div style={{ display: "flex", gap: 10, alignItems: "flex-end", flexWrap: "wrap" }}>
                <div style={{ flex: 1, minWidth: 160 }}><label style={{ ...labelStyle, fontSize: 11 }}>نام بخش کاری</label><input value={newDeptName} onChange={e => setNewDeptName(e.target.value)} style={fieldStyle} placeholder="مثلاً واحد تسهیلات" onKeyDown={e => { if (e.key === "Enter") { e.preventDefault(); addDepartment(); } }} /></div>
                <div style={{ flex: 1, minWidth: 140 }}><label style={{ ...labelStyle, fontSize: 11 }}>شماره تماس</label><input value={newDeptPhone} onChange={e => setNewDeptPhone(e.target.value)} style={{ ...fieldStyle, direction: "ltr", textAlign: "right" }} placeholder="021-xxxxxxxx" onKeyDown={e => { if (e.key === "Enter") { e.preventDefault(); addDepartment(); } }} /></div>
                <button type="button" onClick={addDepartment} style={{ padding: "10px 20px", borderRadius: 9, background: "linear-gradient(135deg,#059669,#047857)", border: "none", color: "#fff", cursor: "pointer", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 12, fontWeight: 700, whiteSpace: "nowrap", boxShadow: "0 4px 12px rgba(5,150,105,.3)" }}>➕ افزودن</button>
              </div>
            </div>
          </div>
          {/* Submit */}
          <div style={{ display: "flex", gap: 10, marginTop: 8 }}>
            <button type="button" onClick={onCancel} style={{ flex: 1, padding: 12, borderRadius: 10, background: "rgba(255,255,255,.06)", border: "1px solid rgba(255,255,255,.1)", color: "#9bb5d4", cursor: "pointer", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 13, fontWeight: 700 }}>انصراف</button>
            <button type="submit" style={{ flex: 1, padding: 12, borderRadius: 10, background: "linear-gradient(135deg,#2563eb,#1e40af)", border: "none", color: "#fff", cursor: "pointer", fontFamily: "'Vazirmatn',Tahoma,sans-serif", fontSize: 13, fontWeight: 700, boxShadow: "0 6px 18px rgba(37,99,235,.3)" }}>{initial ? "ذخیره تغییرات" : "ثبت شعبه"}</button>
          </div>
        </form>
      </div>
    </div>
  );
}
// ══════════════════════════════════════════════════════════════════════════════
// COMING SOON PAGE (placeholder for unimplemented pages)
// ══════════════════════════════════════════════════════════════════════════════
function ComingSoon({ title }: { title: string }) {
  return (
    <div className="page-section coming-soon">
      <div style={{ fontSize: 64 }}>🚧</div>
      <div style={{ fontSize: 20, fontWeight: 700 }}>{title}</div>
      <div style={{ fontSize: 14, color: "#5a7a9a" }}>این بخش در حال توسعه است...</div>
    </div>
  );
}

// ══════════════════════════════════════════════════════════════════════════════
// APP — Main Component
// ══════════════════════════════════════════════════════════════════════════════
export default function App() {
  const [showSplash, setShowSplash] = useState(true);
  const [page, setPage] = useState<Page>("home");
  const [menuOpen, setMenuOpen] = useState(false);
  const [showCalendar, setShowCalendar] = useState(false);
  const [favorites, setFavorites] = useState<string[]>(() => load("bank_favorites_v1", []));
  const toggleFavorite = (id: string) => {
    setFavorites(prev => {
      const next = prev.includes(id) ? prev.filter(f => f !== id) : [...prev, id];
      save("bank_favorites_v1", next);
      return next;
    });
  };

  // مهاجرت داده‌ها از localStorage به IndexedDB در اولین بار
  useState(() => {
    import("./db").then(({ migrateFromLocalStorage }) => migrateFromLocalStorage()).catch(() => {});
  });
  const [settings, setSettings] = useState<Settings>(() => load(SETTINGS_KEY, defaultSettings));
  const [fundData, setFundData] = useState<FundData>(() => normalizeFundData(load(STORAGE_KEY, defData())));
  const [fundDaily, setFundDaily] = useState<DailyData>(() => load(DAILY_KEY, defDaily()));
  const [chequePrint, setChequePrint] = useState<ChequeRecord | null>(null);
  const [saftePrint, setSaftePrint] = useState<SafteSaleData | null>(null);
  const [sanadPrintData, setSanadPrintData] = useState<{ row: Acc250Row; isPositive: boolean; absMablagh: number; type: "sarfasl" | "customer"; counterName: string; counterCode: string; counterSibaei: string; accountNo: string; accountName: string; desc: string; debtorMode?: "normal" | "inheritance"; deceasedAccountNo?: string; balanceClose?: number; balanceAfter?: number; } | null>(null);
  const [chequeBargashtiPrint, setChequeBargashtiPrint] = useState<{ customer: { name: string; nationalId: string; accountNo: string; branch: string; phone?: string }; headers: string[]; rows: string[][]; selections: Record<string, string>; sourceId: number } | null>(null);
  const [soratHesabPrint, setSoratHesabPrint] = useState<{ name: string; nationalId: string; phone: string; accountNo: string; dateFrom: string; dateTo: string; operationType: string; amountFrom: string; amountTo: string } | null>(null);
  const [giftCardPrint, setGiftCardPrint] = useState<any>(null);
  const [reqSaftePrint, setReqSaftePrint] = useState<any>(null);
  const [reqEbtalPrint, setReqEbtalPrint] = useState<any>(null);
  const [ersTablePrint, setErsTablePrint] = useState<any>(null);
  const [vagozariPrintNode, setVagozariPrintNode] = useState<React.ReactNode | null>(null);

  const handleSaveSettings = (newSettings: Settings) => {
    setSettings(newSettings);
    save(SETTINGS_KEY, newSettings);
  };

  const goTo = (p: Page) => { setPage(p); setMenuOpen(false); setChequePrint(null); setSaftePrint(null); setSanadPrintData(null); setChequeBargashtiPrint(null); setSoratHesabPrint(null); setGiftCardPrint(null); setReqSaftePrint(null); setReqEbtalPrint(null); setErsTablePrint(null); };

   const menuItems: { id: Page; icon: string; title: string }[] = [
     { id: "home", icon: "🏠", title: "صفحه اصلی" },
     { id: "khazane", icon: "🏦", title: "خزانه شعبه" },
     { id: "forms", icon: "📝", title: "فرم‌های شعبه" },
     { id: "requests", icon: "📩", title: "درخواست‌ها" },
     { id: "circulars", icon: "📢", title: "بخشنامه‌ها" },
     { id: "accounting", icon: "🧮", title: "حسابداری" },
     { id: "calc" as Page, icon: "🔢", title: "محاسبات" },
     { id: "chakavak", icon: "🕊️", title: "چکاوک" },
     { id: "customers", icon: "👥", title: "مشتریان" },
     { id: "branchInfo" as Page, icon: "🏢", title: "اطلاعات شعب" },
     { id: "settings", icon: "⚙️", title: "تنظیمات" },
   ];

  if (showSplash) return <SplashScreen onFinish={() => setShowSplash(false)} />;

  return (
    <div className="app-root" style={{ minHeight: "100vh", background: "linear-gradient(135deg,#0a1628 0%,#0f2347 50%,#0a1628 100%)", fontFamily: "'Vazirmatn','Tahoma',sans-serif", direction: "rtl" }}>
      <style>{CSS}</style>

      {/* Print views */}
      {page === "fund" && <div className="print-view"><PrintView data={fundData} daily={fundDaily} /></div>}
      {chequePrint && <div className="print-view"><ChequeReceiptPrint record={chequePrint} /></div>}
      {saftePrint && <div className="print-view"><SafteReceiptPrint data={saftePrint} /></div>}
      {sanadPrintData && (
        <div className="print-view">
          <div style={{ fontFamily: "'Vazirmatn','Tahoma',sans-serif", direction: "rtl", background: "#fff", color: "#1E3A5F", padding: "10px 8px", width: "100%", maxWidth: "100%", margin: 0 }}>
            <div style={{ background: "#0F2347", borderRadius: 8, padding: "14px 20px", display: "flex", alignItems: "center", justifyContent: "space-between", marginBottom: 20, borderRight: "5px solid #B8860B" }}>
              <div style={{ display: "flex", alignItems: "center", gap: 10 }}>
                {settings.logo ? <img src={settings.logo} alt="لوگو" style={{ width: 36, height: 36, borderRadius: 8, objectFit: "cover" }} /> : <div style={{ width: 36, height: 36, background: "linear-gradient(135deg,#B8860B,#8B6508)", borderRadius: 8, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 18 }}>🏦</div>}
                <div><div style={{ color: "#F5E6C0", fontSize: 14, fontWeight: 800 }}>سند حسابداری</div><div style={{ color: "#6B7C93", fontSize: 9 }}>{settings.bankName} — {settings.branchName} (کد: {settings.branchCode})</div></div>
              </div>
              <div style={{ color: "#F5E6C0", fontSize: 10, fontWeight: 600 }}>تاریخ: {todayStr()}</div>
            </div>

            <div style={{ marginBottom: 16, display: "flex", flexDirection: "column", gap: 10 }}>
              {(sanadPrintData as any).saymaInfo && (
                <div style={{ border: "2px solid #2563eb", borderRadius: 8, padding: "10px 14px" }}>
                  <div style={{ fontSize: 11, lineHeight: 2, display: "flex", flexDirection: "column", gap: 6 }}>
                    <div><span style={{ color: "#6a8aaa" }}>کد قالب: </span><b style={{ color: "#60a5fa", direction: "ltr" }}>{(sanadPrintData as any).saymaInfo.codeSayma}</b></div>
                    <div style={{ display: "flex", justifyContent: "space-between", gap: 16, flexWrap: "wrap" }}>
                      <div><span style={{ color: "#6a8aaa" }}>قالب: </span><b style={{ color: "#93c5fd", direction: "ltr" }}>{(sanadPrintData as any).saymaInfo.codeSarfasl}</b></div>
                      <div><span style={{ color: "#6a8aaa" }}>شرح قالب: </span><b style={{ color: "#0F2347" }}>{(sanadPrintData as any).saymaInfo.nameSarfasl}</b></div>
                    </div>
                  </div>
                </div>
              )}
              <div style={{ border: "2px solid #B8860B", borderRadius: 8, padding: "10px 14px" }}>
                <div style={{ fontWeight: 700, fontSize: 11, color: "#B8860B", marginBottom: 4 }}>مبلغ سند</div>
                <div style={{ fontWeight: 800, fontSize: 14, color: "#0F2347" }}>{fmtR(sanadPrintData.absMablagh)} ریال</div>
                <div style={{ fontSize: 9, color: "#6B7C93", marginTop: 2 }}>{numToWords(sanadPrintData.absMablagh)} ریال</div>
              </div>
            </div>

            <div style={{ display: "flex", gap: 16, marginBottom: 16 }}>
              <div style={{ flex: 1, border: "2px solid #1A7A4A", borderRadius: 8, overflow: "hidden" }}>
                <div style={{ background: "#1A7A4A", color: "#fff", padding: "8px 12px", fontWeight: 800, fontSize: 13, textAlign: "center" }}>بدهکار</div>
                <div style={{ padding: "12px", fontSize: 12, lineHeight: 2 }}>
                  {sanadPrintData.isPositive ? (
                    sanadPrintData.debtorMode === "inheritance" ? (
                      <>
                        <div>شماره حساب متوفی: <b>{sanadPrintData.deceasedAccountNo || "—"}</b></div>
                        <div>مانده زمان بستن سپرده: <b>{sanadPrintData.balanceClose != null ? fmtR(sanadPrintData.balanceClose) + " ریال" : "—"}</b></div>
                        <div>مانده بعد از بستن حساب: <b>{sanadPrintData.balanceAfter != null ? fmtR(sanadPrintData.balanceAfter) + " ریال" : "—"}</b></div>
                      </>
                    ) : (
                      <><div>نام سرفصل: <b>{sanadPrintData.row.nameSarfasl}</b></div><div>کد سرفصل: <b>{sanadPrintData.row.codeSarfasl}</b></div><div>کد سیبایی: <b>{sanadPrintData.row.codeSibaei || "—"}</b></div></>
                    )
                  ) : sanadPrintData.type === "sarfasl" ? (
                    <><div>نام سرفصل: <b>{sanadPrintData.counterName}</b></div><div>کد سرفصل: <b>{sanadPrintData.counterCode}</b></div><div>کد سیبایی: <b>{sanadPrintData.counterSibaei || "—"}</b></div></>
                  ) : (
                    <><div>شماره حساب: <b>{sanadPrintData.accountNo}</b></div><div>نام صاحب حساب: <b>{sanadPrintData.accountName}</b></div></>
                  )}
                  <div>مبلغ ملاک سند: <b>{fmtR(sanadPrintData.absMablagh)} ریال</b></div>
                </div>
              </div>
              <div style={{ flex: 1, border: "2px solid #C0392B", borderRadius: 8, overflow: "hidden" }}>
                <div style={{ background: "#C0392B", color: "#fff", padding: "8px 12px", fontWeight: 800, fontSize: 13, textAlign: "center" }}>بستانکار</div>
                <div style={{ padding: "12px", fontSize: 12, lineHeight: 2 }}>
                  {!sanadPrintData.isPositive ? (
                    <><div>نام سرفصل: <b>{sanadPrintData.row.nameSarfasl}</b></div><div>کد سرفصل: <b>{sanadPrintData.row.codeSarfasl}</b></div><div>کد سیبایی: <b>{sanadPrintData.row.codeSibaei || "—"}</b></div></>
                  ) : sanadPrintData.type === "sarfasl" ? (
                    <><div>نام سرفصل: <b>{sanadPrintData.counterName}</b></div><div>کد سرفصل: <b>{sanadPrintData.counterCode}</b></div><div>کد سیبایی: <b>{sanadPrintData.counterSibaei || "—"}</b></div></>
                  ) : (
                    <><div>شماره حساب: <b>{sanadPrintData.accountNo}</b></div><div>نام صاحب حساب: <b>{sanadPrintData.accountName}</b></div></>
                  )}
                  <div>مبلغ: <b>{fmtR(sanadPrintData.absMablagh)} ریال</b></div>
                </div>
              </div>
            </div>

            {sanadPrintData.desc && <div style={{ border: "1px solid #C5D5E8", borderRadius: 6, padding: "10px 14px", marginBottom: 16, fontSize: 12, lineHeight: 1.8 }}><b>توضیحات:</b> {sanadPrintData.desc}</div>}

            <div style={{ display: "flex", justifyContent: "space-between", gap: 40, marginTop: 30 }}>
              <div style={{ flex: 1, textAlign: "center" }}><div style={{ fontSize: 10, color: "#6B7C93", fontWeight: 700, marginBottom: 40 }}>امضای صادرکننده سند</div><div style={{ borderTop: "1px solid #333", paddingTop: 6, fontSize: 10, fontWeight: 600 }}>مهر و امضا</div></div>
              <div style={{ flex: 1, textAlign: "center" }}><div style={{ fontSize: 10, color: "#6B7C93", fontWeight: 700, marginBottom: 40 }}>امضای تأییدکننده</div><div style={{ borderTop: "1px solid #333", paddingTop: 6, fontSize: 10, fontWeight: 600 }}>مهر و امضا</div></div>
            </div>
            <div style={{ marginTop: 20, paddingTop: 8, borderTop: "1px solid #B8860B", display: "flex", justifyContent: "space-between", fontSize: 9, color: "#6B7C93" }}><span>سند حسابداری — {settings.bankName}</span><span>تاریخ چاپ: {todayStr()}</span></div>
          </div>
        </div>
      )}
      {chequeBargashtiPrint && (
        <div className="print-view">
          <div style={{ fontFamily: "'Vazirmatn','Tahoma',sans-serif", direction: "rtl", background: "#fff", color: "#1E3A5F", padding: "10px 8px", width: "100%", maxWidth: "100%", margin: 0 }}>
            <div style={{ background: "#0F2347", borderRadius: 8, padding: "14px 20px", display: "flex", alignItems: "center", justifyContent: "space-between", marginBottom: 16, borderRight: "5px solid #B8860B" }}>
              <div style={{ display: "flex", alignItems: "center", gap: 10 }}>
                {settings.logo ? <img src={settings.logo} alt="" style={{ width: 32, height: 32, borderRadius: 6, objectFit: "cover" }} /> : <div style={{ width: 32, height: 32, background: "linear-gradient(135deg,#B8860B,#8B6508)", borderRadius: 6, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 16 }}>🏦</div>}
                <div><div style={{ color: "#F5E6C0", fontSize: 13, fontWeight: 800 }}>گزارش چک‌های برگشتی</div><div style={{ color: "#6B7C93", fontSize: 9 }}>{settings.bankName} — {settings.branchName}</div></div>
              </div>
              <div style={{ color: "#F5E6C0", fontSize: 10, fontWeight: 600 }}>تاریخ: {todayStr()}</div>
            </div>

            <div style={{ border: "1px solid #C5D5E8", borderRadius: 6, padding: "10px 14px", marginBottom: 14, display: "grid", gridTemplateColumns: "1fr 1fr 1fr", gap: 8, fontSize: 12 }}>
              <div>نام: <b>{chequeBargashtiPrint.customer.name || "—"}</b></div>
              <div>کد ملی: <b>{chequeBargashtiPrint.customer.nationalId || "—"}</b></div>
              <div>تلفن: <b>{chequeBargashtiPrint.customer.phone || "—"}</b></div>
            </div>

            {(() => {
              const visiblePrintCols = chequeBargashtiPrint.headers
                .map((h, i) => ({ h, i }))
                .filter(col => String(col.h).trim() !== "ردیف");

              const selectedRows = chequeBargashtiPrint.rows
                .map((row, ri) => ({ row, ri, selection: chequeBargashtiPrint.selections[`${chequeBargashtiPrint.sourceId}-${ri}`] || "" }))
                .filter((item) => item.selection.trim() !== "");

              const selectedCount = selectedRows.length;

              return (
                <>
                <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 10, marginBottom: 14 }}>
                  <thead>
                    <tr style={{ background: "#0F2347" }}>
                      {visiblePrintCols.map((col, i) => <th key={i} style={{ padding: "6px 8px", color: "#F5E6C0", border: "1px solid #1E3A5F", textAlign: "center", fontSize: 9 }}>{col.h}</th>)}
                    </tr>
                  </thead>
                  <tbody>
                    {selectedCount === 0 ? (
                      <tr><td colSpan={visiblePrintCols.length} style={{ padding: "8px 10px", border: "1px solid #dde3ea", textAlign: "center", color: "#999" }}>موردی برای چاپ انتخاب نشده است</td></tr>
                    ) : selectedRows.map(({ row, selection }, printIndex) => (
                      <tr key={printIndex} style={{ background: printIndex % 2 === 0 ? "#fff" : "#F8FAFD" }}>
                        {visiblePrintCols.map((col, ci) => (
                          <td key={ci} style={{ padding: "4px 6px", border: "1px solid #dde3ea", textAlign: "center", fontWeight: col.i === 0 ? 700 : undefined }}>
                            {col.i === 0 ? selection : (row[col.i - 1] || "—")}
                          </td>
                        ))}
                      </tr>
                    ))}
                  </tbody>
                </table>

                {/* متن تعهدنامه */}
                {selectedCount > 0 && (
                  <div style={{ border: "2px solid #B8860B", borderRadius: 8, padding: "16px 20px", marginBottom: 20, lineHeight: 2.4, fontSize: 11, color: "#1E3A5F", textAlign: "justify" }}>
                    اینجانب <b style={{ borderBottom: "1px solid #B8860B", padding: "0 4px" }}>{chequeBargashtiPrint.customer.name || "..............."}</b> با آگاهی از عملیات ناظر بر چک صیادی اعلام می‌دارم درخواست <b style={{ borderBottom: "1px solid #B8860B", padding: "0 4px" }}>{selectedCount}</b> فقره رفع سوء از چک‌های برگشتی اعلامی در جدول بالا را دارم و چنانچه هرگونه ادعا و اعتراضی از سوی ذینفع چک ایجاد شود اینجانب پاسخگو می‌باشم و اعلام می‌دارم یک نسخه از رسید این برگه را نیز دریافت نموده‌ام.
                  </div>
                )}
                </>
              );
            })()}

            <div style={{ display: "flex", justifyContent: "space-between", gap: 40, marginTop: 24 }}>
              <div style={{ flex: 1, textAlign: "center" }}><div style={{ fontSize: 10, color: "#6B7C93", fontWeight: 700, marginBottom: 40 }}>امضای مشتری</div><div style={{ borderTop: "1px solid #333", paddingTop: 6, fontSize: 10 }}>{chequeBargashtiPrint.customer.name || ""}</div></div>
              <div style={{ flex: 1, textAlign: "center" }}><div style={{ fontSize: 10, color: "#6B7C93", fontWeight: 700, marginBottom: 40 }}>امضای متصدی بانک</div><div style={{ borderTop: "1px solid #333", paddingTop: 6, fontSize: 10 }}>مهر و امضا</div></div>
            </div>
            <div style={{ marginTop: 12, borderTop: "1px solid #B8860B", paddingTop: 6, display: "flex", justifyContent: "space-between", fontSize: 8, color: "#6B7C93" }}><span>{settings.bankName}</span><span>تاریخ: {todayStr()}</span></div>
          </div>
        </div>
      )}
      {soratHesabPrint && (() => {
        const isFilled = !!(soratHesabPrint.name);
        const blank = (minW: number) => ({ borderBottom: "1px solid #B8860B", padding: "0 6px", minWidth: minW, display: "inline-block" as const });
        const val = (v: string, minW: number) => isFilled && v ? v : "\u00A0".repeat(Math.max(1, Math.floor(minW / 6)));
        return (
        <div className="print-view">
          <div style={{ fontFamily: "'Vazirmatn','Tahoma',sans-serif", direction: "rtl", background: "#fff", color: "#1E3A5F", padding: "10px 8px", width: "100%", maxWidth: "100%", margin: 0, boxShadow: "none", border: "none", outline: "none" }}>
            <div style={{ background: "#0F2347", borderRadius: 8, padding: "14px 20px", display: "flex", alignItems: "center", justifyContent: "space-between", marginBottom: 20, borderRight: "5px solid #B8860B" }}>
              <div style={{ display: "flex", alignItems: "center", gap: 10 }}>
                {settings.logo ? <img src={settings.logo} alt="" style={{ width: 32, height: 32, borderRadius: 6, objectFit: "cover" }} /> : <div style={{ width: 32, height: 32, background: "linear-gradient(135deg,#B8860B,#8B6508)", borderRadius: 6, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 16 }}>🏦</div>}
                <div><div style={{ color: "#F5E6C0", fontSize: 14, fontWeight: 800 }}>درخواست صورتحساب</div><div style={{ color: "#6B7C93", fontSize: 9 }}>{settings.bankName} — {settings.branchName}</div></div>
              </div>
              <div style={{ color: "#F5E6C0", fontSize: 10, fontWeight: 600 }}>تاریخ: {todayStr()}</div>
            </div>

            <div style={{ border: "2px solid #B8860B", borderRadius: 8, padding: "20px 24px", marginBottom: 18, lineHeight: 3, fontSize: 12, color: "#1E3A5F", textAlign: "justify" }}>
              اینجانب <b style={blank(240)}>{val(soratHesabPrint.name, 240)}</b> به کد ملی <b style={{ ...blank(150), direction: "ltr" }}>{val(soratHesabPrint.nationalId, 150)}</b> دارنده حساب شماره <b style={{ ...blank(210), direction: "ltr" }}>{val(soratHesabPrint.accountNo, 210)}</b> بدین‌وسیله درخواست صدور صورتحساب بانکی خود را با مشخصات ذیل اعلام می‌دارم.
            </div>

            <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 11, marginBottom: 18 }}>
              <tbody>
                <tr style={{ background: "#F8FAFD" }}><td style={{ padding: "22px 14px", border: "1.5px solid #000", fontWeight: 700, width: "30%" }}>نام و نام خانوادگی</td><td style={{ padding: "22px 14px", border: "1.5px solid #000", minHeight: 56 }}>{val(soratHesabPrint.name, 300)}</td></tr>
                <tr><td style={{ padding: "22px 14px", border: "1.5px solid #000", fontWeight: 700 }}>کد ملی</td><td style={{ padding: "22px 14px", border: "1.5px solid #000", direction: "ltr" }}>{val(soratHesabPrint.nationalId, 180)}</td></tr>
                <tr style={{ background: "#F8FAFD" }}><td style={{ padding: "22px 14px", border: "1.5px solid #000", fontWeight: 700 }}>شماره تماس</td><td style={{ padding: "22px 14px", border: "1.5px solid #000", direction: "ltr" }}>{val(soratHesabPrint.phone, 150)}</td></tr>
                <tr><td style={{ padding: "22px 14px", border: "1.5px solid #000", fontWeight: 700 }}>شماره حساب</td><td style={{ padding: "22px 14px", border: "1.5px solid #000", direction: "ltr" }}>{val(soratHesabPrint.accountNo, 225)}</td></tr>
                <tr style={{ background: "#F8FAFD" }}><td style={{ padding: "22px 14px", border: "1.5px solid #000", fontWeight: 700 }}>بازه زمانی</td><td style={{ padding: "22px 14px", border: "1.5px solid #000" }}>{isFilled ? `از ${soratHesabPrint.dateFrom || "—"} تا ${soratHesabPrint.dateTo || "—"}` : `از ${val("", 120)} تا ${val("", 120)}`}</td></tr>
                <tr><td style={{ padding: "22px 14px", border: "1.5px solid #000", fontWeight: 700 }}>نوع عملیات</td><td style={{ padding: "22px 14px", border: "1.5px solid #000" }}>{isFilled ? soratHesabPrint.operationType : "واریز ☐    برداشت ☐    هر دو ☐"}</td></tr>
                <tr><td style={{ padding: "22px 14px", border: "1.5px solid #000", fontWeight: 700 }}>بازه مبلغی (ریال)</td><td style={{ padding: "22px 14px", border: "1.5px solid #000" }}>{isFilled ? `از ${soratHesabPrint.amountFrom ? fmtR(Number(soratHesabPrint.amountFrom)) : "—"} تا ${soratHesabPrint.amountTo ? fmtR(Number(soratHesabPrint.amountTo)) : "—"}` : `از ${val("", 120)} تا ${val("", 120)}`}</td></tr>
              </tbody>
            </table>

            <div style={{ fontSize: 11, color: "#1E3A5F", fontWeight: 700, marginBottom: 24, textAlign: "center" }}>
              هزینه کارمزد طبق تعرفه بانکی دریافت می‌گردد.
            </div>

            <div style={{ display: "flex", justifyContent: "space-between", gap: 40, marginTop: 20 }}>
              <div style={{ flex: 1, textAlign: "center" }}><div style={{ fontSize: 10, color: "#6B7C93", fontWeight: 700, marginBottom: 40 }}>امضای مشتری (درخواست‌دهنده)</div><div style={{ borderTop: "1px solid #333", paddingTop: 6, fontSize: 10, fontWeight: 600 }}>{isFilled ? soratHesabPrint.name : ""}</div></div>
              <div style={{ flex: 1, textAlign: "center" }}><div style={{ fontSize: 10, color: "#6B7C93", fontWeight: 700, marginBottom: 40 }}>امضای متصدی بانک</div><div style={{ borderTop: "1px solid #333", paddingTop: 6, fontSize: 10, fontWeight: 600 }}>مهر و امضا</div></div>
            </div>
            <div style={{ marginTop: 20, paddingTop: 8, borderTop: "1px solid #B8860B", display: "flex", justifyContent: "space-between", fontSize: 9, color: "#6B7C93" }}><span>درخواست صورتحساب — {settings.bankName}</span><span>تاریخ: {todayStr()}</span></div>
          </div>
        </div>
        );
      })()}
      {giftCardPrint && (
        <div className="print-view">
          <div style={{ fontFamily: "'Vazirmatn','Tahoma',sans-serif", direction: "rtl", background: "#fff", color: "#1E3A5F", padding: "10px 8px", width: "100%", maxWidth: "100%", margin: 0 }}>
            <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", marginBottom: 14, borderBottom: "3px solid #B8860B", paddingBottom: 12 }}>
              <div style={{ display: "flex", alignItems: "center", gap: 8 }}>{giftCardPrint.stg.logo ? <img src={giftCardPrint.stg.logo} alt="" style={{ width: 40, height: 40, borderRadius: 6, objectFit: "cover" }} /> : <div style={{ width: 40, height: 40, background: "#0F2347", borderRadius: 6, display: "flex", alignItems: "center", justifyContent: "center", color: "#F5E6C0", fontSize: 14, fontWeight: 800 }}>🏦</div>}<div><div style={{ fontWeight: 800, fontSize: 12 }}>{giftCardPrint.stg.bankName}</div><div style={{ fontSize: 9, color: "#6B7C93" }}>{giftCardPrint.stg.branchName} — کد: {giftCardPrint.stg.branchCode}</div></div></div>
              <div style={{ textAlign: "center" }}><div style={{ fontWeight: 800, fontSize: 15, color: "#0F2347" }}>فرم درخواست صدور کارت هدیه</div></div>
              <div style={{ fontSize: 10, color: "#6B7C93" }}>تاریخ: {todayStr()}</div>
            </div>
            <div style={{ border: "1px solid #B8860B", borderRadius: 6, marginBottom: 10, overflow: "hidden" }}>
              <div style={{ background: "#0F2347", color: "#F5E6C0", padding: "6px 12px", fontWeight: 800, fontSize: 10 }}>مشخصات درخواست‌کننده</div>
              <div style={{ padding: "8px 12px", display: "grid", gridTemplateColumns: "1fr 1fr 1fr", gap: "4px 12px", fontSize: 10, lineHeight: 2 }}>
                <div>نام و نام خانوادگی: <b>{giftCardPrint.applicant.name || "—"}</b></div><div>کد ملی: <b>{giftCardPrint.applicant.nationalId || "—"}</b></div><div>شماره حساب: <b>{giftCardPrint.applicant.accountNo || "—"}</b></div><div>غیر صاحب حساب: <b>{giftCardPrint.applicant.nonOwnerName || "—"}</b></div><div>سِمَت: <b>{giftCardPrint.applicant.relation || "—"}</b></div><div>تاریخ تولد: <b>{giftCardPrint.applicant.birthDate || "—"}</b></div><div>تلفن همراه: <b>{giftCardPrint.applicant.mobile || "—"}</b></div><div>تلفن ثابت: <b>{giftCardPrint.applicant.phone || "—"}</b></div><div style={{ gridColumn: "1 / -1" }}>نشانی: <b>{giftCardPrint.applicant.address || "—"}</b></div>
              </div>
            </div>
            <div style={{ border: "1px solid #1E3A5F", borderRadius: 6, marginBottom: 10, overflow: "hidden" }}>
              <div style={{ background: "#1E3A5F", color: "#fff", padding: "6px 12px", fontWeight: 800, fontSize: 10 }}>مشخصات تحویل‌گیرنده</div>
              <div style={{ padding: "8px 12px", display: "grid", gridTemplateColumns: "1fr 1fr 1fr", gap: "4px 12px", fontSize: 10, lineHeight: 2 }}>
                <div>نام و نام خانوادگی: <b>{giftCardPrint.receiver.name || "—"}</b></div><div>کد ملی: <b>{giftCardPrint.receiver.nationalId || "—"}</b></div><div>تاریخ تولد: <b>{giftCardPrint.receiver.birthDate || "—"}</b></div><div>تلفن همراه: <b>{giftCardPrint.receiver.mobile || "—"}</b></div><div>تلفن ثابت: <b>{giftCardPrint.receiver.phone || "—"}</b></div><div style={{ gridColumn: "1 / -1" }}>نشانی: <b>{giftCardPrint.receiver.address || "—"}</b></div>
              </div>
            </div>
            <div style={{ border: "1px solid #B8860B", borderRadius: 6, marginBottom: 10, overflow: "hidden" }}>
              <div style={{ background: "#B8860B", color: "#fff", padding: "6px 12px", fontWeight: 800, fontSize: 10 }}>مشخصات کارت هدیه</div>
              <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 10 }}>
                <thead><tr style={{ background: "#0F2347" }}><th style={{ padding: "6px 8px", color: "#F5E6C0", border: "1px solid #1E3A5F", width: 30 }}>ردیف</th><th style={{ padding: "6px 8px", color: "#F5E6C0", border: "1px solid #1E3A5F" }}>متن روی کارت</th><th style={{ padding: "6px 8px", color: "#F5E6C0", border: "1px solid #1E3A5F", width: 50 }}>تعداد</th><th style={{ padding: "6px 8px", color: "#F5E6C0", border: "1px solid #1E3A5F", width: 100 }}>مبلغ هر کارت</th><th style={{ padding: "6px 8px", color: "#F5E6C0", border: "1px solid #1E3A5F", width: 100 }}>جمع مبلغ</th></tr></thead>
                <tbody>
                  {giftCardPrint.rows.map((r: any, i: number) => { const total = toN(r.qty) * toN(r.unitPrice); return (<tr key={i} style={{ background: i % 2 === 0 ? "#fff" : "#F8FAFD" }}><td style={{ padding: "5px 8px", border: "1px solid #dde3ea", textAlign: "center" }}>{i + 1}</td><td style={{ padding: "5px 8px", border: "1px solid #dde3ea" }}>{r.text || "—"}</td><td style={{ padding: "5px 8px", border: "1px solid #dde3ea", textAlign: "center" }}>{r.qty || "—"}</td><td style={{ padding: "5px 8px", border: "1px solid #dde3ea", textAlign: "center" }}>{toN(r.unitPrice) > 0 ? fmtR(toN(r.unitPrice)) : "—"}</td><td style={{ padding: "5px 8px", border: "1px solid #dde3ea", textAlign: "center", fontWeight: 700 }}>{total > 0 ? fmtR(total) : "—"}</td></tr>); })}
                  <tr style={{ background: "#0F2347" }}><td colSpan={4} style={{ padding: "6px 12px", color: "#F5E6C0", fontWeight: 800, textAlign: "right", border: "1px solid #1E3A5F" }}>جمع کل</td><td style={{ padding: "6px 12px", color: "#F5E6C0", fontWeight: 800, textAlign: "center", border: "1px solid #1E3A5F" }}>{giftCardPrint.grandTotal > 0 ? fmtR(giftCardPrint.grandTotal) : "—"}</td></tr>
                </tbody>
              </table>
            </div>
            <div style={{ display: "flex", justifyContent: "space-between", gap: 30, marginTop: 20 }}>
              <div style={{ flex: 1, textAlign: "center" }}><div style={{ fontSize: 9, color: "#6B7C93", fontWeight: 700, marginBottom: 35 }}>امضای درخواست‌کننده</div><div style={{ borderTop: "1px solid #333", paddingTop: 5, fontSize: 9 }}>{giftCardPrint.applicant.name}</div></div>
              <div style={{ flex: 1, textAlign: "center" }}><div style={{ fontSize: 9, color: "#6B7C93", fontWeight: 700, marginBottom: 35 }}>امضای تحویل‌گیرنده</div><div style={{ borderTop: "1px solid #333", paddingTop: 5, fontSize: 9 }}>{giftCardPrint.receiver.name || "—"}</div></div>
              <div style={{ flex: 1, textAlign: "center" }}><div style={{ fontSize: 9, color: "#6B7C93", fontWeight: 700, marginBottom: 35 }}>مهر و امضای بانک</div><div style={{ borderTop: "1px solid #333", paddingTop: 5, fontSize: 9 }}>مهر و امضا</div></div>
            </div>
          </div>
        </div>
      )}
      {reqEbtalPrint && (
        <div className="print-view">
          <div style={{ fontFamily: "'Vazirmatn','Tahoma',sans-serif", direction: "rtl", background: "#fff", color: "#1E3A5F", padding: "10px 8px", width: "100%", maxWidth: "100%", margin: 0 }}>
            <style>{`@media print{@page{size:A5 portrait;margin:6mm 8mm;}}`}</style>
            {(() => {
              const stgP: Settings = load(SETTINGS_KEY, defaultSettings);
              const isFilled = reqEbtalPrint.type === "filled";
              const n = isFilled ? reqEbtalPrint.name || "" : "";
              const acc = isFilled ? reqEbtalPrint.accountNo || "" : "";
              const cnt = isFilled ? reqEbtalPrint.chequeCount || "" : "";
              const nums: string[] = isFilled ? reqEbtalPrint.chequeNums || Array(20).fill("") : Array(20).fill("");
              const half = isFilled ? 10 : 9;
              return (<>
                <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", marginBottom: 10, borderBottom: "2px solid #B8860B", paddingBottom: 8 }}>
                  <div style={{ display: "flex", alignItems: "center", gap: 6 }}>{stgP.logo ? <img src={stgP.logo} alt="" style={{ width: 28, height: 28, borderRadius: 4, objectFit: "cover" }} /> : <div style={{ width: 28, height: 28, background: "#0F2347", borderRadius: 4, display: "flex", alignItems: "center", justifyContent: "center", color: "#F5E6C0", fontSize: 12, fontWeight: 800 }}>🏦</div>}<div style={{ fontSize: 9, fontWeight: 700 }}>{stgP.bankName}<br /><span style={{ color: "#6B7C93", fontSize: 8 }}>{stgP.branchName}</span></div></div>
                  <div style={{ fontWeight: 800, fontSize: 13, color: "#0F2347" }}>فرم درخواست ابطال برگ چک</div>
                  <div style={{ fontSize: 13, color: "#1E3A5F", fontWeight: 800, background: "rgba(184,134,11,.12)", border: "1px solid rgba(184,134,11,.35)", borderRadius: 8, padding: "6px 12px", lineHeight: 1.4 }}>تاریخ: {todayStr()}</div>
                </div>
                <div style={{ fontSize: 11, lineHeight: 2.8, marginBottom: 10, textAlign: "justify" }}>
                  <div style={{ display: "flex", alignItems: "center", gap: 8, width: "100%" }}>
                    <span style={{ whiteSpace: "nowrap" }}>اینجانب</span>
                    <b style={{ borderBottom: "1px solid #B8860B", padding: "0 8px", minWidth: 220, flex: 1, display: "inline-block" }}>{n || "\u00A0"}</b>
                    <span style={{ whiteSpace: "nowrap" }}>دارنده حساب</span>
                    <b style={{ borderBottom: "1px solid #B8860B", padding: "0 8px", minWidth: 180, flex: 1, display: "inline-block", direction: "ltr", textAlign: "center" }}>{acc || "\u00A0"}</b>
                  </div>
                  <div style={{ marginTop: 8 }}>
                    تقاضای ابطال <b style={{ borderBottom: "1px solid #B8860B", padding: "0 8px", minWidth: 30, display: "inline-block" }}>{cnt || "\u00A0"}</b>
                    برگ چک به شرح جدول ذیل را دارم.
                  </div>
                </div>
                <div style={{ display: "flex", gap: 10, marginBottom: 12 }}>
                  {[0, 1].map(tableIdx => (
                    <table key={tableIdx} style={{ flex: 1, borderCollapse: "collapse", fontSize: 10 }}>
                      <thead><tr style={{ background: "#0F2347" }}><th style={{ padding: "4px 6px", color: "#F5E6C0", border: "1.5px solid #000", width: 30 }}>ردیف</th><th style={{ padding: "4px 6px", color: "#F5E6C0", border: "1.5px solid #000" }}>شماره چک</th></tr></thead>
                      <tbody>{Array.from({ length: half }, (_, i) => { const idx = tableIdx * half + i; return (<tr key={idx} style={{ background: i % 2 === 0 ? "#fff" : "#F8FAFD" }}><td style={{ padding: "14px 6px", border: "1.5px solid #000", textAlign: "center", color: "#6B7C93", fontSize: 9 }}>{idx + 1}</td><td style={{ padding: "14px 6px", border: "1.5px solid #000", textAlign: "center", direction: "ltr", fontWeight: nums[idx] ? 700 : 400, minHeight: 72 }}>{nums[idx] || "\u00A0"}</td></tr>); })}</tbody>
                    </table>
                  ))}
                </div>
                <div style={{ border: "1.5px solid #B8860B", borderRadius: 6, padding: "10px 14px", marginBottom: 14, fontSize: 10, lineHeight: 2.2, textAlign: "justify" }}>
                  اینجانب از مقررات مربوط به ثبت و دریافت چک‌های صیادی آگاه می‌باشم و اقرار می‌نمایم چنانچه ادعایی در رابطه با چک توسط ذینفعان به هر دلیل عنوان شود، بانک هیچ مسئولیتی نداشته و تمام مسئولیت متوجه اینجانب می‌باشد.
                </div>
                <div style={{ display: "flex", justifyContent: "space-between", gap: 30 }}>
                  <div style={{ flex: 1, textAlign: "center" }}><div style={{ fontSize: 9, color: "#6B7C93", fontWeight: 700, marginBottom: 30 }}>امضای درخواست‌کننده</div><div style={{ borderTop: "1px solid #333", paddingTop: 4, fontSize: 8 }}>{n || "نام و امضا"}</div></div>
                  <div style={{ flex: 1, textAlign: "center" }}><div style={{ fontSize: 9, color: "#6B7C93", fontWeight: 700, marginBottom: 30 }}>امضای مسئول ابطال چک</div><div style={{ borderTop: "1px solid #333", paddingTop: 4, fontSize: 8 }}>مهر و امضا</div></div>
                </div>
              </>);
            })()}
          </div>
        </div>
      )}
      {reqSaftePrint && (
        <div className="print-view">
          <div style={{ fontFamily: "'Vazirmatn','Tahoma',sans-serif", direction: "rtl", background: "#fff", color: "#1E3A5F", padding: "10px 8px", width: "100%", maxWidth: "100%", margin: 0 }}>
            <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", marginBottom: 16, borderBottom: "3px solid #B8860B", paddingBottom: 12 }}>
              <div style={{ display: "flex", alignItems: "center", gap: 8 }}>{reqSaftePrint.logo ? <img src={reqSaftePrint.logo} alt="" style={{ width: 36, height: 36, borderRadius: 6, objectFit: "cover" }} /> : <div style={{ width: 36, height: 36, background: "#0F2347", borderRadius: 6, display: "flex", alignItems: "center", justifyContent: "center", color: "#F5E6C0", fontSize: 14, fontWeight: 800 }}>🏦</div>}<div><div style={{ fontWeight: 800, fontSize: 12 }}>{reqSaftePrint.bankName}</div><div style={{ fontSize: 9, color: "#6B7C93" }}>{reqSaftePrint.branchName} — کد: {reqSaftePrint.branchCode}</div></div></div>
              <div style={{ fontSize: 10, color: "#6B7C93" }}>تاریخ: {todayStr()}</div>
            </div>

            <div style={{ textAlign: "center", marginBottom: 16 }}><div style={{ fontWeight: 800, fontSize: 16, color: "#0F2347" }}>نامه درخواست تأمین سفته از خزانه‌داری</div></div>

            <div style={{ border: "2px solid #B8860B", borderRadius: 8, padding: "18px 22px", marginBottom: 16, lineHeight: 2.4, fontSize: 12, color: "#1E3A5F", textAlign: "justify" }}>
              خزانه‌داری محترم<br />
              با سلام و احترام، خواهشمند است تعداد سفته قید شده در جدول ذیل را تأمین و به شعبه <b style={{ borderBottom: "1px solid #B8860B", padding: "0 4px" }}>{reqSaftePrint.branchName}</b> ارسال گردد.<br />
              با تشکر
            </div>

            <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 11, marginBottom: 20 }}>
              <thead><tr style={{ background: "#0F2347" }}><th style={{ padding: "8px 10px", color: "#F5E6C0", border: "1px solid #1E3A5F", textAlign: "center" }}>ردیف</th><th style={{ padding: "8px 10px", color: "#F5E6C0", border: "1px solid #1E3A5F" }}>مبلغ سفته</th><th style={{ padding: "8px 10px", color: "#F5E6C0", border: "1px solid #1E3A5F", textAlign: "center" }}>تعداد برگ درخواستی</th></tr></thead>
              <tbody>
                {reqSaftePrint.items.map((item: any, idx: number) => (
                  <tr key={idx} style={{ background: idx % 2 === 0 ? "#fff" : "#F8FAFD" }}>
                    <td style={{ padding: "6px 10px", border: "1px solid #dde3ea", textAlign: "center", color: "#6B7C93" }}>{idx + 1}</td>
                    <td style={{ padding: "6px 10px", border: "1px solid #dde3ea", fontWeight: 700 }}>{item.label}</td>
                    <td style={{ padding: "6px 10px", border: "1px solid #dde3ea", textAlign: "center", fontWeight: 700 }}>{fmtR(item.reqQty)} برگ</td>
                  </tr>
                ))}
              </tbody>
            </table>

            <div style={{ display: "flex", justifyContent: "space-between", gap: 40, marginTop: 30 }}>
              <div style={{ flex: 1, textAlign: "center" }}><div style={{ fontSize: 10, color: "#6B7C93", fontWeight: 700, marginBottom: 40 }}>امضای درخواست‌کننده</div><div style={{ borderTop: "1px solid #333", paddingTop: 6, fontSize: 10, fontWeight: 600 }}>مهر و امضا</div></div>
              <div style={{ flex: 1, textAlign: "center" }}><div style={{ fontSize: 10, color: "#6B7C93", fontWeight: 700, marginBottom: 40 }}>امضای رئیس شعبه</div><div style={{ borderTop: "1px solid #333", paddingTop: 6, fontSize: 10, fontWeight: 600 }}>مهر و امضا</div></div>
            </div>
            <div style={{ marginTop: 20, paddingTop: 8, borderTop: "1px solid #B8860B", display: "flex", justifyContent: "space-between", fontSize: 9, color: "#6B7C93" }}><span>{reqSaftePrint.bankName} — {reqSaftePrint.branchName}</span><span>تاریخ: {todayStr()}</span></div>
          </div>
        </div>
      )}
      {ersTablePrint && (
        <div className="print-view">
          <style>{`@media print{@page{size:A4 landscape;margin:4mm 5mm;}}`}</style>
          {ersTablePrint.mode === "print1" ? (
            <div style={{ fontFamily: "'Vazirmatn','Tahoma',sans-serif", direction: "rtl", background: "#fff", color: "#000", padding: 6, width: "100%", fontSize: 9 }}>
              <div style={{ display: "flex", border: "1px solid #000", marginBottom: 0 }}>
                <div style={{ flex: 1, background: "#d4edda", padding: "6px 10px", borderLeft: "1px solid #000" }}>
                  <div style={{ fontWeight: 700, fontSize: 10 }}>سهم الارث مرحوم {ersTablePrint.name} کد ملی {ersTablePrint.nationalId}</div>
                  <div style={{ color: "#c00", fontWeight: 800, fontSize: 13, marginTop: 4 }}>تعداد ورثه {ersTablePrint.heirs.length}</div>
                </div>
                <div style={{ flex: 2, background: "#d6eaf8", padding: "6px 10px" }}>
                  <div style={{ display: "flex", justifyContent: "space-between", fontSize: 9, marginBottom: 4 }}><span>تاریخ {todayStr()}</span><span>ثبت در سایما</span></div>
                  <div style={{ border: "1px solid #000", padding: "4px 8px", fontSize: 8, textAlign: "center" }}>لیست حساب‌های مورد بررسی متوفی {ersTablePrint.accList || "—"}</div>
                </div>
              </div>
              <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 8, textAlign: "center" }}>
                <thead>
                  <tr>
                    <th colSpan={9} style={{ background: "#1a3a6b", color: "#fff", padding: "4px", border: "1px solid #000" }}>اطلاعات ورثه و مبالغ</th>
                    <th colSpan={9} style={{ background: "#d4a017", color: "#000", padding: "4px", border: "1px solid #000" }}>کد قالب ورود ۱۲۰۱۵۶۰۰</th>
                    <th colSpan={9} style={{ background: "#a8d8c8", color: "#000", padding: "4px", border: "1px solid #000" }}>کد قالب کوانته ۱۲۰۱۳۲۰۰</th>
                  </tr>
                  <tr style={{ background: "#1a3a6b", color: "#fff" }}>
                    <th style={{ border: "1px solid #000", padding: 3 }}>ردیف</th><th style={{ border: "1px solid #000", padding: 3 }}>نام و نام خانوادگی</th><th style={{ border: "1px solid #000", padding: 3 }}>نسب و سبب</th><th style={{ border: "1px solid #000", padding: 3 }}>کد ملی</th><th style={{ border: "1px solid #000", padding: 3 }}>حساب سیبا</th><th style={{ border: "1px solid #000", padding: 3 }}>مبلغ قبل از مالیات</th><th style={{ border: "1px solid #000", padding: 3 }}>نرخ مالیات</th><th style={{ border: "1px solid #000", padding: 3 }}>مالیات</th><th style={{ border: "1px solid #000", padding: 3 }}>مبلغ</th>
                    {Array(18).fill(0).map((_,i)=><th key={i} style={{ border: "1px solid #000", padding: 3, background: i<9?"#f5e6b8":"#b2dfdb" }}></th>)}
                  </tr>
                </thead>
                <tbody>
                  {ersTablePrint.rows20.map((heir: any, i: number) => (
                    <tr key={i}>
                      <td style={{ border: "1px solid #000", padding: 2, background: "#eef4fb" }}>{i+1}</td>
                      <td style={{ border: "1px solid #000", padding: 2, background: "#eef4fb", textAlign: "right" }}>{heir?.name || ""}</td>
                      <td style={{ border: "1px solid #000", padding: 2, background: "#eef4fb" }}>{heir?.relation || ""}</td>
                      <td style={{ border: "1px solid #000", padding: 2, background: "#eef4fb", direction: "ltr" }}>{heir?.nationalId || ""}</td>
                      <td style={{ border: "1px solid #000", padding: 2, background: "#eef4fb", direction: "ltr" }}>{heir?.accountNo || ""}</td>
                      <td style={{ border: "1px solid #000", padding: 2, background: "#eef4fb" }}>{heir?.amt ? fmtR(heir.amt) : ""}</td>
                      <td style={{ border: "1px solid #000", padding: 2, background: "#eef4fb" }}></td>
                      <td style={{ border: "1px solid #000", padding: 2, background: "#eef4fb" }}></td>
                      <td style={{ border: "1px solid #000", padding: 2, background: "#eef4fb", fontWeight: 700 }}>{heir?.amt ? fmtR(heir.amt) : ""}</td>
                      {Array(18).fill(0).map((_,ci)=><td key={ci} style={{ border: "1px solid #000", padding: 2, background: ci<9?"#fef9e7":"#e8f8f5" }}></td>)}
                    </tr>
                  ))}
                </tbody>
              </table>
              <div style={{ display: "flex", border: "1px solid #000", borderTop: "none", background: "#d6eaf8", padding: "6px 10px", alignItems: "center" }}>
                <div style={{ flex: 1, display: "flex", gap: 12 }}><div style={{ border: "1px solid #000", padding: "3px 8px" }}>سهم الارث</div><div style={{ border: "1px solid #000", padding: "3px 8px" }}>مالیات</div></div>
                <div style={{ flex: 1, textAlign: "center", fontWeight: 800, fontSize: 10 }}>{ersTablePrint.stg.bankName} - {ersTablePrint.stg.branchName}</div>
                <div style={{ flex: 1, display: "flex", justifyContent: "flex-end", gap: 8, alignItems: "center" }}><span style={{ fontWeight: 700 }}>جمع کل</span><div style={{ border: "1px solid #000", padding: "3px 12px", fontWeight: 800, minWidth: 80, textAlign: "center" }}>{ersTablePrint.totalDist > 0 ? fmtR(ersTablePrint.totalDist) : ""}</div></div>
              </div>
            </div>
          ) : (
            <div style={{ fontFamily: "'Vazirmatn','Tahoma',sans-serif", direction: "rtl", background: "#fff", color: "#1E3A5F", padding: "10px 8px", width: "100%", maxWidth: "100%", margin: 0 }}>
              {/* هدر شبیه فرم‌های چاپی برنامه */}
              <div style={{ background: "#0F2347", borderRadius: 8, padding: "14px 20px", display: "flex", alignItems: "center", justifyContent: "space-between", marginBottom: 16, borderRight: "5px solid #B8860B" }}>
                <div style={{ display: "flex", alignItems: "center", gap: 10 }}>
                  {ersTablePrint.stg.logo ? <img src={ersTablePrint.stg.logo} alt="" style={{ width: 36, height: 36, borderRadius: 8, objectFit: "cover" }} /> : <div style={{ width: 36, height: 36, background: "linear-gradient(135deg,#B8860B,#8B6508)", borderRadius: 8, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 18 }}>🏦</div>}
                  <div><div style={{ color: "#F5E6C0", fontSize: 14, fontWeight: 800 }}>گزارش سهم‌الارث</div><div style={{ color: "#6B7C93", fontSize: 9 }}>{ersTablePrint.stg.bankName} — {ersTablePrint.stg.branchName} (کد: {ersTablePrint.stg.branchCode})</div></div>
                </div>
                <div style={{ color: "#F5E6C0", fontSize: 10, fontWeight: 600 }}>تاریخ: {todayStr()}</div>
              </div>

              {/* سه باکس بالایی */}
              <div style={{ display: "grid", gridTemplateColumns: "2fr 1fr 1fr", gap: 8, marginBottom: 16, fontSize: 11 }}>
                <div style={{ border: "2px solid #B8860B", borderRadius: 8, background: "#FFFDF5", padding: "10px 12px" }}>نام و نام خانوادگی متوفی: <b>{ersTablePrint.name}</b><span style={{ margin: "0 10px", color: "#999" }}>|</span>کد ملی: <b>{ersTablePrint.nationalId}</b></div>
                <div style={{ border: "2px solid #B8860B", borderRadius: 8, background: "#FFFDF5", padding: "10px 12px", textAlign: "center" }}>تعداد وراث: <b>{ersTablePrint.heirs.length}</b></div>
                <div style={{ border: "2px solid #B8860B", borderRadius: 8, background: "#FFFDF5", padding: "10px 12px", textAlign: "center" }}>مانده کلی سهم ارث: <b>{fmtR(ersTablePrint.totalAmount)} ریال</b></div>
              </div>

              {/* دو جدول کنار هم: حساب‌های بسته شده + مالیات */}
              <div style={{ display: "grid", gridTemplateColumns: "1.5fr 1fr", gap: 12, marginBottom: 16 }}>
                <div style={{ background: "rgba(10,22,40,.04)", border: "1px solid #C5D5E8", borderRadius: 8, overflow: "hidden" }}>
                  <div style={{ background: "#1E3A5F", color: "#fff", padding: "8px 12px", fontWeight: 800, fontSize: 12 }}>اطلاعات حساب‌های بسته شده</div>
                  <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 10 }}>
                    <thead><tr style={{ background: "#0F2347" }}><th style={{ border: "1px solid #1E3A5F", padding: 6, color: "#F5E6C0" }}>ردیف</th><th style={{ border: "1px solid #1E3A5F", padding: 6, color: "#F5E6C0" }}>شماره حساب</th><th style={{ border: "1px solid #1E3A5F", padding: 6, color: "#F5E6C0" }}>مانده بعد از بستن</th></tr></thead>
                    <tbody>
                      {(ersTablePrint.accounts || []).map((acc: any, idx: number) => (
                        <tr key={idx} style={{ background: idx % 2 === 0 ? "#fff" : "#F8FAFD" }}>
                          <td style={{ border: "1px solid #dde3ea", padding: 5, textAlign: "center" }}>{idx + 1}</td>
                          <td style={{ border: "1px solid #dde3ea", padding: 5, direction: "ltr" }}>{acc.accountNo || "—"}</td>
                          <td style={{ border: "1px solid #dde3ea", padding: 5, fontWeight: 700 }}>{acc.balanceAfter ? fmtR(toN(acc.balanceAfter)) : "—"}</td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
                <div style={{ background: "rgba(10,22,40,.04)", border: "1px solid #C5D5E8", borderRadius: 8, overflow: "hidden" }}>
                  <div style={{ background: "#0F2347", color: "#fff", padding: "8px 12px", fontWeight: 800, fontSize: 12 }}>مالیات</div>
                  <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 10, marginBottom: 8 }}>
                    <tbody>
                      <tr><td style={{ border: "1px solid #dde3ea", padding: 6, fontWeight: 700 }}>طبقه وراث</td><td style={{ border: "1px solid #dde3ea", padding: 6 }}>{ersTablePrint.taxRate === 3 ? "طبقه اول" : ersTablePrint.taxRate === 6 ? "طبقه دوم" : ersTablePrint.taxRate === 12 ? "طبقه سوم" : "فاقد طبقه"}</td></tr>
                      <tr><td style={{ border: "1px solid #dde3ea", padding: 6, fontWeight: 700 }}>نرخ مالیات</td><td style={{ border: "1px solid #dde3ea", padding: 6 }}>{ersTablePrint.taxRate}%</td></tr>
                      <tr><td style={{ border: "1px solid #dde3ea", padding: 6, fontWeight: 700 }}>مبلغ مالیات</td><td style={{ border: "1px solid #dde3ea", padding: 6 }}>{fmtR(ersTablePrint.taxAmount)} ریال</td></tr>
                    </tbody>
                  </table>
                  <div style={{ padding: "8px 12px", fontSize: 10, lineHeight: 1.8, borderTop: "1px solid #dde3ea" }}>مالیات توسط قبض شماره <b>{ersTablePrint.taxReceiptNo || "—"}</b> پرداخت شده است.</div>
                </div>
              </div>

              {/* اطلاعات کلی ورثه */}
              <div style={{ background: "rgba(10,22,40,.04)", border: "1px solid #C5D5E8", borderRadius: 8, overflow: "hidden", marginBottom: 16 }}>
                <div style={{ background: "#0F2347", color: "#fff", padding: "8px 12px", fontWeight: 800, fontSize: 12 }}>اطلاعات کلی ورثه</div>
                <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 10 }}>
                  <thead><tr style={{ background: "#0F2347" }}><th style={{ border: "1px solid #1E3A5F", padding: 6, color: "#F5E6C0" }}>ردیف</th><th style={{ border: "1px solid #1E3A5F", padding: 6, color: "#F5E6C0" }}>نام وارث</th><th style={{ border: "1px solid #1E3A5F", padding: 6, color: "#F5E6C0" }}>کد ملی</th><th style={{ border: "1px solid #1E3A5F", padding: 6, color: "#F5E6C0" }}>طبقه</th><th style={{ border: "1px solid #1E3A5F", padding: 6, color: "#F5E6C0" }}>نسبت</th><th style={{ border: "1px solid #1E3A5F", padding: 6, color: "#F5E6C0" }}>حساب واریز</th><th style={{ border: "1px solid #1E3A5F", padding: 6, color: "#F5E6C0" }}>نسبت سهم</th><th style={{ border: "1px solid #1E3A5F", padding: 6, color: "#F5E6C0" }}>مبلغ سهم</th></tr></thead>
                  <tbody>
                    {ersTablePrint.heirs.map((heir: any, idx: number) => (
                      <tr key={idx} style={{ background: idx % 2 === 0 ? "#fff" : "#F8FAFD" }}>
                        <td style={{ border: "1px solid #dde3ea", padding: 5, textAlign: "center" }}>{idx + 1}</td>
                        <td style={{ border: "1px solid #dde3ea", padding: 5 }}>{heir.name}</td>
                        <td style={{ border: "1px solid #dde3ea", padding: 5, direction: "ltr" }}>{heir.nationalId}</td>
                        <td style={{ border: "1px solid #dde3ea", padding: 5 }}>{heir.degree}</td>
                        <td style={{ border: "1px solid #dde3ea", padding: 5 }}>{heir.relation}</td>
                        <td style={{ border: "1px solid #dde3ea", padding: 5, direction: "ltr" }}>{heir.accountNo}</td>
                        <td style={{ border: "1px solid #dde3ea", padding: 5 }}>{heir.shareLabel}{heir.shareAmount > 0 ? ` (${heir.sharePercent.toFixed(2)}%)` : ""}</td>
                        <td style={{ border: "1px solid #dde3ea", padding: 5, fontWeight: 700 }}>{heir.shareAmount ? fmtR(heir.shareAmount) : "—"}</td>
                      </tr>
                    ))}
                    <tr style={{ background: "#F3F4F6", fontWeight: 800 }}><td colSpan={7} style={{ border: "1px solid #dde3ea", padding: 6, textAlign: "right" }}>جمع کل سهم‌های توزیع‌شده</td><td style={{ border: "1px solid #dde3ea", padding: 6 }}>{fmtR(ersTablePrint.totalDist)}</td></tr>
                  </tbody>
                </table>
              </div>

              {/* اسناد حسابداری */}
              <div style={{ background: "rgba(10,22,40,.04)", border: "1px solid #C5D5E8", borderRadius: 8, overflow: "hidden", marginBottom: 16 }}>
                <div style={{ background: "#0F2347", color: "#fff", padding: "8px 12px", fontWeight: 800, fontSize: 12, display: "flex", justifyContent: "space-between", alignItems: "center" }}>
                  <span>اسناد حسابداری</span>
                  <span>مبلغ کل سهم ارث: {fmtR(ersTablePrint.totalAmount)} ریال</span>
                </div>
                <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 8.5 }}>
                  <thead>
                    <tr style={{ background: "#0F2347" }}>
                      <th style={{ border: "1px solid #1E3A5F", padding: 6, color: "#F5E6C0" }}>قالب حسابداری 12012900</th>
                      <th style={{ border: "1px solid #1E3A5F", padding: 6, color: "#F5E6C0" }}>قالب حسابداری 12013100</th>
                      <th style={{ border: "1px solid #1E3A5F", padding: 6, color: "#F5E6C0" }}>قالب حسابداری 12015600</th>
                      <th style={{ border: "1px solid #1E3A5F", padding: 6, color: "#F5E6C0" }}>قالب حسابداری 12013200</th>
                    </tr>
                  </thead>
                  <tbody>
                    <tr>
                      {[
                        { debitCode: '12150106', debitName: 'واسط سیبا و سایما', creditCode: '23400301', creditName: 'مانده های مطالبه نشده' },
                        { debitCode: '23400301', debitName: 'مانده های مطالبه نشده', creditCode: '12150106', creditName: 'واسط سیبا و سایما' },
                        { debitCode: '12150106', debitName: 'واسط بین سیبا و سایما', creditCode: '26401401', creditName: 'بس موقت سهم ارث' },
                        { debitCode: '26401401', debitName: 'بس موقت سهم ارث', creditCode: '12150106', creditName: 'واسط بین سیبا و سایما' },
                      ].map((item, idx) => (
                        <td key={idx} style={{ border: '1px solid #000', padding: 0, verticalAlign: 'top' }}>
                          <div style={{ display: 'flex', alignItems: 'stretch', borderBottom: '1px solid #000' }}>
                            <div style={{ background: '#dbeafe', color: '#1E3A5F', fontWeight: 800, minWidth: 56, display: 'flex', alignItems: 'center', justifyContent: 'center', padding: '6px 4px', borderLeft: '1px solid #000' }}>بدهکار</div>
                            <div style={{ flex: 1, background: '#fff', padding: '6px 8px', textAlign: 'right' }}>
                              <div style={{ fontWeight: 800, direction: 'ltr' }}>{item.debitCode}</div>
                              <div>{item.debitName}</div>
                            </div>
                          </div>
                          <div style={{ background: '#fff', padding: '6px 8px', textAlign: 'center', borderBottom: '1px solid #000' }}>مبلغ: <b>{fmtR(ersTablePrint.totalAmount)}</b></div>
                          <div style={{ display: 'flex', alignItems: 'stretch', borderBottom: '1px solid #000' }}>
                            <div style={{ background: '#fce7f3', color: '#7f1d1d', fontWeight: 800, minWidth: 56, display: 'flex', alignItems: 'center', justifyContent: 'center', padding: '6px 4px', borderLeft: '1px solid #000' }}>بستانکار</div>
                            <div style={{ flex: 1, background: '#fff', padding: '6px 8px', textAlign: 'right' }}>
                              <div style={{ fontWeight: 800, direction: 'ltr' }}>{item.creditCode}</div>
                              <div>{item.creditName}</div>
                            </div>
                          </div>
                          <div style={{ background: '#fff', padding: '6px 8px', textAlign: 'center' }}>مبلغ: <b>{fmtR(ersTablePrint.totalAmount)}</b></div>
                        </td>
                      ))}
                    </tr>
                  </tbody>
                </table>
              </div>

              <div style={{ marginTop: 12, borderTop: "1px solid #B8860B", paddingTop: 6, display: "flex", justifyContent: "space-between", fontSize: 9, color: "#6B7C93" }}><span>{ersTablePrint.stg.bankName} - {ersTablePrint.stg.branchName}</span><span>جمع کل ارثیه: {fmtR(ersTablePrint.totalAmount)} ریال</span></div>
            </div>
          )}
        </div>
      )}
      {page === "situation" && <div className="print-view"><SituationPrintView fundData={fundData} fundDaily={fundDaily} settings={settings} /></div>}
      {vagozariPrintNode && <div className="print-view">{vagozariPrintNode}</div>}

      {/* Sidebar */}
      {menuOpen && <div className="sidebar-overlay" onClick={() => setMenuOpen(false)} />}
      <div className={`sidebar ${menuOpen ? "open" : ""}`}>
        <div className="sidebar-header">
          <div style={{ display: "flex", alignItems: "center", gap: 10 }}>
            {settings.logo ? <img src={settings.logo} alt="لوگو" style={{ width: 36, height: 36, borderRadius: 8, objectFit: "cover" }} /> : <div style={{ width: 36, height: 36, background: "linear-gradient(135deg,#c9a84c,#a07830)", borderRadius: 8, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 18 }}>🏦</div>}
            <div><div style={{ color: "#f0d98a", fontWeight: 800, fontSize: 14 }}>منوی سامانه</div><div style={{ color: "#5a7a9a", fontSize: 10 }}>{settings.branchName}</div></div>
          </div>
          <button className="sidebar-close" onClick={() => setMenuOpen(false)}>✕</button>
        </div>
        <div className="sidebar-items">
          {menuItems.map(item => (
            <button key={item.id} className={`sidebar-item ${page === item.id ? "active" : ""}`} onClick={() => goTo(item.id)}>
              <span className="si-icon">{item.icon}</span>{item.title}
            </button>
          ))}
        </div>
        <div className="sidebar-footer"><div style={{ color: "#5a7a9a", fontSize: 10 }}>سامانه خدمات بانکی v1.0</div></div>
      </div>

      <div className="no-print">
        {/* Header */}
        <div style={{ background: "linear-gradient(90deg,rgba(201,168,76,.12),rgba(201,168,76,.05))", borderBottom: "1px solid rgba(201,168,76,.25)", padding: "12px 24px", display: "flex", alignItems: "center", justifyContent: "space-between", position: "sticky", top: 0, zIndex: 50, backdropFilter: "blur(10px)" }}>
          <div style={{ display: "flex", alignItems: "center", gap: 12 }}>
            <button className="hamburger" onClick={() => setMenuOpen(true)} title="منو"><span /><span /><span /></button>
            {settings.logo ? <img src={settings.logo} alt="لوگو" style={{ width: 46, height: 46, borderRadius: 10, objectFit: "cover" }} /> : <div style={{ width: 46, height: 46, background: "linear-gradient(135deg,#c9a84c,#a07830)", borderRadius: 10, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 24 }}>🏦</div>}
            <div><div style={{ color: "#f0d98a", fontWeight: 800, fontSize: 17 }}>{settings.bankName || "سامانه خدمات بانکی"}</div><div style={{ color: "#6a8aaa", fontSize: 11 }}>{settings.branchName} {settings.branchCode && `(کد: ${settings.branchCode})`}</div></div>
          </div>
          {page === "home" && <div style={{ color: "#e8d5a3", fontSize: 15, fontWeight: 700, background: "rgba(201,168,76,.08)", border: "1px solid rgba(201,168,76,.15)", borderRadius: 10, padding: "8px 20px", letterSpacing: 0.5 }}>به سامانه خدمات بانکی خوش آمدید</div>}
          <div style={{ display: "flex", alignItems: "center", gap: 12 }}>
            {page !== "home" && <button className="btn-back" onClick={() => setPage("home")}>← بازگشت</button>}
            <div onClick={() => setShowCalendar(!showCalendar)} style={{ color: "#9bb5d4", fontSize: 13, fontWeight: 600, background: "rgba(255,255,255,.05)", padding: "6px 14px", borderRadius: 8, cursor: "pointer", transition: "all .2s", border: showCalendar ? "1px solid rgba(201,168,76,.4)" : "1px solid transparent" }}>📅 {todayStr()}</div>
            <button onClick={() => setPage("settings")} style={{ width: 40, height: 40, background: page === "settings" ? "linear-gradient(135deg,#c9a84c,#a07830)" : "rgba(255,255,255,.06)", border: "1px solid rgba(201,168,76,.25)", borderRadius: 10, cursor: "pointer", display: "flex", alignItems: "center", justifyContent: "center", fontSize: 20, transition: "all .2s" }} title="تنظیمات">⚙️</button>
          </div>
        </div>

        <div style={{ padding: "32px 32px 60px" }}>
          {page === "home" && <HomePage settings={settings} showCalendar={showCalendar} setShowCalendar={setShowCalendar} menuItems={menuItems} goTo={goTo} favorites={favorites} toggleFavorite={toggleFavorite} />}
          {page === "fund" && <FundPage fundData={fundData} setFundData={setFundData} fundDaily={fundDaily} setFundDaily={setFundDaily} />}
          {page === "khazane" && <MenuDashboard title="مدیریت خزانه شعبه" icon="🏦" sub="مدیریت خزانه و وجوه نقد شعبه" setPage={setPage} favorites={favorites} toggleFavorite={toggleFavorite} items={[
            { id: "fund", icon: "💰", title: "مدیریت صندوق", sub: "شمارش و تراز وجوه نقد" },
            { id: "cheque" as Page, icon: "📄", title: "مدیریت چک", sub: "ورود و تحویل دسته چک" },
            { id: "safte" as Page, icon: "📜", title: "مدیریت سفته", sub: "ورود و فروش سفته" },
            { id: "bonds" as Page, icon: "📊", title: "مدیریت اوراق", sub: "اوراق بهادار و مشارکتی" },
            { id: "cards" as Page, icon: "💳", title: "مدیریت کارت‌ها", sub: "کارت‌های بانکی مشتریان" },
            { id: "situation" as Page, icon: "🖨️", title: "چاپ سیتواسیون شعبه", sub: "گزارش کامل نقدی و غیرنقدی" },
          ]} />}
          {page === "forms" && <FormsPage onGiftCardPrint={(data) => { setGiftCardPrint(data); }} onSetEftehahPrint={setVagozariPrintNode} />}
          {page === "requests" && <RequestsPage setPage={setPage} favorites={favorites} toggleFavorite={toggleFavorite} />}
          {page === "sanad" && <SanadPage setPage={setPage} />}
          {page === ("sanadBanki" as Page) && <ComingSoon title="صدور اسناد بانکی" />}
          {page === ("sanadHesabdari" as Page) && <SanadHesabdariPage onPrint={(data) => { setSanadPrintData(data); }} />}
          {page === "circulars" && <ComingSoon title="بخشنامه‌ها" />}
          {page === "accounting" && <AccountingPage onPrintSanad={(data) => { setSanadPrintData(data); }} />}
          {page === ("rafeso" as Page) && <RafeSoPage onPrintBargashti={(data) => { setChequeBargashtiPrint(data); }} />}
          {page === ("soratHesab" as Page) && <SoratHesabPage onPrint={(data) => { setSoratHesabPrint(data); }} />}
          {page === ("reqSafte" as Page) && <ReqSaftePage setPage={setPage} onPrint={(data) => { setReqSaftePrint(data); }} />}
          {page === ("reqEbtal" as Page) && <ReqEbtalPage onPrint={(data) => { setReqEbtalPrint(data); }} />}
          {page === ("vagozariCheque" as Page) && <VagozariChequePage onSetPrint={setVagozariPrintNode} />}
          {page === ("sahmeErs" as Page) && <SahmeErsPage onPrintSanad={(data) => { setSanadPrintData(data); }} onPrintErs={(data) => { setErsTablePrint(data); }} />}
          {page === "settings" && <SettingsPage settings={settings} onSave={handleSaveSettings} />}
          {page === ("calc" as Page) && <CalcPage />}
          {page === "chakavak" && <ChakavakPage />}
          {page === "customers" && <CustomersPage />}
          {page === ("branchInfo" as Page) && <BranchInfoPage />}
          {page === "cheque" && <ChequePage onSetPrint={setChequePrint} />}
          {page === "safte" && <SaftePage onSetPrint={setSaftePrint} />}
          {page === "bonds" && <BondsPage />}
          {page === "cards" && <CardsPage />}
          {page === "situation" && <SituationPage fundData={fundData} fundDaily={fundDaily} settings={settings} />}
        </div>
      </div>
    </div>
  );
}

// Suppress unused
void CHEQUE_SIZES;
