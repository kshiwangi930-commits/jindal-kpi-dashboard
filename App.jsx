import React, { useState, useEffect, useMemo, useCallback, useContext, createContext, useRef } from "react";
import * as XLSX from "xlsx";
import {
  LineChart, Line, ResponsiveContainer, XAxis, YAxis, Tooltip, ReferenceLine, CartesianGrid,
  BarChart, Bar, Cell, PieChart, Pie, Legend, AreaChart, Area,
} from "recharts";
import {
  LayoutDashboard, Factory, Flame, Truck, FlaskConical, Layers, Wrench, Hammer,
  AlertTriangle, ShieldCheck, Minus, Search, Plus, Save,
  ChevronRight, ChevronDown, ChevronUp, X, Users, ClipboardList, ArrowUpRight, ArrowDownRight,
  CheckCircle2, Download, RefreshCw, Menu, Loader2, CalendarPlus, Trash2, Info,
  Sun, Moon, Printer, FileText, Bell, Target, Activity, Award, Eye,
  SortAsc, SortDesc, Check, AlertCircle, MessageSquare, Upload, Database, RotateCcw,
} from "lucide-react";

/* ============================================================================
   THEME (light / dark) — via Context so deep components avoid prop drilling
   ============================================================================ */
const ThemeContext = createContext(false);
function useDark() { return useContext(ThemeContext); }
function chartTheme(dark) {
  return {
    grid: dark ? "#1e293b" : "#f1f5f9",
    axis: dark ? "#64748b" : "#94a3b8",
    tooltip: { fontSize: 12, borderRadius: 8, backgroundColor: dark ? "#1e293b" : "#ffffff", border: dark ? "1px solid #334155" : "1px solid #e2e8f0", color: dark ? "#e2e8f0" : "#0f172a" },
  };
}

export function useToast() {
  return useCallback((message, type = "info") => {
    const event = new CustomEvent("show-toast", { detail: { message, type } });
    window.dispatchEvent(event);
  }, []);
}

const GLOBAL_STYLE = `
@import url('https://fonts.googleapis.com/css2?family=Barlow+Condensed:wght@600;700&family=Inter:wght@400;500;600;700&display=swap');

/* ---------- Dark mode: scoped overrides on top of the existing light-theme classes ---------- */
.dark-mode .bg-white { background-color: #111827 !important; }
.dark-mode .bg-slate-50 { background-color: #0f172a !important; }
.dark-mode .bg-slate-100 { background-color: #1e293b !important; }
.dark-mode .bg-slate-100\\/70 { background-color: rgba(30,41,59,0.7) !important; }
.dark-mode .bg-slate-200 { background-color: #334155 !important; }
.dark-mode .bg-slate-300 { background-color: #475569 !important; }
.dark-mode .bg-slate-400 { background-color: #64748b !important; }
.dark-mode .bg-slate-50\\/50 { background-color: rgba(15,23,42,0.5) !important; }
.dark-mode .bg-slate-50\\/60 { background-color: rgba(15,23,42,0.6) !important; }
.dark-mode .bg-orange-50\\/40 { background-color: rgba(234,88,12,0.12) !important; }

.dark-mode .border-slate-50,
.dark-mode .border-slate-100,
.dark-mode .border-slate-200 { border-color: #1e293b !important; }
.dark-mode .border-slate-300 { border-color: #334155 !important; }
.dark-mode .divide-slate-100 > * + * { border-color: #1e293b !important; }

.dark-mode .text-slate-300 { color: #64748b !important; }
.dark-mode .text-slate-400 { color: #64748b !important; }
.dark-mode .text-slate-500 { color: #94a3b8 !important; }
.dark-mode .text-slate-600 { color: #cbd5e1 !important; }
.dark-mode .text-slate-700 { color: #e2e8f0 !important; }
.dark-mode .text-slate-800 { color: #f1f5f9 !important; }
.dark-mode .text-slate-900 { color: #f8fafc !important; }

.dark-mode .hover\\:bg-slate-50:hover { background-color: #1e293b !important; }
.dark-mode .hover\\:bg-slate-50\\/60:hover { background-color: rgba(30,41,59,0.6) !important; }
.dark-mode .hover\\:border-slate-300:hover { border-color: #475569 !important; }
.dark-mode .hover\\:text-slate-600:hover,
.dark-mode .hover\\:text-slate-700:hover { color: #f1f5f9 !important; }

/* soft accent / status backgrounds (icon badges, banners) -> translucent on dark */
.dark-mode .bg-orange-50, .dark-mode .bg-sky-50, .dark-mode .bg-indigo-50, .dark-mode .bg-amber-50,
.dark-mode .bg-red-50, .dark-mode .bg-rose-50, .dark-mode .bg-teal-50, .dark-mode .bg-emerald-50,
.dark-mode .bg-violet-50, .dark-mode .bg-fuchsia-50 { background-color: rgba(255,255,255,0.06) !important; }

.dark-mode .border-orange-200, .dark-mode .border-sky-200, .dark-mode .border-indigo-200,
.dark-mode .border-amber-200, .dark-mode .border-red-200, .dark-mode .border-rose-200,
.dark-mode .border-teal-200, .dark-mode .border-emerald-200, .dark-mode .border-violet-200,
.dark-mode .border-fuchsia-200 { border-color: rgba(255,255,255,0.14) !important; }

.dark-mode .text-amber-600 { color: #fbbf24 !important; }
.dark-mode .text-amber-700, .dark-mode .text-amber-700\\/80 { color: #fcd34d !important; }
.dark-mode .text-amber-800 { color: #fde68a !important; }
.dark-mode .text-red-600 { color: #f87171 !important; }
.dark-mode .text-red-700, .dark-mode .text-red-800 { color: #fca5a5 !important; }
.dark-mode .text-emerald-600 { color: #34d399 !important; }
.dark-mode .text-emerald-700, .dark-mode .text-emerald-800 { color: #6ee7b7 !important; }
.dark-mode .text-sky-600 { color: #38bdf8 !important; }
.dark-mode .text-indigo-600 { color: #818cf8 !important; }
.dark-mode .text-rose-600 { color: #fb7185 !important; }
.dark-mode .text-teal-600 { color: #2dd4bf !important; }
.dark-mode .text-violet-600 { color: #a78bfa !important; }
.dark-mode .text-fuchsia-600 { color: #e879f9 !important; }
.dark-mode .text-orange-600 { color: #fb923c !important; }

.dark-mode input, .dark-mode select {
  background-color: #0f172a !important;
  border-color: #334155 !important;
  color: #e2e8f0 !important;
}
.dark-mode input::placeholder { color: #64748b !important; }

/* ---------- Print: clean executive-report layout ---------- */
@media print {
  .no-print { display: none !important; }
  .print-only { display: block !important; }
  .scroll-area { max-height: none !important; overflow: visible !important; }
  .print-area { padding: 0 !important; overflow: visible !important; }
}
@media screen {
  .print-only { display: none; }
}
`;


/* ============================================================================
   BRANDING
   ============================================================================ */
const APP_NAME = "Jindal OneView";
const APP_TAGLINE = "Unified KPI Intelligence Platform";
const LOGO_DATA_URI = "data:image/png;base64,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UASj73R54TBRCff7GFtClXYxDuNlqC8D0INtd0C6q+XfZZrHL7T3wf41gJ91eXzeJyZmwES7od48g2zt8lQEr+JRZGYxgBcB+M+WC+ni6z+PsV2COs38gB3fAenFGNvEvvi7b6O7VpQ6yfFPbnlNxQ5IP0D3XbHaTbYD0lZ019GLiBkw0W6kCHp/AOBWAHcA+Gz+5+PjZI4LAFQAfCAPeL7lOE8C+ATGSqmdaM/8HsX0dkAqSrhpy4XC/cgmhHW6i5Agm+Htxskq2ztg/RzZto1ldD5Tu1if3P53z8dYf+jW7L3URfZejHnCjzQxABPtPhRjGyqcnj8251nYA3lgLSPr1HQSgINagmaRcQqAS/Kg1EnbRNeWAbdmfg1033rx1HEC2393GHiL97AVWeOL37YEQoesd/PL2s5bRyK7x9xJabhYtvRVABe3XBC0ts+cj23XK68AsLzD46fIbgtcmVcg2LaSiGiWK07uByLr95wCGMFYl6eJHknLo/i71S2ZcKfPuz+yRh4+D7oOQH+XF+jFsb6TH6fYNnE6GzHc33IxUWTXQHafusiMHaa/ycOH2t5b8ee78uM2d+C1K8ZmgXPZEnVUOiKiXRuAJQ+ED+cn7nKeTRWZVTMPjo08MBdZWvG4L8+YB7rIvIrf/ePyzE8wViruZt1u6yb2x2HsnrVgejOTv5sfz7a9zpPz4xatOKc76/lb42TeAPDq/LjRDrz234Bds6gLLEET7VrFifqHyEqspwF4HbL7wUflwXG839OnkM0A/hyAL+SBeTo7IB0N4AmMddaKMTYBq5sdkI7MM+mnpnlhn2Jsp6LxHJW/znQa562ivJ3kFyvFuLcuOdo/P76fxusvjvE/yHZy6vR+N/Hqm4hmye9ie8BbiKyl5EJkE68EWZn6MWTdn37b8rXTvedYxtiEqWI50cg0jhO2ZO07cl4ZmSB49WDHK3YTvTdBNgN9uoqxi8EJWEREu20Qtl1keCb/el5IEzEDJqIZ/v00bb+r2pLN6U46D+gMHWe62eTOPFftquMTERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERERHRLPP/A+sO2WJ7hWLfAAAAAElFTkSuQmCC";

/* ============================================================================
   SEED DATA — extracted & cleaned from Workstation_KPI_Trackers.xlsx
   ============================================================================ */
const SEED_DATA = [{"id":"kpi-1","department":"PlateMill","workstation":"CTL","leader":"D Kamlambe","inceptionDate":"1.10.2025","kpiName":"CTL 1 Machine Availability >90%","uom":"%","goodnessIndicator":80.0,"baseline":75.0,"commitment":80.0,"monthly":{"2025-04":65.0,"2025-05":65.0,"2025-06":59.0,"2025-07":58.0,"2025-08":75.0,"2025-09":51.0,"2025-10":73.0,"2025-11":75.0,"2025-12":74.0,"2026-01":74.0,"2026-02":75.0,"2026-03":75.0,"2026-04":60.0,"2026-05":60.3}},{"id":"kpi-2","department":"PlateMill","workstation":"CTL","leader":"D Kamlambe","inceptionDate":"1.10.2025","kpiName":"CTL-1 , 10 Coils/Shift cutting","uom":"Nos","goodnessIndicator":10.0,"baseline":5.0,"commitment":10.0,"monthly":{"2025-04":5.0,"2025-05":5.0,"2025-06":5.0,"2025-07":4.0,"2025-08":6.0,"2025-09":4.0,"2025-10":6.0,"2025-11":6.0,"2025-12":6.0,"2026-01":6.0,"2026-02":6.0,"2026-03":6.0,"2026-04":4.0,"2026-05":4.0}},{"id":"kpi-3","department":"PlateMill","workstation":"CTL","leader":"D Kamlambe","inceptionDate":"1.10.2025","kpiName":"CTL 3 Machine Availability >90%","uom":"%","goodnessIndicator":0.85,"baseline":0.77,"commitment":0.85,"monthly":{"2025-04":74.0,"2025-05":78.0,"2025-06":74.0,"2025-07":77.0,"2025-08":78.0,"2025-09":54.0,"2025-10":71.0,"2025-11":79.0,"2025-12":73.0,"2026-01":74.0,"2026-02":78.0,"2026-03":78.0,"2026-04":65.0,"2026-05":75.4}},{"id":"kpi-4","department":"PlateMill","workstation":"CTL","leader":"D Kamlambe","inceptionDate":"1.10.2025","kpiName":"CTL-3 , 18 Coils/Shift cutting","uom":"Nos","goodnessIndicator":18.0,"baseline":15.0,"commitment":"16-17","monthly":{"2025-04":15.0,"2025-05":15.0,"2025-06":15.0,"2025-07":15.0,"2025-08":16.0,"2025-09":13.0,"2025-10":14.0,"2025-11":16.0,"2025-12":15.0,"2026-01":15.0,"2026-02":16.0,"2026-03":16.0,"2026-04":12.0,"2026-05":10.0}},{"id":"kpi-5","department":"PlateMill","workstation":"CTL","leader":"D Kamlambe","inceptionDate":"1.10.2025","kpiName":"Absenteeism 0%","uom":"%","goodnessIndicator":0.0,"baseline":10.0,"commitment":0.0,"monthly":{"2025-04":12.0,"2025-05":15.0,"2025-06":14.0,"2025-07":14.0,"2025-08":12.0,"2025-09":12.0,"2025-10":14.0,"2025-11":14.0,"2025-12":12.0,"2026-01":10.0,"2026-02":10.0,"2026-03":8.0,"2026-04":10.0,"2026-05":8.0}},{"id":"kpi-6","department":"PlateMill","workstation":"Finishing Mill","leader":"Vipul Pandey","inceptionDate":null,"kpiName":"Production 3300 Mt/Day","uom":"Mt/Day","goodnessIndicator":3175.0,"baseline":3084.0,"commitment":3300.0,"monthly":{"2025-11":3085.0,"2025-12":2682.0,"2026-01":3084.0,"2026-02":3175.0,"2026-03":2945.6,"2026-04":1585.0}},{"id":"kpi-7","department":"PlateMill","workstation":"Finishing Mill","leader":"Vipul Pandey","inceptionDate":null,"kpiName":"Equipment Availability 90%","uom":"%","goodnessIndicator":null,"baseline":null,"commitment":null,"monthly":{}},{"id":"kpi-8","department":"PlateMill","workstation":"Finishing Mill","leader":"Vipul Pandey","inceptionDate":null,"kpiName":"Rejection 3% max","uom":"%","goodnessIndicator":null,"baseline":null,"commitment":null,"monthly":{}},{"id":"kpi-9","department":"PlateMill","workstation":"Finishing Mill","leader":"Vipul Pandey","inceptionDate":null,"kpiName":"Zero Harm","uom":"Nos","goodnessIndicator":0.0,"baseline":0.0,"commitment":0.0,"monthly":{"2025-11":0.0,"2025-12":0.0,"2026-01":0.0,"2026-02":0.0,"2026-03":0.0,"2026-04":0.0}},{"id":"kpi-10","department":"PlateMill","workstation":"Finishing Area","leader":"Rupak Ranjan","inceptionDate":null,"kpiName":"Discrete plates per day","uom":"Nos","goodnessIndicator":null,"baseline":null,"commitment":400.0,"monthly":{"2025-04":206.0,"2025-05":234.0,"2025-06":182.0,"2025-07":250.0,"2025-08":269.0,"2025-09":240.0,"2025-10":284.0,"2026-01":291.0,"2026-02":298.0,"2026-03":238.0,"2026-04":176.0,"2026-05":261.0}},{"id":"kpi-11","department":"PlateMill","workstation":"Finishing Area","leader":"Rupak Ranjan","inceptionDate":null,"kpiName":"Machine utilization","uom":"%","goodnessIndicator":null,"baseline":null,"commitment":0.9,"monthly":{}},{"id":"kpi-12","department":"PlateMill","workstation":"Finishing Area","leader":"Rupak Ranjan","inceptionDate":null,"kpiName":"Rejection","uom":"%","goodnessIndicator":null,"baseline":null,"commitment":0.0,"monthly":{}},{"id":"kpi-13","department":"PlateMill","workstation":"Finishing Area","leader":"Rupak Ranjan","inceptionDate":null,"kpiName":"Rework","uom":"%","goodnessIndicator":null,"baseline":null,"commitment":0.0,"monthly":{}},{"id":"kpi-14","department":"PlateMill","workstation":"Finishing Area","leader":"Rupak Ranjan","inceptionDate":null,"kpiName":"Plates/shift at AC Bay","uom":"Nos","goodnessIndicator":null,"baseline":null,"commitment":55.0,"monthly":{}},{"id":"kpi-15","department":"PlateMill","workstation":"Finishing Area","leader":"Rupak Ranjan","inceptionDate":null,"kpiName":"Plates/shift at EF Bay","uom":"Nos","goodnessIndicator":null,"baseline":null,"commitment":78.0,"monthly":{}},{"id":"kpi-16","department":"PlateMill","workstation":"Finishing Area","leader":"Rupak Ranjan","inceptionDate":null,"kpiName":"Machine availability","uom":"%","goodnessIndicator":null,"baseline":null,"commitment":95.0,"monthly":{}},{"id":"kpi-17","department":"PlateMill","workstation":"Finishing Area","leader":"Rupak Ranjan","inceptionDate":null,"kpiName":"Crane availability","uom":"%","goodnessIndicator":null,"baseline":null,"commitment":95.0,"monthly":{}},{"id":"kpi-18","department":"PlateMill","workstation":"Finishing Area","leader":"Rupak Ranjan","inceptionDate":null,"kpiName":"Absenteeism","uom":"%","goodnessIndicator":null,"baseline":null,"commitment":0.0,"monthly":{}},{"id":"kpi-19","department":"Raipur","workstation":"CNC Horizontal Broring Machine -11 PAMA -01","leader":"Manoj Kumar","inceptionDate":"01.04.2025","kpiName":"OEE","uom":"%","goodnessIndicator":null,"baseline":null,"commitment":null,"monthly":{}},{"id":"kpi-20","department":"Raipur","workstation":"CNC Horizontal Broring Machine -14 Juaristi -01","leader":"Manoj Kumar","inceptionDate":"01.04.2025","kpiName":"OEE","uom":"%","goodnessIndicator":null,"baseline":null,"commitment":null,"monthly":{}},{"id":"kpi-21","department":"Raipur","workstation":"CNC Plano Milling Machine -07 SNK","leader":"Manoj Kumar","inceptionDate":"01.04.2025","kpiName":"OEE","uom":"%","goodnessIndicator":null,"baseline":null,"commitment":null,"monthly":{}},{"id":"kpi-22","department":"Raipur","workstation":"CNC Plano Milling Machine -06 SANCO","leader":"Raja Bagh","inceptionDate":"01.04.2025","kpiName":"OEE","uom":"%","goodnessIndicator":null,"baseline":null,"commitment":null,"monthly":{}},{"id":"kpi-23","department":"Raipur","workstation":"Horizonatl Boring Machine -09 Wotan","leader":"Raja Bagh","inceptionDate":"01.04.2025","kpiName":"OEE","uom":"%","goodnessIndicator":null,"baseline":null,"commitment":null,"monthly":{}},{"id":"kpi-24","department":"Raipur","workstation":"Horizonatl Boring Machine -23 HMT","leader":"Raja Bagh","inceptionDate":"01.04.2025","kpiName":"OEE","uom":"%","goodnessIndicator":null,"baseline":null,"commitment":null,"monthly":{}},{"id":"kpi-25","department":"Raipur","workstation":"Induction Furnace 01 (4T)","leader":"Amit Srivas","inceptionDate":"01.04.2025","kpiName":"OEE","uom":"%","goodnessIndicator":null,"baseline":null,"commitment":null,"monthly":{}},{"id":"kpi-26","department":"Raipur","workstation":"Centrifugal Casting Machine CCMCO","leader":"Amit Srivas","inceptionDate":"01.04.2025","kpiName":"Quality","uom":"%","goodnessIndicator":null,"baseline":null,"commitment":null,"monthly":{"2025-04":100.0,"2025-05":100.0}},{"id":"kpi-27","department":"Raipur","workstation":"Centrifugal Casting Machine CCMCO","leader":"Amit Srivas","inceptionDate":"01.04.2025","kpiName":"In process breakdown","uom":"Zero","goodnessIndicator":null,"baseline":null,"commitment":null,"monthly":{"2025-04":"Zero","2025-05":1.0}},{"id":"kpi-28","department":"Raipur","workstation":"Core Shooter Machine -01 Galaxy","leader":"Sandeep Kumar","inceptionDate":"01.04.2025","kpiName":"OEE","uom":"%","goodnessIndicator":null,"baseline":null,"commitment":null,"monthly":{}},{"id":"kpi-29","department":"Raipur","workstation":"Hydraulic Press -03 (1500T)","leader":"Sanket Shimpi","inceptionDate":"01.04.2025","kpiName":"OEE","uom":"%","goodnessIndicator":null,"baseline":null,"commitment":null,"monthly":{}},{"id":"kpi-30","department":"Raipur","workstation":"CNC Oxyfuel & Plasma Cutting Machine -MGM","leader":"Manjeet Singh","inceptionDate":"01.04.2025","kpiName":"OEE","uom":"%","goodnessIndicator":null,"baseline":null,"commitment":null,"monthly":{}},{"id":"kpi-31","department":"Raipur","workstation":"Plate Bending Machine -03 Wuxi","leader":"Anuj Yadav","inceptionDate":"01.04.2025","kpiName":"OEE","uom":"%","goodnessIndicator":null,"baseline":null,"commitment":null,"monthly":{}},{"id":"kpi-32","department":"SPM","workstation":"Furnace Area","leader":"Devendra Sao","inceptionDate":"24.04.2026","kpiName":"Break Down","uom":"Min/Month","goodnessIndicator":null,"baseline":177.0,"commitment":120.0,"monthly":{"2025-04":126.0,"2025-05":210.0,"2025-06":126.0,"2025-07":67.8,"2025-08":127.2,"2025-09":61.2,"2025-10":114.0,"2025-11":34.2,"2025-12":184.8,"2026-01":52.8,"2026-02":397.2,"2026-03":105,"2026-04":151.8,"2026-05":123.0}},{"id":"kpi-33","department":"SPM","workstation":"Furnace Area","leader":"Devendra Sao","inceptionDate":"24.04.2026","kpiName":"Fuel","uom":"MCAL/MT","goodnessIndicator":null,"baseline":421.0,"commitment":410.0,"monthly":{"2025-04":383.0,"2025-05":405.0,"2025-06":410.0,"2025-07":404.0,"2025-08":407.0,"2025-09":422.0,"2025-10":466.0,"2025-11":428.0,"2025-12":420.0,"2026-01":437.0,"2026-02":434.0,"2026-03":433.0,"2026-04":407.0,"2026-05":439.0}},{"id":"kpi-34","department":"SPM","workstation":"Furnace Area","leader":"Devendra Sao","inceptionDate":"24.04.2026","kpiName":"Zero Harm","uom":"Nos.","goodnessIndicator":null,"baseline":0.0,"commitment":0.0,"monthly":{"2025-04":0.0,"2025-05":0.0,"2025-06":0.0,"2025-07":0.0,"2025-08":0.0,"2025-09":0.0,"2025-10":0.0,"2025-11":0.0,"2025-12":0.0,"2026-01":0.0,"2026-02":0.0,"2026-03":0.0,"2026-04":0.0,"2026-05":0.0}},{"id":"kpi-35","department":"SPM","workstation":"Furnace Area","leader":"Devendra Sao","inceptionDate":"24.04.2026","kpiName":"Scale Cleaning","uom":"%","goodnessIndicator":null,"baseline":50.0,"commitment":100.0,"monthly":{"2025-04":50.0,"2025-05":50.0,"2025-06":50.0,"2025-07":50.0,"2025-08":50.0,"2025-09":50.0,"2025-10":50.0,"2025-11":50.0,"2025-12":50.0,"2026-01":50.0,"2026-02":50.0,"2026-03":50.0,"2026-04":50.0,"2026-05":80.0}},{"id":"kpi-36","department":"SPM","workstation":"Mill Area","leader":"Ashish Mendhe","inceptionDate":"24.04.2026","kpiName":"Break Down","uom":"Min/Month","goodnessIndicator":null,"baseline":2163.0,"commitment":1800.0,"monthly":{"2025-04":1920.0,"2025-05":1704.0,"2025-06":1704.0,"2025-07":1800.0,"2025-08":2484.0,"2025-09":1686.0,"2025-10":2136.0,"2025-11":2076.0,"2025-12":1896.0,"2026-01":2154.0,"2026-02":1854.0,"2026-03":1650,"2026-04":1954.8,"2026-05":2137}},{"id":"kpi-37","department":"SPM","workstation":"Mill Area","leader":"Ashish Mendhe","inceptionDate":"24.04.2026","kpiName":"Production","uom":"MT/Day","goodnessIndicator":null,"baseline":1661.0,"commitment":1915.0,"monthly":{"2025-04":1745.4615,"2025-05":1615.871,"2025-06":1693.5,"2025-07":1662.3226,"2025-08":1638.4839,"2025-09":1699.0667,"2025-10":1459.9355,"2025-11":1807.6333,"2025-12":1639.5484,"2026-01":1800.2258,"2026-02":1702.4286,"2026-03":1727.0645,"2026-04":1333.8261,"2026-05":1741.75}},{"id":"kpi-38","department":"SPM","workstation":"Mill Area","leader":"Ashish Mendhe","inceptionDate":"24.04.2026","kpiName":"Section change time","uom":"Min","goodnessIndicator":null,"baseline":55.0,"commitment":35.0,"monthly":{"2025-04":54.0,"2025-05":57.0,"2025-06":43.0,"2025-07":38.0,"2025-08":40.0,"2025-09":38.0,"2025-10":40.0,"2025-11":46.0,"2025-12":45.0,"2026-01":51.0,"2026-02":46.0,"2026-03":64.0,"2026-04":62.0,"2026-05":54.0}},{"id":"kpi-39","department":"SPM","workstation":"Mill Area","leader":"Ashish Mendhe","inceptionDate":"24.04.2026","kpiName":"Zero Harm","uom":"Nos.","goodnessIndicator":null,"baseline":0.0,"commitment":0.0,"monthly":{"2025-04":0.0,"2025-05":0.0,"2025-06":0.0,"2025-07":0.0,"2025-08":0.0,"2025-09":0.0,"2025-10":0.0,"2025-11":0.0,"2025-12":0.0,"2026-01":0.0,"2026-02":0.0,"2026-03":0.0,"2026-04":0.0,"2026-05":0.0}},{"id":"kpi-40","department":"SPM","workstation":"Mill Area","leader":"Ashish Mendhe","inceptionDate":"24.04.2026","kpiName":"Zero Rejection & Rework","uom":"%","goodnessIndicator":null,"baseline":0.3,"commitment":0.02,"monthly":{"2025-04":0.478,"2025-05":0.29,"2025-06":0.934,"2025-07":0.475,"2025-08":0.399,"2025-09":0.238,"2025-10":0.627,"2025-11":0.428,"2025-12":0.193,"2026-01":0.126,"2026-02":0.163,"2026-03":0.27,"2026-04":0.038,"2026-05":0.83}},{"id":"kpi-41","department":"SPM","workstation":"Cold Saw Bay","leader":"Satya Patel","inceptionDate":"24.04.2026","kpiName":"Break Down","uom":"Min/Month","goodnessIndicator":null,"baseline":687.0,"commitment":480.0,"monthly":{"2025-04":344.0,"2025-05":587.0,"2025-06":224.0,"2025-07":444.0,"2025-08":486.6,"2025-09":587.0,"2025-10":365.7816,"2025-11":372.972,"2025-12":380.1623,"2026-01":387.3527,"2026-02":394.543,"2026-03":706.8,"2026-04":1047,"2026-05":425.0}},{"id":"kpi-42","department":"SPM","workstation":"Cold Saw Bay","leader":"Satya Patel","inceptionDate":"24.04.2026","kpiName":"Production","uom":"MT/Day","goodnessIndicator":null,"baseline":1661.0,"commitment":1915.0,"monthly":{"2025-04":1745.4615,"2025-05":1615.871,"2025-06":1693.5,"2025-07":1662.3226,"2025-08":1638.4839,"2025-09":1699.0667,"2025-10":1459.9355,"2025-11":1807.6333,"2025-12":1639.5484,"2026-01":1800.2258,"2026-02":1702.4286,"2026-03":1727.0645,"2026-04":1333.8261,"2026-05":2137}},{"id":"kpi-43","department":"SPM","workstation":"Cold Saw Bay","leader":"Satya Patel","inceptionDate":"24.04.2026","kpiName":"Scale Cleaning","uom":"%","goodnessIndicator":null,"baseline":50.0,"commitment":70.0,"monthly":{"2025-04":60.0,"2025-05":60.0,"2025-06":60.0,"2025-07":60.0,"2025-08":60.0,"2025-09":60.0,"2025-10":60.0,"2025-11":60.0,"2025-12":60.0,"2026-01":60.0,"2026-02":60.0,"2026-03":60.0,"2026-04":60.0,"2026-05":60.0}},{"id":"kpi-44","department":"SPM","workstation":"Cold Saw Bay","leader":"Satya Patel","inceptionDate":"24.04.2026","kpiName":"Zero Harm","uom":"Nos.","goodnessIndicator":null,"baseline":0.0,"commitment":0.0,"monthly":{"2025-04":0.0,"2025-05":0.0,"2025-06":0.0,"2025-07":0.0,"2025-08":0.0,"2025-09":0.0,"2025-10":0.0,"2025-11":0.0,"2025-12":0.0,"2026-01":0.0,"2026-02":0.0,"2026-03":0.0,"2026-04":0.0,"2026-05":0.0}},{"id":"kpi-45","department":"SPM","workstation":"Cold Saw Bay","leader":"Satya Patel","inceptionDate":"24.04.2026","kpiName":"Zero Rejection & Rework","uom":"%","goodnessIndicator":null,"baseline":0.3,"commitment":0.0,"monthly":{"2025-04":0.478,"2025-05":0.29,"2025-06":0.934,"2025-07":0.475,"2025-08":0.399,"2025-09":0.238,"2025-10":0.627,"2025-11":0.428,"2025-12":0.193,"2026-01":0.126,"2026-02":0.163,"2026-03":0.27,"2026-04":0.038,"2026-05":0.83}},{"id":"kpi-46","department":"SPM","workstation":"Logistic Area","leader":"Arjun Patel","inceptionDate":"24.04.2026","kpiName":"Break Down","uom":"Min/Month","goodnessIndicator":null,"baseline":35.0,"commitment":0.0,"monthly":{"2025-04":100.2,"2025-05":49.8,"2025-06":139.2,"2025-07":388.2,"2025-08":136.8,"2025-09":223.2,"2025-10":298.2,"2025-11":72.0,"2025-12":64.2,"2026-01":28.2,"2026-02":40.2,"2026-03":55.8,"2026-04":15.0,"2026-05":72.0}},{"id":"kpi-47","department":"SPM","workstation":"Logistic Area","leader":"Arjun Patel","inceptionDate":"24.04.2026","kpiName":"Dispatch","uom":"MT/Day","goodnessIndicator":null,"baseline":1607.0,"commitment":1915.0,"monthly":{"2025-04":1460.9667,"2025-05":1520.4516,"2025-06":1514.6333,"2025-07":1768,"2025-08":1591.7419,"2025-09":1473.4,"2025-10":1556.2581,"2025-11":1757.6667,"2025-12":1876.5161,"2026-01":1786.4516,"2026-02":1841.8214,"2026-03":1760.3226,"2026-04":1040.2667,"2026-05":1746.1071}},{"id":"kpi-48","department":"SPM","workstation":"Logistic Area","leader":"Arjun Patel","inceptionDate":"24.04.2026","kpiName":"TAT","uom":"Hrs","goodnessIndicator":null,"baseline":14.0,"commitment":10.0,"monthly":{"2025-04":10.0,"2025-05":9.0,"2025-06":12.0,"2025-07":16.0,"2025-08":12.0,"2025-09":13.5,"2025-10":12.0,"2025-11":14.0,"2025-12":13.0,"2026-01":11.0,"2026-02":13.0,"2026-03":14.0,"2026-04":19.0,"2026-05":17.0}},{"id":"kpi-49","department":"SPM","workstation":"Logistic Area","leader":"Arjun Patel","inceptionDate":"24.04.2026","kpiName":"Zero Harm","uom":"Nos.","goodnessIndicator":null,"baseline":0.0,"commitment":0.0,"monthly":{"2025-04":0.0,"2025-05":0.0,"2025-06":0.0,"2025-07":0.0,"2025-08":0.0,"2025-09":0.0,"2025-10":0.0,"2025-11":0.0,"2025-12":0.0,"2026-01":0.0,"2026-02":0.0,"2026-03":0.0,"2026-04":0.0,"2026-05":0.0}},{"id":"kpi-50","department":"SPM","workstation":"Logistic Area","leader":"Arjun Patel","inceptionDate":"24.04.2026","kpiName":"OTIF","uom":"%","goodnessIndicator":null,"baseline":97.0,"commitment":100.0,"monthly":{"2025-04":97.9,"2025-05":98.7,"2025-06":98.7,"2025-07":99.2,"2025-08":99.2,"2025-09":99.8,"2025-10":99.3,"2025-11":99.5,"2025-12":99.6,"2026-01":99.48,"2026-02":94.19,"2026-03":97.65,"2026-04":97.23,"2026-05":90.9}},{"id":"kpi-51","department":"SPM","workstation":"Rollshop Area","leader":"Yogesh Nishad","inceptionDate":"24.04.2026","kpiName":"Break Down","uom":"Min/Month","goodnessIndicator":null,"baseline":512.0,"commitment":450.0,"monthly":{}},{"id":"kpi-52","department":"SPM","workstation":"Rollshop Area","leader":"Yogesh Nishad","inceptionDate":"24.04.2026","kpiName":"Production","uom":"MT/Day","goodnessIndicator":null,"baseline":1661.0,"commitment":1915.0,"monthly":{"2025-04":1745.4615,"2025-05":1615.871,"2025-06":1693.5,"2025-07":1662.3226,"2025-08":1638.4839,"2025-09":1699.0667,"2025-10":1459.9355,"2025-11":1807.6333,"2025-12":1639.5484,"2026-01":1800.2258,"2026-02":1702.4286,"2026-03":1727.0645,"2026-04":1333.8261,"2026-05":2137}},{"id":"kpi-53","department":"SPM","workstation":"Rollshop Area","leader":"Yogesh Nishad","inceptionDate":"24.04.2026","kpiName":"Zero Harm","uom":"Nos.","goodnessIndicator":null,"baseline":0.0,"commitment":0.0,"monthly":{"2025-04":0.0,"2025-05":0.0,"2025-06":0.0,"2025-07":0.0,"2025-08":0.0,"2025-09":0.0,"2025-10":0.0,"2025-11":0.0,"2025-12":0.0,"2026-01":0.0,"2026-02":0.0,"2026-03":0.0,"2026-04":0.0,"2026-05":0.0}},{"id":"kpi-54","department":"SPM","workstation":"Utility Area","leader":"Surendra Choudhary","inceptionDate":"24.04.2026","kpiName":"Break Down","uom":"Min/Month","goodnessIndicator":null,"baseline":229.0,"commitment":150.0,"monthly":{"2025-04":27.0,"2025-05":23.0,"2025-06":0.0,"2025-07":154.0,"2025-08":34.0,"2025-09":107.0,"2025-10":117.0,"2025-11":415.0,"2025-12":139.0,"2026-01":229.0,"2026-02":556.0,"2026-03":0.0,"2026-04":408,"2026-05":107.0}},{"id":"kpi-55","department":"SPM","workstation":"Utility Area","leader":"Surendra Choudhary","inceptionDate":"24.04.2026","kpiName":"Water Consumption","uom":"M3/MT","goodnessIndicator":null,"baseline":0.3,"commitment":0.25,"monthly":{"2025-04":0.352,"2025-05":0.356,"2025-06":0.32,"2025-07":0.231,"2025-08":0.273,"2025-09":0.339,"2025-10":0.323,"2025-11":0.277,"2025-12":0.273,"2026-01":0.31,"2026-02":0.271,"2026-03":0.306,"2026-04":0.388,"2026-05":0.3215}},{"id":"kpi-56","department":"SPM","workstation":"Utility Area","leader":"Surendra Choudhary","inceptionDate":"24.04.2026","kpiName":"Zero Harm","uom":"Nos.","goodnessIndicator":null,"baseline":0.0,"commitment":0.0,"monthly":{"2025-04":0.0,"2025-05":0.0,"2025-06":0.0,"2025-07":0.0,"2025-08":0.0,"2025-09":0.0,"2025-10":0.0,"2025-11":0.0,"2025-12":0.0,"2026-01":0.0,"2026-02":0.0,"2026-03":0.0,"2026-04":0.0,"2026-05":0.0}},{"id":"kpi-57","department":"SPM","workstation":"Utility Area","leader":"Surendra Choudhary","inceptionDate":"24.04.2026","kpiName":"TDS","uom":"PPM","goodnessIndicator":null,"baseline":350.0,"commitment":300.0,"monthly":{"2026-04":350.0,"2026-05":345.0}},{"id":"kpi-58","department":"SPM","workstation":"Hydraulic Area","leader":"Yashwant Rathore","inceptionDate":"24.04.2026","kpiName":"Break Down Min/Month","uom":"Min/Month","goodnessIndicator":null,"baseline":111.0,"commitment":80.0,"monthly":{"2025-04":0.0,"2025-05":27.0,"2025-06":35.0,"2025-07":76.0,"2025-08":24.0,"2025-09":35.0,"2025-10":59.0,"2025-11":116.0,"2025-12":108.0,"2026-01":109.0,"2026-02":64.0,"2026-03":52.8,"2026-04":217.2,"2026-05":188.0}},{"id":"kpi-59","department":"SPM","workstation":"Hydraulic Area","leader":"Yashwant Rathore","inceptionDate":"24.04.2026","kpiName":"Oil Consumption","uom":"ml/MT","goodnessIndicator":null,"baseline":128.0,"commitment":100.0,"monthly":{"2025-04":106.4299,"2025-05":65.5793,"2025-06":88.8692,"2025-07":85.5779,"2025-08":99.2263,"2025-09":102.9977,"2025-10":162.4022,"2025-11":100.6841,"2025-12":90.8984,"2026-01":112.8891,"2026-02":105.7313,"2026-03":141.2055,"2026-04":150.5965,"2026-05":116.2624}},{"id":"kpi-60","department":"SPM","workstation":"Hydraulic Area","leader":"Yashwant Rathore","inceptionDate":"24.04.2026","kpiName":"Zero Harm","uom":"Nos.","goodnessIndicator":null,"baseline":0.0,"commitment":0.0,"monthly":{"2025-04":0.0,"2025-05":0.0,"2025-06":0.0,"2025-07":0.0,"2025-08":0.0,"2025-09":0.0,"2025-10":0.0,"2025-11":0.0,"2025-12":0.0,"2026-01":0.0,"2026-02":0.0,"2026-03":0.0,"2026-04":0.0,"2026-05":0.0}},{"id":"kpi-61","department":"SPM","workstation":"SPM Service Center","leader":"Gourav kumar","inceptionDate":"24.04.2026","kpiName":"Production","uom":"MT/Day","goodnessIndicator":null,"baseline":5751.0,"commitment":6200.0,"monthly":{"2025-04":3099.064,"2025-05":3664.181,"2025-06":3465.824,"2025-07":3287.904,"2025-08":2940.67,"2025-09":3804.535,"2025-10":2580.113,"2025-11":3285.0,"2025-12":3129.0,"2026-01":4254.0,"2026-02":4201.0,"2026-03":5633.0,"2026-04":5521.0,"2026-05":6098.0}},{"id":"kpi-62","department":"SPM","workstation":"SPM Service Center","leader":"Gourav kumar","inceptionDate":"24.04.2026","kpiName":"Zero Harm","uom":"Nos.","goodnessIndicator":null,"baseline":0.0,"commitment":0.0,"monthly":{"2025-04":0.0,"2025-05":0.0,"2025-06":0.0,"2025-07":0.0,"2025-08":0.0,"2025-09":0.0,"2025-10":0.0,"2025-11":0.0,"2025-12":0.0,"2026-01":0.0,"2026-02":0.0,"2026-03":0.0,"2026-04":0.0,"2026-05":0.0}},{"id":"kpi-63","department":"Rail Mill","workstation":"Tandem Mill","leader":"Ranjeet Biswal","inceptionDate":null,"kpiName":"Mill Availability","uom":"%","goodnessIndicator":null,"baseline":98.0,"commitment":98.0,"monthly":{"2025-04":0.95}},{"id":"kpi-64","department":"Rail Mill","workstation":"Tandem Mill","leader":"Ranjeet Biswal","inceptionDate":null,"kpiName":"Mechanical Delay","uom":"%","goodnessIndicator":null,"baseline":1.3,"commitment":"<1","monthly":{"2026-02":0.009,"2026-04":0.0095}},{"id":"kpi-65","department":"Rail Mill","workstation":"Tandem Mill","leader":"Ranjeet Biswal","inceptionDate":null,"kpiName":"Electrical Delay","uom":"%","goodnessIndicator":null,"baseline":0.8,"commitment":"<1","monthly":{"2026-02":0.007,"2026-04":0.0075}},{"id":"kpi-66","department":"Rail Mill","workstation":"Tandem Mill","leader":"Ranjeet Biswal","inceptionDate":null,"kpiName":"Zero Process Delay","uom":"%","goodnessIndicator":null,"baseline":null,"commitment":null,"monthly":{"2025-04":0.95}},{"id":"kpi-67","department":"Rail Mill","workstation":"Tandem Mill","leader":"Ranjeet Biswal","inceptionDate":null,"kpiName":"Zero Incident","uom":"nos","goodnessIndicator":null,"baseline":2.0,"commitment":0.0,"monthly":{"2025-04":1.0,"2025-05":2.0,"2025-06":1.0,"2025-07":1.0,"2025-08":0.0,"2025-09":0.0,"2025-10":0.0,"2025-11":1.0,"2025-12":1.0,"2026-01":2.0,"2026-02":1.0,"2026-03":0.0,"2026-04":0.0}},{"id":"kpi-68","department":"Rail Mill","workstation":"Hot Saw","leader":"Dayal Singh","inceptionDate":null,"kpiName":"Vibration Control <=5mm","uom":"mm","goodnessIndicator":null,"baseline":null,"commitment":null,"monthly":{}},{"id":"kpi-69","department":"Rail Mill","workstation":"Hot Saw","leader":"Dayal Singh","inceptionDate":null,"kpiName":"Blade life to be maintain for Normal rail","uom":"no of cut","goodnessIndicator":null,"baseline":">300","commitment":null,"monthly":{}},{"id":"kpi-70","department":"Rail Mill","workstation":"Hot Saw","leader":"Dayal Singh","inceptionDate":null,"kpiName":"Blade life to be maintain for Beams section <500 mm","uom":"no of cut","goodnessIndicator":null,"baseline":">500","commitment":null,"monthly":{}},{"id":"kpi-71","department":"Rail Mill","workstation":"Hot Saw","leader":"Dayal Singh","inceptionDate":null,"kpiName":"Blade life to be maintain for Beams section >500 mm","uom":"no of cut","goodnessIndicator":null,"baseline":">400","commitment":null,"monthly":{}},{"id":"kpi-72","department":"Rail Mill","workstation":"Hot Saw","leader":"Dayal Singh","inceptionDate":null,"kpiName":"Hotsaw availability >=99%","uom":"%","goodnessIndicator":null,"baseline":96.7,"commitment":99.0,"monthly":{"2025-10":96.6,"2025-11":98.6,"2025-12":97.8,"2026-01":98.7,"2026-02":98.7,"2026-03":98.6,"2026-04":98.1}},{"id":"kpi-73","department":"Rail Mill","workstation":"Hot Saw","leader":"Dayal Singh","inceptionDate":null,"kpiName":"Zero Harm","uom":"Nos","goodnessIndicator":null,"baseline":2.0,"commitment":0.0,"monthly":{"2025-04":1.0,"2025-05":1.0,"2025-06":2.0,"2025-07":0.0,"2025-08":0.0,"2025-09":0.0,"2025-10":1.0,"2025-11":3.0,"2025-12":1.0,"2026-01":0.0,"2026-02":2.0,"2026-03":0.0,"2026-04":0.0}},{"id":"kpi-74","department":"Rail Mill","workstation":"Rail Finishing","leader":"Akhilesh Shrivastav","inceptionDate":null,"kpiName":"1200 Mt of Rail FG Materil","uom":"MT","goodnessIndicator":null,"baseline":900.0,"commitment":1200.0,"monthly":{"2026-01":912.0,"2026-02":1375.0,"2026-03":1175.0,"2026-04":1430.8,"2026-05":1092.0}},{"id":"kpi-75","department":"Rail Mill","workstation":"Rail Finishing","leader":"Akhilesh Shrivastav","inceptionDate":null,"kpiName":"Equipment and Bed Utilization","uom":"%","goodnessIndicator":null,"baseline":80.0,"commitment":98.0,"monthly":{"2026-01":60.8,"2026-02":91.6,"2026-03":78.3,"2026-04":95.3,"2026-05":91.0}},{"id":"kpi-76","department":"Rail Mill","workstation":"Rail Finishing","leader":"Akhilesh Shrivastav","inceptionDate":null,"kpiName":"Rejection (Over length, Short length and Out of Square)","uom":"%","goodnessIndicator":null,"baseline":"Zero","commitment":"Zero","monthly":{"2026-01":0.0,"2026-02":0.0,"2026-03":0.0,"2026-04":0.0,"2026-05":0.0}},{"id":"kpi-77","department":"Rail Mill","workstation":"Rail Finishing","leader":"Akhilesh Shrivastav","inceptionDate":null,"kpiName":"Rework (MDF)","uom":"%","goodnessIndicator":null,"baseline":"Zero","commitment":"Zero","monthly":{"2026-01":0.6,"2026-02":0.8,"2026-03":0.8,"2026-04":0.28,"2026-05":0.14}},{"id":"kpi-78","department":"Rail Mill","workstation":"Rail Finishing","leader":"Akhilesh Shrivastav","inceptionDate":null,"kpiName":"Zero Breakdown in CS1 TO CS5","uom":"%","goodnessIndicator":null,"baseline":"Zero","commitment":"Zero","monthly":{"2026-01":0.0,"2026-02":0.0,"2026-03":0.0,"2026-04":0.0,"2026-05":0.0}},{"id":"kpi-79","department":"Rail Mill","workstation":"Rail Finishing","leader":"Akhilesh Shrivastav","inceptionDate":null,"kpiName":"Gag Press Availability","uom":"%","goodnessIndicator":null,"baseline":50.0,"commitment":98.0,"monthly":{"2026-01":74.0,"2026-02":92.0,"2026-03":93.0,"2026-04":95.0,"2026-05":98.0}},{"id":"kpi-80","department":"BF-2","workstation":"Cast House","leader":"N G Pattnaik","inceptionDate":"24.11.25","kpiName":"Runner preparation time","uom":"Min","goodnessIndicator":20.0,"baseline":"30 Min","commitment":"20 Min","monthly":{"2026-01":30.0,"2026-02":28.0,"2026-03":28.0,"2026-04":25.0,"2026-05":25.0}},{"id":"kpi-81","department":"BF-2","workstation":"Cast House","leader":"N G Pattnaik","inceptionDate":"24.11.25","kpiName":"Equipment availability","uom":"Percentage","goodnessIndicator":1.0,"baseline":0.9,"commitment":1.0,"monthly":{"2026-01":0.9,"2026-02":0.93,"2026-03":0.95,"2026-04":0.95,"2026-05":0.95}},{"id":"kpi-82","department":"BF-2","workstation":"Cast House","leader":"N G Pattnaik","inceptionDate":"24.11.25","kpiName":"Mudgun mass consumption","uom":"Rs / Thm","goodnessIndicator":135.0,"baseline":"140 Rs/THM","commitment":"135 Rs/THM","monthly":{"2026-01":140.0,"2026-02":140.0,"2026-03":138.0,"2026-04":137.0,"2026-05":136.0}},{"id":"kpi-83","department":"BF-2","workstation":"Cast House","leader":"N G Pattnaik","inceptionDate":"24.11.25","kpiName":"Zero LTI zero FAC","uom":"Nos.","goodnessIndicator":0.0,"baseline":"0 Nos","commitment":"0 Nos","monthly":{"2026-01":0.0,"2026-02":0.0,"2026-03":0.0,"2026-04":0.0,"2026-05":0.0}},{"id":"kpi-84","department":"BF-2","workstation":"Mudgun Stove & Hydraulic","leader":"Utkal Kesari","inceptionDate":"24.11.25","kpiName":"Zero leakage","uom":"Percentage","goodnessIndicator":0.0,"baseline":0.1,"commitment":0.0,"monthly":{"2026-01":5.0,"2026-02":5.0,"2026-03":0.0,"2026-04":0.0,"2026-05":0.0}},{"id":"kpi-85","department":"BF-2","workstation":"Mudgun Stove & Hydraulic","leader":"Utkal Kesari","inceptionDate":"24.11.25","kpiName":"Maintaining NAS value","uom":"Value","goodnessIndicator":5.0,"baseline":"6 Level","commitment":"5 Level","monthly":{"2026-01":6.0,"2026-02":6.0,"2026-03":6.0,"2026-04":6.0,"2026-05":5.0}},{"id":"kpi-86","department":"BF-2","workstation":"Mudgun Stove & Hydraulic","leader":"Utkal Kesari","inceptionDate":"24.11.25","kpiName":"Equipment availability","uom":"Percentage","goodnessIndicator":1.0,"baseline":0.9,"commitment":1.0,"monthly":{"2026-01":0.95,"2026-02":0.95,"2026-03":0.95,"2026-04":1.0,"2026-05":1.0}},{"id":"kpi-87","department":"BF-2","workstation":"Mudgun Stove & Hydraulic","leader":"Utkal Kesari","inceptionDate":"24.11.25","kpiName":"Zero LTI zero FAC","uom":"Nos.","goodnessIndicator":0.0,"baseline":"0 Nos","commitment":"0 Nos","monthly":{"2026-01":0.0,"2026-02":0.0,"2026-03":0.0,"2026-04":0.0,"2026-05":0.0}},{"id":"kpi-88","department":"BF-2","workstation":"PCI Mill 3","leader":"Manish Deshmukh","inceptionDate":"24.11.25","kpiName":"Zero Rejection","uom":"%","goodnessIndicator":0.005,"baseline":0.02,"commitment":0.005,"monthly":{"2026-01":0.02,"2026-02":0.01,"2026-03":0.005,"2026-04":0.005,"2026-05":0.005}},{"id":"kpi-89","department":"BF-2","workstation":"PCI Mill 3","leader":"Manish Deshmukh","inceptionDate":"24.11.25","kpiName":"Grinding Rate","uom":"T/Hr","goodnessIndicator":23.0,"baseline":"22.5 T/Hr","commitment":"23 T/Hr","monthly":{"2026-01":22.5,"2026-02":23.0,"2026-03":23.0,"2026-04":23.0,"2026-05":23.0}},{"id":"kpi-90","department":"BF-2","workstation":"PCI Mill 3","leader":"Manish Deshmukh","inceptionDate":"24.11.25","kpiName":"Equipment availability","uom":"Percentage","goodnessIndicator":0.95,"baseline":0.92,"commitment":0.95,"monthly":{"2026-01":0.92,"2026-02":0.95,"2026-03":0.95,"2026-04":0.95,"2026-05":0.95}},{"id":"kpi-91","department":"BF-2","workstation":"PCI Mill 3","leader":"Manish Deshmukh","inceptionDate":"24.11.25","kpiName":"Zero LTI zero FAC","uom":"Nos.","goodnessIndicator":0.0,"baseline":"0 Nos","commitment":"0 Nos","monthly":{"2026-01":0.0,"2026-02":0.0,"2026-03":0.0,"2026-04":0.0,"2026-05":0.0}},{"id":"kpi-92","department":"BF-1","workstation":"Cast House","leader":"Munnu Singh","inceptionDate":"24.11.2025","kpiName":"Runner preparation time","uom":"Mins","goodnessIndicator":20.0,"baseline":"30 Min","commitment":"20 Min","monthly":{"2026-01":30.0,"2026-02":25.0,"2026-03":25.0,"2026-04":25.0,"2026-05":25.0}},{"id":"kpi-93","department":"BF-1","workstation":"Cast House","leader":"Munnu Singh","inceptionDate":"24.11.2025","kpiName":"Taphole Equipment Availability","uom":"%","goodnessIndicator":1.0,"baseline":0.95,"commitment":1.0,"monthly":{"2026-01":0.95,"2026-02":0.95,"2026-03":0.95,"2026-04":0.95,"2026-05":0.95}},{"id":"kpi-94","department":"BF-1","workstation":"Cast House","leader":"Munnu Singh","inceptionDate":"24.11.2025","kpiName":"Mudgun Consumption","uom":"Rs/Thm","goodnessIndicator":160.0,"baseline":"165 Rs/Thm","commitment":"160Rs/Thm","monthly":{"2026-01":165.0,"2026-02":165.0,"2026-03":165.0,"2026-04":165.0,"2026-05":165.0}},{"id":"kpi-95","department":"BF-1","workstation":"Cast House","leader":"Munnu Singh","inceptionDate":"24.11.2025","kpiName":"Zero LTI / Zero First-aid cases","uom":"Nos","goodnessIndicator":0.0,"baseline":"0 No","commitment":"0 No","monthly":{"2026-01":0.0,"2026-02":0.0,"2026-03":0.0,"2026-04":0.0,"2026-05":0.0}},{"id":"kpi-96","department":"BF-1","workstation":"Integrated Pump House","leader":"Ajit Das","inceptionDate":"24.11.2025","kpiName":"Equipment Availability","uom":"%","goodnessIndicator":1.0,"baseline":0.95,"commitment":1.0,"monthly":{"2026-01":1.0,"2026-02":1.0,"2026-03":1.0,"2026-04":1.0,"2026-05":1.0}},{"id":"kpi-97","department":"BF-1","workstation":"Integrated Pump House","leader":"Ajit Das","inceptionDate":"24.11.2025","kpiName":"Inlet/outlet temperature difference (ΔT)","uom":"Deg C","goodnessIndicator":5.0,"baseline":"4 Deg C","commitment":"5 Deg C","monthly":{"2026-01":7.0,"2026-02":7.0,"2026-03":7.0,"2026-04":7.0,"2026-05":7.0}},{"id":"kpi-98","department":"BF-1","workstation":"Integrated Pump House","leader":"Ajit Das","inceptionDate":"24.11.2025","kpiName":"Cooling circuit leak-free","uom":"Nos","goodnessIndicator":0.0,"baseline":15.0,"commitment":0.0,"monthly":{"2026-01":10.0,"2026-02":5.0,"2026-03":6.0,"2026-04":4.0,"2026-05":4.0}},{"id":"kpi-99","department":"BF-1","workstation":"Integrated Pump House","leader":"Ajit Das","inceptionDate":"24.11.2025","kpiName":"Zero LTI / Zero First-aid cases","uom":"Nos","goodnessIndicator":0.0,"baseline":"0 Nos","commitment":"0 Nos","monthly":{"2026-01":0.0,"2026-02":0.0,"2026-03":0.0,"2026-04":0.0,"2026-05":0.0}},{"id":"kpi-100","department":"BF-1","workstation":"BPRT","leader":"Amit Arya","inceptionDate":"24.11.2025","kpiName":"Equipment Availability","uom":"%","goodnessIndicator":1.0,"baseline":100.0,"commitment":100.0,"monthly":{"2026-01":95.0,"2026-02":97.0,"2026-03":97.0,"2026-04":100.0,"2026-05":100.0}},{"id":"kpi-101","department":"BF-1","workstation":"BPRT","leader":"Amit Arya","inceptionDate":"24.11.2025","kpiName":"Oil Leakage","uom":"Nos","goodnessIndicator":0.0,"baseline":10.0,"commitment":0.0,"monthly":{"2026-01":3.0,"2026-02":2.0,"2026-03":3.0,"2026-04":4.0,"2026-05":4.0}},{"id":"kpi-102","department":"BF-1","workstation":"BPRT","leader":"Amit Arya","inceptionDate":"24.11.2025","kpiName":"Air leakage in blower house","uom":"%","goodnessIndicator":0.0,"baseline":0.02,"commitment":0.0,"monthly":{"2026-01":2.0,"2026-02":2.0,"2026-03":2.0,"2026-04":2.0,"2026-05":2.0}},{"id":"kpi-103","department":"BF-1","workstation":"BPRT","leader":"Amit Arya","inceptionDate":"24.11.2025","kpiName":"Zero LTI / Zero First-aid cases","uom":"Nos","goodnessIndicator":0.0,"baseline":"0 Nos","commitment":"0 Nos","monthly":{"2026-01":0.0,"2026-02":0.0,"2026-03":0.0,"2026-04":0.0,"2026-05":0.0}},{"id":"kpi-104","department":"SMS-2","workstation":"PQ Bay","leader":"Vinay Patnakar","inceptionDate":"01.12.2025","kpiName":"Ensuring Structural integrity 100%","uom":"No of Failure","goodnessIndicator":null,"baseline":1.0,"commitment":0.0,"monthly":{"2025-12":0.0,"2026-01":0.0,"2026-02":0.0,"2026-03":0.0,"2026-04":0.0}},{"id":"kpi-105","department":"SMS-2","workstation":"PQ Bay","leader":"Vinay Patnakar","inceptionDate":"01.12.2025","kpiName":"Turn around time of torpedo <15 min","uom":"Min","goodnessIndicator":null,"baseline":"20 min","commitment":"15 min","monthly":{"2025-12":20.0,"2026-01":19.0,"2026-02":19.0,"2026-03":18.0,"2026-04":17.0}},{"id":"kpi-106","department":"SMS-2","workstation":"PQ Bay","leader":"Vinay Patnakar","inceptionDate":"01.12.2025","kpiName":"Crane Availability>95%","uom":"%","goodnessIndicator":null,"baseline":0.85,"commitment":0.95,"monthly":{"2025-12":85.0,"2026-01":87.0,"2026-02":87.0,"2026-03":90.0,"2026-04":92.0}},{"id":"kpi-107","department":"SMS-2","workstation":"RH Deggaser","leader":"Deepak Gupta","inceptionDate":"01.12.2025","kpiName":"Vessel changeover time<480 min","uom":"Min","goodnessIndicator":null,"baseline":"600 min","commitment":"480 min","monthly":{"2025-12":600.0,"2026-01":560.0,"2026-02":540.0,"2026-03":480.0,"2026-04":470.0}},{"id":"kpi-108","department":"SMS-2","workstation":"RH Deggaser","leader":"Deepak Gupta","inceptionDate":"01.12.2025","kpiName":"H2 PPM<1.5 ppm (Rail heats)","uom":"%","goodnessIndicator":null,"baseline":0.98,"commitment":1.0,"monthly":{"2025-12":98.0,"2026-01":98.7,"2026-02":98.9,"2026-03":99.2,"2026-04":99.4}},{"id":"kpi-109","department":"SMS-2","workstation":"RH Deggaser","leader":"Deepak Gupta","inceptionDate":"01.12.2025","kpiName":"MFL Functionality=100%","uom":"%","goodnessIndicator":null,"baseline":0.8,"commitment":1.0,"monthly":{"2025-12":0.8,"2026-01":82.0,"2026-02":0.85,"2026-03":0.9,"2026-04":0.95}},{"id":"kpi-110","department":"SMS-2","workstation":"RH Deggaser","leader":"Deepak Gupta","inceptionDate":"01.12.2025","kpiName":"RH vessel life>65 heats","uom":"Nos of Heat","goodnessIndicator":null,"baseline":"50 heats","commitment":"65 heats","monthly":{"2025-12":50.0,"2026-01":55.0,"2026-02":65.0,"2026-03":72.0,"2026-04":75.0}},{"id":"kpi-111","department":"SMS-2","workstation":"Slab Caster","leader":"V. Thodge","inceptionDate":"01.12.2025","kpiName":"Hot Charging>90%","uom":"%","goodnessIndicator":null,"baseline":0.765,"commitment":0.9,"monthly":{"2025-12":0.76,"2026-01":0.75,"2026-02":0.8,"2026-03":0.81,"2026-04":0.81}},{"id":"kpi-112","department":"SMS-2","workstation":"Slab Caster","leader":"V. Thodge","inceptionDate":"01.12.2025","kpiName":"Diversion<0.5%(UT Fail, crack)","uom":"%","goodnessIndicator":null,"baseline":0.01,"commitment":0.05,"monthly":{"2025-12":0.07,"2026-01":0.07,"2026-02":0.06,"2026-03":0.054,"2026-04":0.0535}},{"id":"kpi-113","department":"SMS-2","workstation":"Slab Caster","leader":"V. Thodge","inceptionDate":"01.12.2025","kpiName":"Machine Availability>98%","uom":"%","goodnessIndicator":null,"baseline":0.95,"commitment":0.98,"monthly":{"2025-12":95.0,"2026-01":85.0,"2026-02":96.0,"2026-03":96.5,"2026-04":97.0}},{"id":"kpi-114","department":"SMS-2","workstation":"Segment Shop","leader":"Nitigya Ranjan","inceptionDate":"01.04.2026","kpiName":"Availability (Slab Caster)>100%","uom":"%","goodnessIndicator":null,"baseline":0.97,"commitment":1.0,"monthly":{"2026-04":97.0}},{"id":"kpi-115","department":"SMS-3","workstation":"EAF","leader":"Anupam Thakre","inceptionDate":"01.12.2025","kpiName":"Zero Harm","uom":"Nos of incidents","goodnessIndicator":null,"baseline":"Zero","commitment":"Zero","monthly":{"2025-12":"Zero","2026-01":"Zero","2026-02":"Zero","2026-03":"Zero","2026-04":"Zero","2026-05":"Zero"}},{"id":"kpi-116","department":"SMS-3","workstation":"EAF","leader":"Anupam Thakre","inceptionDate":"01.12.2025","kpiName":"Electrode Consumption","uom":"Kg per Ton","goodnessIndicator":null,"baseline":1.0,"commitment":0.98,"monthly":{"2025-12":1.03,"2026-01":0.94,"2026-02":1.07,"2026-03":1.06,"2026-04":1.11,"2026-05":1.09}},{"id":"kpi-117","department":"SMS-3","workstation":"EAF","leader":"Anupam Thakre","inceptionDate":"01.12.2025","kpiName":"Power Consumption","uom":"KWh per Ton","goodnessIndicator":null,"baseline":332.0,"commitment":330.0,"monthly":{"2025-12":340.0,"2026-01":358.0,"2026-02":338.0,"2026-03":339.0,"2026-04":343.0,"2026-05":347.0}},{"id":"kpi-118","department":"SMS-3","workstation":"EAF","leader":"Anupam Thakre","inceptionDate":"01.12.2025","kpiName":"Flux Consumption","uom":"Kg per Ton","goodnessIndicator":null,"baseline":112.0,"commitment":105.0,"monthly":{"2025-12":115.0,"2026-01":127.0,"2026-02":120.0,"2026-03":122.0,"2026-04":128.0,"2026-05":119.0}},{"id":"kpi-119","department":"SMS-3","workstation":"EAF","leader":"Anupam Thakre","inceptionDate":"01.12.2025","kpiName":"Equipment Availability","uom":"%","goodnessIndicator":null,"baseline":0.96,"commitment":0.96,"monthly":{"2025-12":94.9,"2026-01":95.8,"2026-02":96.0,"2026-03":96.7,"2026-04":96.8,"2026-05":95.2}},{"id":"kpi-120","department":"SMS-3","workstation":"Billet Caster","leader":"Suresh Dhiman","inceptionDate":"01.12.2025","kpiName":"Zero Harm","uom":"Nos of incidents","goodnessIndicator":null,"baseline":0.0,"commitment":"Zero","monthly":{"2025-12":"Zero","2026-01":"Zero","2026-02":"Zero","2026-03":"Zero","2026-04":"Zero","2026-05":"Zero"}},{"id":"kpi-121","department":"SMS-3","workstation":"Billet Caster","leader":"Suresh Dhiman","inceptionDate":"01.12.2025","kpiName":"Strand Availability","uom":"%","goodnessIndicator":null,"baseline":98.0,"commitment":98.5,"monthly":{"2025-12":99.4,"2026-01":98.25,"2026-02":98.2,"2026-03":98.25,"2026-04":98.7,"2026-05":98.6}},{"id":"kpi-122","department":"SMS-3","workstation":"Billet Caster","leader":"Suresh Dhiman","inceptionDate":"01.12.2025","kpiName":"FTR","uom":"%","goodnessIndicator":null,"baseline":94.0,"commitment":94.5,"monthly":{"2025-12":96.5,"2026-01":97.0,"2026-02":97.3,"2026-03":97.43,"2026-04":97.81,"2026-05":97.3}},{"id":"kpi-123","department":"SMS-3","workstation":"Billet Caster","leader":"Suresh Dhiman","inceptionDate":"01.12.2025","kpiName":"Qualilty of Product","uom":"%","goodnessIndicator":null,"baseline":99.6,"commitment":99.7,"monthly":{"2025-12":99.98,"2026-01":99.96,"2026-02":99.97,"2026-03":99.97,"2026-04":99.8,"2026-05":99.9}},{"id":"kpi-124","department":"SMS-3","workstation":"Water Complex","leader":"Sanjiv Pandey","inceptionDate":"01.12.2025","kpiName":"Zero Harm","uom":"Nos of incidents","goodnessIndicator":null,"baseline":0.0,"commitment":0.0,"monthly":{"2025-12":"Zero","2026-01":"Zero","2026-02":"Zero","2026-03":"Zero","2026-04":"Zero","2026-05":"Zero"}},{"id":"kpi-125","department":"SMS-3","workstation":"Water Complex","leader":"Sanjiv Pandey","inceptionDate":"01.12.2025","kpiName":"Make up Water Consumption","uom":"m3/hr/day","goodnessIndicator":null,"baseline":145.0,"commitment":140.0,"monthly":{"2025-12":129.39,"2026-01":137.71,"2026-02":148.11,"2026-03":149.81,"2026-04":162.0,"2026-05":133.534}},{"id":"kpi-126","department":"SMS-3","workstation":"Water Complex","leader":"Sanjiv Pandey","inceptionDate":"01.12.2025","kpiName":"Equipment Availabitity","uom":"%","goodnessIndicator":null,"baseline":100.0,"commitment":100.0,"monthly":{"2025-12":100.0,"2026-01":100.0,"2026-02":100.0,"2026-03":100.0,"2026-04":100.0,"2026-05":100.0}},{"id":"kpi-127","department":"SMS-3","workstation":"Water Complex","leader":"Sanjiv Pandey","inceptionDate":"01.12.2025","kpiName":"PH","uom":"-","goodnessIndicator":null,"baseline":8.1,"commitment":"7.2-8.3","monthly":{"2025-12":8.6,"2026-01":8.5,"2026-02":8.5,"2026-03":8.6,"2026-04":8.5,"2026-05":8.7}},{"id":"kpi-128","department":"SMS-3","workstation":"Water Complex","leader":"Sanjiv Pandey","inceptionDate":"01.12.2025","kpiName":"Conductivity","uom":"µS/Cm","goodnessIndicator":null,"baseline":654.0,"commitment":"<1500","monthly":{"2025-12":851.0,"2026-01":1020.0,"2026-02":865.0,"2026-03":851.0,"2026-04":965.0,"2026-05":891.0}},{"id":"kpi-129","department":"SMS-3","workstation":"Water Complex","leader":"Sanjiv Pandey","inceptionDate":"01.12.2025","kpiName":"Turbidity","uom":"NTU","goodnessIndicator":null,"baseline":5.0,"commitment":"<10","monthly":{"2025-12":6.0,"2026-01":9.0,"2026-02":5.0,"2026-03":4.0,"2026-04":6.0,"2026-05":4.0}},{"id":"kpi-130","department":"SMS-3","workstation":"Water Complex","leader":"Sanjiv Pandey","inceptionDate":"01.12.2025","kpiName":"Total Hardness","uom":"PPM","goodnessIndicator":null,"baseline":8.0,"commitment":"<10","monthly":{"2025-12":10.0,"2026-01":12.0,"2026-02":10.0,"2026-03":10.0,"2026-04":8.0,"2026-05":8.0}},{"id":"kpi-131","department":"SMS-3","workstation":"Water Complex","leader":"Sanjiv Pandey","inceptionDate":"01.12.2025","kpiName":"TDS","uom":"PPM","goodnessIndicator":null,"baseline":634.0,"commitment":"<1000","monthly":{"2025-12":582.0,"2026-01":661.0,"2026-02":620.0,"2026-03":564.0,"2026-04":657.0,"2026-05":647.0}},{"id":"kpi-132","department":"SMS-3","workstation":"Water Complex","leader":"Sanjiv Pandey","inceptionDate":"01.12.2025","kpiName":"TSS","uom":"PPM","goodnessIndicator":null,"baseline":6.0,"commitment":"<10","monthly":{"2025-12":6.0,"2026-01":8.0,"2026-02":6.0,"2026-03":4.0,"2026-04":5.0,"2026-05":5.0}},{"id":"kpi-133","department":"SMS-3","workstation":"Water Complex","leader":"Sanjiv Pandey","inceptionDate":"01.12.2025","kpiName":"NITRITE","uom":"PPM","goodnessIndicator":null,"baseline":311.0,"commitment":"250-350","monthly":{"2025-12":301.0,"2026-01":306.0,"2026-02":291.0,"2026-03":262.0,"2026-04":307.0,"2026-05":297.0}},{"id":"kpi-134","department":"SMS-3","workstation":"LRF","leader":"Onkarnath","inceptionDate":"11.05.2026","kpiName":"Zero Harm","uom":"Nos of incidents","goodnessIndicator":null,"baseline":"Zero","commitment":"Zero","monthly":{}},{"id":"kpi-135","department":"SMS-3","workstation":"LRF","leader":"Onkarnath","inceptionDate":"11.05.2026","kpiName":"Electrode Consumption","uom":"Kg per Ton","goodnessIndicator":null,"baseline":0.65,"commitment":0.55,"monthly":{}},{"id":"kpi-136","department":"SMS-3","workstation":"LRF","leader":"Onkarnath","inceptionDate":"11.05.2026","kpiName":"Power Consumption","uom":"KWh per Ton","goodnessIndicator":null,"baseline":65.0,"commitment":65.0,"monthly":{}},{"id":"kpi-137","department":"SMS-3","workstation":"LRF","leader":"Onkarnath","inceptionDate":"11.05.2026","kpiName":"Flux Consumption","uom":"Kg per Ton","goodnessIndicator":null,"baseline":null,"commitment":null,"monthly":{}},{"id":"kpi-138","department":"SMS-3","workstation":"LRF","leader":"Onkarnath","inceptionDate":"11.05.2026","kpiName":"Equipment Availability","uom":"%","goodnessIndicator":null,"baseline":1.0,"commitment":1.0,"monthly":{}},{"id":"kpi-139","department":"SMS-3","workstation":"Combi Caster","leader":"Suresh Dhiman","inceptionDate":"11.05.2026","kpiName":"Zero Harm","uom":"Nos of incidents","goodnessIndicator":null,"baseline":null,"commitment":"Zero","monthly":{}},{"id":"kpi-140","department":"SMS-3","workstation":"Combi Caster","leader":"Suresh Dhiman","inceptionDate":"11.05.2026","kpiName":"Strand Availability","uom":"%","goodnessIndicator":null,"baseline":null,"commitment":99.0,"monthly":{}},{"id":"kpi-141","department":"SMS-3","workstation":"Combi Caster","leader":"Suresh Dhiman","inceptionDate":"11.05.2026","kpiName":"FTR","uom":"%","goodnessIndicator":null,"baseline":null,"commitment":95.0,"monthly":{}},{"id":"kpi-142","department":"SMS-3","workstation":"Combi Caster","leader":"Suresh Dhiman","inceptionDate":"11.05.2026","kpiName":"Qualilty of Product","uom":"%","goodnessIndicator":null,"baseline":null,"commitment":99.75,"monthly":{"2026-05":99.74}},{"id":"kpi-143","department":"RMH-1","workstation":"WT-1","leader":"Anand Dubey","inceptionDate":null,"kpiName":"Zero Harm","uom":"Nos","goodnessIndicator":0.0,"baseline":0.0,"commitment":0.0,"monthly":{"2025-04":0.0,"2025-12":0.0,"2026-01":0.0,"2026-02":0.0,"2026-03":0.0,"2026-04":0.0,"2026-05":0.0}},{"id":"kpi-144","department":"RMH-1","workstation":"WT-1","leader":"Anand Dubey","inceptionDate":null,"kpiName":"Wagon tippler availability >90%","uom":"%","goodnessIndicator":">90","baseline":"<80","commitment":">90","monthly":{"2025-04":">90","2025-12":80.0,"2026-01":80.0,"2026-02":80.0,"2026-03":80.0,"2026-04":80.0,"2026-05":80.0}},{"id":"kpi-145","department":"RMH-1","workstation":"WT-1","leader":"Anand Dubey","inceptionDate":null,"kpiName":"Unloading Time of 3.4 Mintus/Wagon","uom":"Minutes","goodnessIndicator":3.4,"baseline":3.4,"commitment":3.4,"monthly":{"2025-04":3.4,"2025-12":3.4,"2026-01":3.4,"2026-02":3.4,"2026-03":3.4,"2026-04":3.4,"2026-05":3.4}},{"id":"kpi-146","department":"RMH-1","workstation":"WT-1","leader":"Anand Dubey","inceptionDate":null,"kpiName":"Unloading Wagon 16box/ hr","uom":"Nos","goodnessIndicator":15.0,"baseline":16.0,"commitment":15.0,"monthly":{"2025-04":15.0,"2025-12":16.0,"2026-01":16.0,"2026-02":16.0,"2026-03":16.0,"2026-04":16.0,"2026-05":16.0}},{"id":"kpi-147","department":"RMH-1","workstation":"WT-1","leader":"Anand Dubey","inceptionDate":null,"kpiName":"Zero Contamination (mixing)","uom":"Nos","goodnessIndicator":0.0,"baseline":0.0,"commitment":0.0,"monthly":{"2025-04":0.0,"2025-12":0.0,"2026-01":0.0,"2026-02":0.0,"2026-03":0.0,"2026-04":0.0,"2026-05":0.0}},{"id":"kpi-148","department":"RMH-1","workstation":"WT-2","leader":"Rishikesh Thawait","inceptionDate":null,"kpiName":"Zero Harm","uom":"Nos","goodnessIndicator":0.0,"baseline":0.0,"commitment":0.0,"monthly":{"2025-04":0.0,"2025-12":0.0,"2026-01":0.0,"2026-02":0.0,"2026-03":0.0,"2026-04":0.0,"2026-05":0.0}},{"id":"kpi-149","department":"RMH-1","workstation":"WT-2","leader":"Rishikesh Thawait","inceptionDate":null,"kpiName":"Wagon tippler availability >90%","uom":"%","goodnessIndicator":">90","baseline":"<85","commitment":">90","monthly":{"2025-04":">90","2025-12":85.0,"2026-01":85.0,"2026-02":85.0,"2026-03":87.0,"2026-04":87.0,"2026-05":88.0}},{"id":"kpi-150","department":"RMH-1","workstation":"WT-2","leader":"Rishikesh Thawait","inceptionDate":null,"kpiName":"Unloading Time of 3.4 Mintus/Wagon","uom":"Minutes","goodnessIndicator":3.4,"baseline":4.0,"commitment":3.4,"monthly":{"2025-04":4.0,"2025-12":4.0,"2026-01":4.0,"2026-02":4.0,"2026-03":4.0,"2026-04":4.0,"2026-05":4.0}},{"id":"kpi-151","department":"RMH-1","workstation":"WT-2","leader":"Rishikesh Thawait","inceptionDate":null,"kpiName":"Unloading Wagon 16box/ hr","uom":"Nos","goodnessIndicator":16.0,"baseline":14.0,"commitment":16.0,"monthly":{"2025-04":14.0,"2025-12":14.0,"2026-01":14.0,"2026-02":14.0,"2026-03":14.0,"2026-04":14.0,"2026-05":14.0}},{"id":"kpi-152","department":"RMH-1","workstation":"WT-2","leader":"Rishikesh Thawait","inceptionDate":null,"kpiName":"Zero Contamination (mixing)","uom":"Nos","goodnessIndicator":0.0,"baseline":0.0,"commitment":0.0,"monthly":{"2025-04":0.0,"2025-12":0.0,"2026-01":0.0,"2026-02":0.0,"2026-03":0.0,"2026-04":0.0,"2026-05":0.0}},{"id":"kpi-153","department":"RMH-1","workstation":"WT-3","leader":"Abhishek Bhol","inceptionDate":null,"kpiName":"Zero Harm","uom":"Nos","goodnessIndicator":0.0,"baseline":0.0,"commitment":0.0,"monthly":{"2025-04":0.0,"2025-12":0.0,"2026-01":0.0,"2026-02":0.0,"2026-03":0.0,"2026-04":0.0,"2026-05":0.0}},{"id":"kpi-154","department":"RMH-1","workstation":"WT-3","leader":"Abhishek Bhol","inceptionDate":null,"kpiName":"Wagon tippler availability >90%","uom":"%","goodnessIndicator":">90","baseline":"<82","commitment":">90","monthly":{"2025-04":85.0,"2025-12":82.0,"2026-01":82.0,"2026-02":82.0,"2026-03":84.0,"2026-04":84.0,"2026-05":84.0}},{"id":"kpi-155","department":"RMH-1","workstation":"WT-3","leader":"Abhishek Bhol","inceptionDate":null,"kpiName":"Unloading Time of 3.4 Mintus/Wagon","uom":"Minutes","goodnessIndicator":3.4,"baseline":4.0,"commitment":3.4,"monthly":{"2025-04":3.5,"2025-12":4.0,"2026-01":4.0,"2026-02":4.0,"2026-03":4.0,"2026-04":4.0,"2026-05":4.0}},{"id":"kpi-156","department":"RMH-1","workstation":"WT-3","leader":"Abhishek Bhol","inceptionDate":null,"kpiName":"Unloading Wagon 16box/ hr","uom":"Nos","goodnessIndicator":16.0,"baseline":15.0,"commitment":16.0,"monthly":{"2025-04":15.0,"2025-12":16.0,"2026-01":16.0,"2026-02":16.0,"2026-03":16.0,"2026-04":16.0,"2026-05":16.0}},{"id":"kpi-157","department":"RMH-1","workstation":"WT-3","leader":"Abhishek Bhol","inceptionDate":null,"kpiName":"Zero Contamination (mixing)","uom":"Nos","goodnessIndicator":0.0,"baseline":0.0,"commitment":0.0,"monthly":{"2025-04":0.0,"2025-12":0.0,"2026-01":0.0,"2026-02":0.0,"2026-03":0.0,"2026-04":0.0,"2026-05":0.0}},{"id":"kpi-158","department":"RMH-1","workstation":"BC-2 (WT-1)","leader":"Anand Dubey","inceptionDate":null,"kpiName":"Zero Harm","uom":"Nos","goodnessIndicator":0.0,"baseline":0.0,"commitment":0.0,"monthly":{"2025-04":0.0,"2025-12":0.0,"2026-01":0.0,"2026-02":0.0,"2026-03":0.0,"2026-04":0.0,"2026-05":0.0}},{"id":"kpi-159","department":"RMH-1","workstation":"BC-2 (WT-1)","leader":"Anand Dubey","inceptionDate":null,"kpiName":"BC-2 Conveyor Beltavailability >90%","uom":"%","goodnessIndicator":">90","baseline":"<85","commitment":">90","monthly":{"2025-04":">90","2025-12":85.0,"2026-01":85.0,"2026-02":85.0,"2026-03":85.0,"2026-04":85.0,"2026-05":85.0}},{"id":"kpi-160","department":"RMH-1","workstation":"BC-2 (WT-1)","leader":"Anand Dubey","inceptionDate":null,"kpiName":"Conveyor Belt Life>547","uom":"Days","goodnessIndicator":547.0,"baseline":365.0,"commitment":547.0,"monthly":{"2025-04":370.0,"2025-12":365.0,"2026-01":365.0,"2026-02":365.0,"2026-03":365.0,"2026-04":365.0,"2026-05":365.0}},{"id":"kpi-161","department":"RMH-1","workstation":"BC-2 (WT-1)","leader":"Anand Dubey","inceptionDate":null,"kpiName":"Zero Contamination (mixing)","uom":"Nos","goodnessIndicator":0.0,"baseline":0.0,"commitment":0.0,"monthly":{"2025-04":0.0,"2025-12":0.0,"2026-01":0.0,"2026-02":0.0,"2026-03":0.0,"2026-04":0.0,"2026-05":0.0}},{"id":"kpi-162","department":"RMH-3","workstation":"Flux Route","leader":"Prabhat Jha","inceptionDate":"2026-12-25","kpiName":"ZERO Harm","uom":"Nos.","goodnessIndicator":null,"baseline":0.0,"commitment":0.0,"monthly":{"2025-04":0.0,"2025-05":0.0,"2025-06":0.0,"2025-07":0.0,"2025-08":0.0,"2025-09":0.0,"2025-10":0.0,"2025-11":0.0,"2025-12":0.0,"2026-01":0.0,"2026-02":0.0,"2026-03":0.0,"2026-04":0.0}},{"id":"kpi-163","department":"RMH-3","workstation":"Flux Route","leader":"Prabhat Jha","inceptionDate":"2026-12-25","kpiName":"Belt life >3month","uom":"months","goodnessIndicator":null,"baseline":3.0,"commitment":3.5,"monthly":{"2025-04":3.0,"2025-05":3.0,"2025-06":3.0,"2025-07":3.0,"2025-08":3.0,"2025-09":3.0,"2025-10":3.0,"2025-11":3.0,"2025-12":3.0,"2026-01":3.0,"2026-02":3.0,"2026-03":3.0,"2026-04":3.0}},{"id":"kpi-164","department":"RMH-3","workstation":"Flux Route","leader":"Prabhat Jha","inceptionDate":"2026-12-25","kpiName":"Equipment availability >90%","uom":"%","goodnessIndicator":null,"baseline":82.0,"commitment":85.0,"monthly":{"2025-04":86.0,"2025-05":88.0,"2025-06":86.0,"2025-07":79.0,"2025-08":81.0,"2025-09":70.0,"2025-10":79.0,"2025-11":86.0,"2025-12":83.0,"2026-01":78.0,"2026-02":85.0,"2026-03":86.0,"2026-04":86.0}},{"id":"kpi-165","department":"RMH-3","workstation":"Flux Route","leader":"Prabhat Jha","inceptionDate":"2026-12-25","kpiName":"Zero Contamination","uom":"Nos.","goodnessIndicator":null,"baseline":0.0,"commitment":0.0,"monthly":{"2025-04":0.0,"2025-05":0.0,"2025-06":0.0,"2025-07":0.0,"2025-08":0.0,"2025-09":0.0,"2025-10":0.0,"2025-11":0.0,"2025-12":0.0,"2026-01":0.0,"2026-02":0.0,"2026-03":0.0,"2026-04":0.0}},{"id":"kpi-166","department":"RMH-3","workstation":"Flux Route","leader":"Prabhat Jha","inceptionDate":"2026-12-25","kpiName":"Crushing Index (-3mm) >=90 %","uom":"%","goodnessIndicator":null,"baseline":90.0,"commitment":"91 to 93","monthly":{"2025-04":90.95,"2025-05":90.82,"2025-06":91.245,"2025-07":91.09,"2025-08":90.86,"2025-09":90.98,"2025-10":90.555,"2025-11":91.465,"2025-12":90.94,"2026-01":91.66,"2026-02":90.99,"2026-03":91.125,"2026-04":91.545}},{"id":"kpi-167","department":"RMH-3","workstation":"Blast Furnace-2 Route","leader":"Gurdeep Singh","inceptionDate":"2026-12-25","kpiName":"ZERO Harm","uom":"Nos.","goodnessIndicator":null,"baseline":0.0,"commitment":0.0,"monthly":{"2025-04":0.0,"2025-05":0.0,"2025-06":0.0,"2025-07":0.0,"2025-08":0.0,"2025-09":0.0,"2025-10":0.0,"2025-11":0.0,"2025-12":0.0,"2026-01":0.0,"2026-02":0.0,"2026-03":0.0,"2026-04":0.0}},{"id":"kpi-168","department":"RMH-3","workstation":"Blast Furnace-2 Route","leader":"Gurdeep Singh","inceptionDate":"2026-12-25","kpiName":"Zero Contamination","uom":"Nos.","goodnessIndicator":null,"baseline":0.0,"commitment":0.0,"monthly":{"2025-04":0.0,"2025-05":0.0,"2025-06":0.0,"2025-07":0.0,"2025-08":0.0,"2025-09":0.0,"2025-10":0.0,"2025-11":0.0,"2025-12":0.0,"2026-01":0.0,"2026-02":0.0,"2026-03":0.0,"2026-04":0.0}},{"id":"kpi-169","department":"RMH-3","workstation":"Blast Furnace-2 Route","leader":"Gurdeep Singh","inceptionDate":"2026-12-25","kpiName":"changeover time <35 minutes","uom":"minutes","goodnessIndicator":null,"baseline":35.0,"commitment":10.0,"monthly":{"2025-04":20.0,"2025-05":20.0,"2025-06":25.0,"2025-07":30.0,"2025-08":35.0,"2025-09":35.0,"2025-10":35.0,"2025-11":25.0,"2025-12":25.0,"2026-01":20.0,"2026-02":20.0,"2026-03":20.0,"2026-04":20.0}},{"id":"kpi-170","department":"RMH-3","workstation":"Blast Furnace-2 Route","leader":"Gurdeep Singh","inceptionDate":"2026-12-25","kpiName":"Equipment availability >90%","uom":"%","goodnessIndicator":null,"baseline":94.0,"commitment":94.0,"monthly":{"2025-04":94.2,"2025-05":94.2,"2025-06":94.2,"2025-07":94.7,"2025-08":94.8,"2025-09":94.2,"2025-10":94.4,"2025-11":94.2,"2025-12":94.7,"2026-01":94.2,"2026-02":94.0,"2026-03":94.7,"2026-04":94.6}},{"id":"kpi-171","department":"RMH-3","workstation":"Alternate Feeding Route","leader":"PS Ayach","inceptionDate":"2026-12-25","kpiName":"ZERO Harm","uom":"Nos.","goodnessIndicator":null,"baseline":0.0,"commitment":0.0,"monthly":{"2025-04":0.0,"2025-05":0.0,"2025-06":0.0,"2025-07":0.0,"2025-08":0.0,"2025-09":0.0,"2025-10":0.0,"2025-11":0.0,"2025-12":0.0,"2026-01":0.0,"2026-02":0.0,"2026-03":0.0,"2026-04":0.0}},{"id":"kpi-172","department":"RMH-3","workstation":"Alternate Feeding Route","leader":"PS Ayach","inceptionDate":"2026-12-25","kpiName":"Zero Contamination","uom":"Nos.","goodnessIndicator":null,"baseline":0.0,"commitment":0.0,"monthly":{"2025-04":0.0,"2025-05":0.0,"2025-06":0.0,"2025-07":0.0,"2025-08":0.0,"2025-09":0.0,"2025-10":0.0,"2025-11":0.0,"2025-12":0.0,"2026-01":0.0,"2026-02":0.0,"2026-03":0.0,"2026-04":0.0}},{"id":"kpi-173","department":"RMH-3","workstation":"Alternate Feeding Route","leader":"PS Ayach","inceptionDate":"2026-12-25","kpiName":"Dust emission <60mg/cu.mtr","uom":"mg/cu.mtr","goodnessIndicator":null,"baseline":">1000","commitment":"<60","monthly":{"2025-12":">1000","2026-01":">1000","2026-02":">1000","2026-03":">1000","2026-04":"<60"}},{"id":"kpi-174","department":"RMH-3","workstation":"Alternate Feeding Route","leader":"PS Ayach","inceptionDate":"2026-12-25","kpiName":"Equipment availability >90%","uom":"%","goodnessIndicator":null,"baseline":90.0,"commitment":95.0,"monthly":{"2025-12":100.0,"2026-01":100.0,"2026-02":100.0,"2026-03":100.0,"2026-04":100.0}}];

/* ============================================================================
   DEPARTMENT METADATA
   ============================================================================ */
let DEPARTMENT_IDS = ["PlateMill", "Raipur", "SPM", "Rail Mill", "BF-2", "BF-1", "SMS-2", "SMS-3", "RMH-1", "RMH-3"];

const DEPT_META = {
  PlateMill: { name: "Plate Mill", short: "Plate Mill", icon: Layers, accent: "orange" },
  Raipur: { name: "Raipur Workshop", short: "Raipur", icon: Wrench, accent: "sky" },
  SPM: { name: "SPM (Special Profile Mill)", short: "SPM", icon: Factory, accent: "indigo" },
  "Rail Mill": { name: "Rail Mill", short: "Rail Mill", icon: Hammer, accent: "amber" },
  "BF-2": { name: "Blast Furnace – 2", short: "BF-2", icon: Flame, accent: "red" },
  "BF-1": { name: "Blast Furnace – 1", short: "BF-1", icon: Flame, accent: "rose" },
  "SMS-2": { name: "Steel Melting Shop – 2", short: "SMS-2", icon: FlaskConical, accent: "teal" },
  "SMS-3": { name: "Steel Melting Shop – 3", short: "SMS-3", icon: FlaskConical, accent: "emerald" },
  "RMH-1": { name: "Raw Material Handling – 1", short: "RMH-1", icon: Truck, accent: "violet" },
  "RMH-3": { name: "Raw Material Handling – 3", short: "RMH-3", icon: Truck, accent: "fuchsia" },
};

const ICON_MAP = { Layers, Wrench, Factory, Hammer, Flame, FlaskConical, Truck };

function loadDepartmentsRegistrySync() {
  try {
    const val = localStorage.getItem("ui:department-ids");
    if (val) {
      DEPARTMENT_IDS = JSON.parse(val);
      const metaVal = localStorage.getItem("ui:custom-dept-meta");
      if (metaVal) {
        const customs = JSON.parse(metaVal);
        Object.assign(DEPT_META, customs);
      }
    }
  } catch (e) {}
}
loadDepartmentsRegistrySync();

const ACCENT_HEX = {
  orange: "#ea580c", sky: "#0284c7", indigo: "#4f46e5", amber: "#d97706", red: "#dc2626",
  rose: "#e11d48", teal: "#0d9488", emerald: "#059669", violet: "#7c3aed", fuchsia: "#c026d3",
};

const ACCENT_CLASSES = {
  orange: { bg: "bg-orange-500", text: "text-orange-600", ring: "ring-orange-500", soft: "bg-orange-50", border: "border-orange-200", dot: "bg-orange-500" },
  sky: { bg: "bg-sky-500", text: "text-sky-600", ring: "ring-sky-500", soft: "bg-sky-50", border: "border-sky-200", dot: "bg-sky-500" },
  indigo: { bg: "bg-indigo-500", text: "text-indigo-600", ring: "ring-indigo-500", soft: "bg-indigo-50", border: "border-indigo-200", dot: "bg-indigo-500" },
  amber: { bg: "bg-amber-500", text: "text-amber-600", ring: "ring-amber-500", soft: "bg-amber-50", border: "border-amber-200", dot: "bg-amber-500" },
  red: { bg: "bg-red-500", text: "text-red-600", ring: "ring-red-500", soft: "bg-red-50", border: "border-red-200", dot: "bg-red-500" },
  rose: { bg: "bg-rose-500", text: "text-rose-600", ring: "ring-rose-500", soft: "bg-rose-50", border: "border-rose-200", dot: "bg-rose-500" },
  teal: { bg: "bg-teal-500", text: "text-teal-600", ring: "ring-teal-500", soft: "bg-teal-50", border: "border-teal-200", dot: "bg-teal-500" },
  emerald: { bg: "bg-emerald-500", text: "text-emerald-600", ring: "ring-emerald-500", soft: "bg-emerald-50", border: "border-emerald-200", dot: "bg-emerald-500" },
  violet: { bg: "bg-violet-500", text: "text-violet-600", ring: "ring-violet-500", soft: "bg-violet-50", border: "border-violet-200", dot: "bg-violet-500" },
  fuchsia: { bg: "bg-fuchsia-500", text: "text-fuchsia-600", ring: "ring-fuchsia-500", soft: "bg-fuchsia-50", border: "border-fuchsia-200", dot: "bg-fuchsia-500" },
};

/* ============================================================================
   MONTH ORDER & HELPER ENGINE
   ============================================================================ */
function getSortedMonthsSync(months) {
  try {
    const val = localStorage.getItem("ui:month-order");
    if (val) {
      const customOrder = JSON.parse(val);
      return [...months].sort((a, b) => {
        const idxA = customOrder.indexOf(a);
        const idxB = customOrder.indexOf(b);
        if (idxA !== -1 && idxB !== -1) return idxA - idxB;
        if (idxA !== -1) return -1;
        if (idxB !== -1) return 1;
        return a.localeCompare(b);
      });
    }
  } catch (e) {}
  return [...months].sort();
}



/* ============================================================================
   PARSING / STATUS ENGINE
   ============================================================================ */
function parseNumeric(raw) {
  if (raw === null || raw === undefined) return { num: null, qualifier: null };
  if (typeof raw === "number") return { num: raw, qualifier: null };
  let s = String(raw).trim();
  if (!s) return { num: null, qualifier: null };
  const lower = s.toLowerCase();
  if (lower === "zero") return { num: 0, qualifier: null };
  if (["nil", "na", "n/a", "-"].includes(lower)) return { num: null, qualifier: null };
  let qualifier = null;
  if (s.startsWith(">") || s.startsWith("≥")) { qualifier = ">"; s = s.slice(1); }
  else if (s.startsWith("<") || s.startsWith("≤")) { qualifier = "<"; s = s.slice(1); }
  const rangeMatch = s.match(/(-?\d+\.?\d*)\s*(?:-|to)\s*(-?\d+\.?\d*)/i);
  if (rangeMatch) {
    const a = parseFloat(rangeMatch[1]), b = parseFloat(rangeMatch[2]);
    if (!isNaN(a) && !isNaN(b)) return { num: (a + b) / 2, qualifier };
  }
  const numMatch = s.match(/-?\d+\.?\d*/);
  if (numMatch) {
    const v = parseFloat(numMatch[0]);
    if (!isNaN(v)) return { num: v, qualifier };
  }
  return { num: null, qualifier };
}

function median(arr) {
  if (!arr.length) return null;
  const s = [...arr].sort((a, b) => a - b);
  const mid = Math.floor(s.length / 2);
  return s.length % 2 ? s[mid] : (s[mid - 1] + s[mid]) / 2;
}

const LOWER_BETTER_KEYWORDS = ["breakdown", "rejection", "rework", "consumption", "delay", "leakage", "contamination", "tat", "turnaround", "changeover", "downtime", "absenteeism", "dust emission", "harm", "incident", "lti", "first-aid", "first aid", "diversion", "spillage", "damage", "complaint", "defect", "scrap", "waste", "idle", "stoppage", "vibration", "unloading time", "section change time", "vessel changeover", "runner preparation"];
const HIGHER_BETTER_KEYWORDS = ["availability", "production", "utilization", "oee", "dispatch", "otif", "quality", "ftr", "uptime", "output", "efficiency", "life", "grinding rate", "crushing index", "hot charging", "strand availability", "cutting", "structural integrity", "functionality"];

function inferDirection(kpi) {
  const name = (kpi.kpiName || "").toLowerCase();
  if (/[<≤]\s*\d/.test(name) || /\b(max|maximum)\b/.test(name)) return "lower";
  if (/[>≥]\s*\d/.test(name) || /\b(min|minimum)\b/.test(name)) return "higher";
  if (LOWER_BETTER_KEYWORDS.some((k) => name.includes(k))) return "lower";
  if (HIGHER_BETTER_KEYWORDS.some((k) => name.includes(k))) return "higher";
  const b = parseNumeric(kpi.baseline).num, c = parseNumeric(kpi.commitment).num;
  if (b !== null && c !== null && b !== c) return c > b ? "higher" : "lower";
  return "unknown";
}

function monthKeysSorted(monthly) {
  return getSortedMonthsSync(Object.keys(monthly || {}));
}

function computeStatus(kpi, monthOverride) {
  const months = monthKeysSorted(kpi.monthly);
  if (!months.length) return { status: "nodata", latest: null, latestMonth: null, target: null, direction: null };
  
  let latestMonth = monthOverride;
  let latestParsed = null;
  
  if (!latestMonth) {
    for (let i = months.length - 1; i >= 0; i--) {
      const val = kpi.monthly[months[i]];
      // Skip empty strings
      if (val === "" || val === undefined) continue;
      const p = parseNumeric(val);
      if (p.num !== null) {
        latestMonth = months[i];
        latestParsed = p;
        break;
      }
    }
  } else {
    latestParsed = parseNumeric(kpi.monthly[latestMonth]);
  }

  if (!latestMonth || !latestParsed || latestParsed.num === null) {
    return { status: "nodata", latest: null, latestMonth: monthOverride || months[months.length - 1], target: null, direction: null };
  }

  let targetParsed = parseNumeric(kpi.commitment);
  if (targetParsed.num === null) targetParsed = parseNumeric(kpi.baseline);
  const direction = inferDirection(kpi);

  if (targetParsed.num === null) {
    return { status: "neutral", latest: latestParsed.num, latestMonth, target: null, direction };
  }

  const allVals = months.map((m) => parseNumeric(kpi.monthly[m]).num).filter((v) => v !== null);
  const med = median(allVals);
  let targetNum = targetParsed.num;
  if (med !== null) {
    if (med > 3 && targetNum <= 1.5 && targetNum >= -1.5) targetNum = targetNum * 100;
    else if (med <= 1.5 && med >= -1.5 && targetNum > 3) targetNum = targetNum / 100;
  }

  if (direction === "unknown") {
    return { status: "neutral", latest: latestParsed.num, latestMonth, target: targetNum, direction };
  }

  const tolFloor = med !== null && Math.abs(med) <= 1.5 ? 0.02 : 0.5;
  const tolerance = Math.max(Math.abs(targetNum) * 0.08, tolFloor);
  let status;
  if (direction === "higher") {
    status = latestParsed.num >= targetNum ? "green" : latestParsed.num >= targetNum - tolerance * 2.5 ? "amber" : "red";
  } else if (direction === "lower") {
    status = latestParsed.num <= targetNum ? "green" : latestParsed.num <= targetNum + tolerance * 2.5 ? "amber" : "red";
  } else {
    status = Math.abs(latestParsed.num - targetNum) <= tolerance ? "green" : "red";
  }
  return { status, latest: latestParsed.num, latestMonth, target: targetNum, direction };
}

function computeTrend(kpi) {
  const months = monthKeysSorted(kpi.monthly);
  if (months.length < 2) return "flat";
  const last = parseNumeric(kpi.monthly[months[months.length - 1]]).num;
  const prev = parseNumeric(kpi.monthly[months[months.length - 2]]).num;
  if (last === null || prev === null || last === prev) return "flat";
  return last > prev ? "up" : "down";
}

function allMonthsAcross(allData) {
  const set = new Set();
  DEPARTMENT_IDS.forEach((d) => (allData[d] || []).forEach((k) => Object.keys(k.monthly || {}).forEach((m) => set.add(m))));
  return getSortedMonthsSync(Array.from(set));
}

function plantHealthHistory(allData, monthsWindow) {
  const months = allMonthsAcross(allData).slice(-monthsWindow);
  return months.map((m) => {
    let green = 0, evaluated = 0;
    DEPARTMENT_IDS.forEach((d) => {
      (allData[d] || []).forEach((k) => {
        const s = computeStatus(k, m).status;
        if (s === "green" || s === "amber" || s === "red") {
          evaluated++;
          if (s === "green") green++;
        }
      });
    });
    return { month: m, label: monthLabel(m), pct: evaluated ? Math.round((green / evaluated) * 100) : null, evaluated };
  });
}

function deptHealthHistory(kpis, monthsWindow) {
  const set = new Set();
  kpis.forEach((k) => Object.keys(k.monthly || {}).forEach((m) => set.add(m)));
  const months = Array.from(set).sort().slice(-monthsWindow);
  return months.map((m) => {
    let green = 0, evaluated = 0;
    kpis.forEach((k) => {
      const s = computeStatus(k, m).status;
      if (s === "green" || s === "amber" || s === "red") {
        evaluated++;
        if (s === "green") green++;
      }
    });
    return { month: m, label: monthLabel(m), pct: evaluated ? Math.round((green / evaluated) * 100) : null, evaluated };
  });
}

/* Smart-search variant: health history for an arbitrary KPI subset */
function filteredHealthHistory(kpiList, n) {
  const set = new Set();
  kpiList.forEach((k) => Object.keys(k.monthly || {}).forEach((m) => set.add(m)));
  const months = Array.from(set).sort().slice(-n);
  return months.map((m) => {
    let green = 0, evaluated = 0;
    kpiList.forEach((k) => {
      const s = computeStatus(k, m).status;
      if (s === "green" || s === "amber" || s === "red") { evaluated++; if (s === "green") green++; }
    });
    return { month: m, label: monthLabel(m), pct: evaluated ? Math.round((green / evaluated) * 100) : null };
  });
}

function tierColor(pct) {
  if (pct === null || pct === undefined) return "#cbd5e1";
  return pct >= 80 ? "#10b981" : pct >= 50 ? "#f59e0b" : "#ef4444";
}

function truncateLabel(s, n) {
  if (!s) return s;
  return s.length > n ? s.slice(0, n - 1) + "…" : s;
}

/* ============================================================================
   FORMATTING HELPERS
   ============================================================================ */
const MONTH_NAMES = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];
function monthLabel(m) {
  if (!m) return "—";
  const [y, mo] = m.split("-");
  return `${MONTH_NAMES[parseInt(mo, 10) - 1]} '${y.slice(2)}`;
}
function currentMonthStr() {
  const d = new Date();
  return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}`;
}
function addMonths(monthStr, n) {
  const [y, m] = monthStr.split("-").map(Number);
  const d = new Date(y, m - 1 + n, 1);
  return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}`;
}
function fmtVal(v) {
  if (v === null || v === undefined || v === "") return "—";
  if (typeof v === "number") return Number.isInteger(v) ? String(v) : v.toFixed(2).replace(/\.00$/, "");
  return String(v);
}
function downloadCSV(filename, headerRow, rows) {
  const esc = (c) => `"${String(c ?? "").replace(/"/g, '""')}"`;
  const csv = [headerRow, ...rows].map((r) => r.map(esc).join(",")).join("\r\n");
  const blob = new Blob(["\ufeff" + csv], { type: "text/csv;charset=utf-8;" });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url; a.download = filename; document.body.appendChild(a); a.click();
  document.body.removeChild(a); URL.revokeObjectURL(url);
}

function exportExcelReport(allData) {
  const wb = XLSX.utils.book_new();

  // Summary sheet
  const summaryRows = [["Department", "Health %", "On Track", "Watch", "Off Track", "No Data", "Leaders"]];
  DEPARTMENT_IDS.forEach((id) => {
    const kpis = allData[id] || [];
    const c = { green: 0, amber: 0, red: 0, neutral: 0, nodata: 0 };
    kpis.forEach((k) => { const s = computeStatus(k)?.status; if (s && c[s] !== undefined) c[s]++; else c.nodata++; });
    const tracked = c.green + c.amber + c.red;
    const health = tracked ? Math.round((c.green / tracked) * 100) : "";
    const leaders = Array.from(new Set(kpis.map((k) => k.leader).filter(Boolean))).join(", ");
    summaryRows.push([DEPT_META[id].name, health, c.green, c.amber, c.red, c.nodata + c.neutral, leaders]);
  });
  const summaryWs = XLSX.utils.aoa_to_sheet(summaryRows);
  summaryWs["!cols"] = [{ wch: 26 }, { wch: 10 }, { wch: 10 }, { wch: 8 }, { wch: 10 }, { wch: 9 }, { wch: 40 }];
  XLSX.utils.book_append_sheet(wb, summaryWs, "Summary");

  // One sheet per department, with full monthly history + computed status
  DEPARTMENT_IDS.forEach((id) => {
    const kpis = allData[id] || [];
    const monthSet = new Set();
    kpis.forEach((k) => Object.keys(k.monthly || {}).forEach((m) => monthSet.add(m)));
    const months = Array.from(monthSet).sort();
    const header = ["Workstation", "Leader", "KPI", "UoM", "Baseline", "Commitment", ...months.map(monthLabel), "Latest Status"];
    const rows = kpis.map((k) => {
      const s = computeStatus(k);
      return [
        k.workstation, k.leader, k.kpiName, k.uom, fmtVal(k.baseline), fmtVal(k.commitment),
        ...months.map((m) => fmtVal(k.monthly[m])), STATUS_STYLES[s.status].label,
      ];
    });
    const ws = XLSX.utils.aoa_to_sheet([header, ...rows]);
    ws["!cols"] = [{ wch: 18 }, { wch: 16 }, { wch: 34 }, { wch: 8 }, { wch: 10 }, { wch: 10 }, ...months.map(() => ({ wch: 9 })), { wch: 12 }];
    const sheetName = DEPT_META[id].short.slice(0, 31);
    XLSX.utils.book_append_sheet(wb, ws, sheetName);
  });

  XLSX.writeFile(wb, `JindalOneView_Full_Report_${currentMonthStr()}.xlsx`);
}

/* ============================================================================
   STORAGE LAYER
   ============================================================================ */
async function loadDepartment(deptId) {
  try {
    const res = await window.storage.get(`dept:${deptId}`, true);
    if (res && res.value) return JSON.parse(res.value);
  } catch (e) { /* not found yet, fall through to seed */ }
  return SEED_DATA.filter((k) => k.department === deptId);
}
async function saveDepartment(deptId, data) {
  await window.storage.set(`dept:${deptId}`, JSON.stringify(data), true);
}

/* ============================================================================
   SMALL UI PRIMITIVES
   ============================================================================ */
const STATUS_STYLES = {
  green: { label: "On Track", dot: "bg-emerald-500", text: "text-emerald-700", bg: "bg-emerald-50", border: "border-emerald-200" },
  amber: { label: "Watch", dot: "bg-amber-500", text: "text-amber-700", bg: "bg-amber-50", border: "border-amber-200" },
  red: { label: "Off Track", dot: "bg-red-500", text: "text-red-700", bg: "bg-red-50", border: "border-red-200" },
  neutral: { label: "Tracking", dot: "bg-slate-400", text: "text-slate-600", bg: "bg-slate-50", border: "border-slate-200" },
  nodata: { label: "No Data", dot: "bg-slate-300", text: "text-slate-400", bg: "bg-slate-50", border: "border-slate-200" },
};

function StatusBadge({ status, compact }) {
  const s = STATUS_STYLES[status] || STATUS_STYLES.nodata;
  return (
    <span className={`inline-flex items-center gap-1.5 rounded-full border ${s.border} ${s.bg} px-2.5 py-1 text-xs font-semibold ${s.text} whitespace-nowrap`}>
      <span className={`h-1.5 w-1.5 rounded-full ${s.dot}`} />
      {!compact && s.label}
    </span>
  );
}

function TrendIcon({ trend }) {
  if (trend === "up") return <ArrowUpRight className="h-3.5 w-3.5 text-slate-500" />;
  if (trend === "down") return <ArrowDownRight className="h-3.5 w-3.5 text-slate-500" />;
  return <Minus className="h-3.5 w-3.5 text-slate-400" />;
}

function Sparkline({ kpi }) {
  const dark = useDark();
  const months = monthKeysSorted(kpi.monthly).slice(-8);
  const data = months.map((m) => ({ m, v: parseNumeric(kpi.monthly[m]).num }));
  if (data.filter((d) => d.v !== null).length < 2) {
    return <div className="h-9 w-24 flex items-center text-[10px] text-slate-300">no trend yet</div>;
  }
  return (
    <div className="h-9 w-24">
      <ResponsiveContainer width="100%" height="100%">
        <LineChart data={data}>
          <Line type="monotone" dataKey="v" stroke={dark ? "#94a3b8" : "#64748b"} strokeWidth={1.75} dot={false} isAnimationActive={false} />
        </LineChart>
      </ResponsiveContainer>
    </div>
  );
}

/* Industrial gauge — semi-circle dial styled like a furnace/pressure gauge */
function HealthGauge({ percent, size = 116, label }) {
  const dark = useDark();
  const p = percent === null ? 0 : Math.max(0, Math.min(100, percent));
  const r = size / 2 - 14;
  const cx = size / 2, cy = size / 2 + 2;
  const strokeW = Math.max(6, Math.round(size * 0.085));
  const fontSize = Math.max(13, Math.round(size * 0.185));
  const toXY = (deg, radius) => {
    const a = (deg * Math.PI) / 180;
    return { x: cx + radius * Math.cos(a), y: cy - radius * Math.sin(a) };
  };
  const startPt = toXY(180, r);
  const endPt = toXY(0, r);
  const fillDeg = 180 - (p / 100) * 180;
  const fillPt = toXY(fillDeg, r);
  const largeArc = 0;
  const bgPath = `M ${startPt.x} ${startPt.y} A ${r} ${r} 0 0 1 ${endPt.x} ${endPt.y}`;
  const fillPath = `M ${startPt.x} ${startPt.y} A ${r} ${r} 0 ${largeArc} 1 ${fillPt.x} ${fillPt.y}`;
  const color = percent === null ? (dark ? "#475569" : "#cbd5e1") : p >= 80 ? "#10b981" : p >= 50 ? "#f59e0b" : "#ef4444";
  const trackColor = dark ? "#1e293b" : "#e2e8f0";
  const textColor = dark ? "#f1f5f9" : "#1e293b";
  const ticks = [0, 25, 50, 75, 100].map((t) => {
    const deg = 180 - (t / 100) * 180;
    const inner = toXY(deg, r - 6);
    const outer = toXY(deg, r + 2);
    return { t, inner, outer };
  });
  return (
    <div className="flex flex-col items-center">
      <svg width={size} height={size / 2 + 22} viewBox={`0 0 ${size} ${size / 2 + 22}`}>
        <path d={bgPath} fill="none" stroke={trackColor} strokeWidth={strokeW} strokeLinecap="round" />
        {percent !== null && <path d={fillPath} fill="none" stroke={color} strokeWidth={strokeW} strokeLinecap="round" />}
        {ticks.map((tk, i) => (
          <line key={i} x1={tk.inner.x} y1={tk.inner.y} x2={tk.outer.x} y2={tk.outer.y} stroke={dark ? "#475569" : "#94a3b8"} strokeWidth={1.5} />
        ))}
        <text x={cx} y={cy - 6} textAnchor="middle" fontSize={fontSize} fontWeight="700" fill={textColor}>
          {percent === null ? "–" : `${Math.round(p)}%`}
        </text>
      </svg>
      {label && <div className="text-[11px] font-medium text-slate-500 -mt-1">{label}</div>}
    </div>
  );
}

/* ============================================================================
   FEATURE 3 — KPI COMMENTARY BOX (window.storage backed, shared=true)
   ============================================================================ */
function CommentaryBox({ kpiId, kpiName }) {
  const toast = useToast();
  const [text, setText] = useState("");
  const [loaded, setLoaded] = useState(false);
  const [saving, setSaving] = useState(false);
  useEffect(() => {
    (async () => {
      try { const r = await window.storage.get(`comment:${kpiId}`, true); if (r?.value) setText(r.value); }
      catch (_e) {}
      setLoaded(true);
    })();
  }, [kpiId]);
  const save = async () => {
    setSaving(true);
    try { await window.storage.set(`comment:${kpiId}`, text, true); toast("Commentary saved", "success"); }
    catch (_e) { toast("Save failed", "error"); }
    setSaving(false);
  };
  if (!loaded) return (
    <div className="mt-3 h-14 flex items-center justify-center text-slate-400 text-sm rounded-xl border border-slate-100">
      <Loader2 className="h-4 w-4 animate-spin mr-2" />Loading commentary…
    </div>
  );
  return (
    <div className="mt-3 bg-white rounded-xl border border-slate-200 p-4 shadow-sm">
      <div className="flex items-center gap-2 mb-2">
        <MessageSquare className="h-4 w-4 text-slate-400" />
        <span className="text-sm font-semibold text-slate-700">Corrective Action & Commentary</span>
        {text && <span className="text-[11px] bg-orange-100 text-orange-600 px-2 py-0.5 rounded-full font-semibold">Has Note</span>}
      </div>
      <textarea value={text} onChange={e => setText(e.target.value)} rows={3}
        placeholder={`Document root cause or corrective action for this KPI…\ne.g. "Bearing failure — replacement in progress, ETA July 15."`}
        className="w-full rounded-lg border border-slate-200 px-3 py-2 text-sm text-slate-700 resize-none focus:outline-none focus:ring-2 focus:ring-orange-400 leading-relaxed" />
      <div className="flex items-center justify-between mt-2">
        <span className="text-xs text-slate-400">{text.length} chars · Shared with all dashboard users</span>
        <button onClick={save} disabled={saving}
          className="inline-flex items-center gap-1.5 px-4 py-1.5 text-sm font-semibold bg-orange-600 text-white rounded-lg hover:bg-orange-700 disabled:opacity-60 shadow-sm">
          {saving ? <Loader2 className="h-4 w-4 animate-spin" /> : <Save className="h-4 w-4" />}
          Save Commentary
        </button>
      </div>
    </div>
  );
}

/* ============================================================================
   FEATURE 2 — WHAT-IF SCENARIO SIMULATOR
   ============================================================================ */
function ScenarioSimulator({ flat, baseHealth, onClose }) {
  const [simValues, setSimValues] = useState({});
  const simKpis = useMemo(() =>
    flat.filter(k => (k._s.status === "red" || k._s.status === "amber") && k._s.latest !== null && k._s.target !== null),
    [flat]);
  const simHealth = useMemo(() => {
    let g = 0, e = 0;
    flat.forEach(k => {
      const s = k._s.status;
      if (s === "green" || s === "amber" || s === "red") {
        e++;
        const sv = simValues[k.id];
        if (sv !== undefined) {
          const months = monthKeysSorted(k.monthly);
          const lm = months[months.length - 1] || currentMonthStr();
          if (computeStatus({ ...k, monthly: { ...k.monthly, [lm]: Number(sv) } }).status === "green") g++;
        } else { if (s === "green") g++; }
      }
    });
    return e ? Math.round((g / e) * 100) : null;
  }, [flat, simValues]);
  const delta = simHealth !== null && baseHealth !== null ? simHealth - baseHealth : 0;
  const nSim = Object.keys(simValues).length;
  return (
    <div className="rounded-xl border border-indigo-200 bg-white shadow-sm overflow-hidden no-print">
      <div className="flex items-center justify-between px-5 py-3 bg-indigo-700 text-white">
        <div className="flex items-center gap-2">
          <Target className="h-5 w-5 text-indigo-200" />
          <span className="font-bold text-sm">Target Strategy Simulator</span>
          <span className="text-indigo-300 text-xs hidden sm:inline">· Preview health if Off Track KPIs achieve their targets</span>
        </div>
        <div className="flex items-center gap-3">
          {nSim > 0 && <button onClick={() => setSimValues({})} className="flex items-center gap-1 text-xs text-indigo-200 hover:text-white"><RotateCcw className="h-3.5 w-3.5" />Reset ({nSim})</button>}
          <button onClick={onClose} className="p-1 rounded hover:bg-indigo-600"><X className="h-4 w-4" /></button>
        </div>
      </div>
      <div className="p-5 grid grid-cols-1 lg:grid-cols-3 gap-5">
        <div className="lg:col-span-2 space-y-3 max-h-80 overflow-y-auto pr-2">
          {simKpis.length === 0
            ? <div className="text-center py-8 text-slate-400 text-sm">All KPIs are on track — nothing to simulate!</div>
            : simKpis.slice(0, 20).map(k => {
              const dir = inferDirection(k);
              const cur = k._s.latest, tgt = k._s.target;
              const sv = simValues[k.id] !== undefined ? simValues[k.id] : cur;
              const range = Math.abs(tgt - cur) || 1;
              const min = dir === "lower" ? Math.max(0, tgt * 0.8) : Math.max(0, cur * 0.85);
              const max = dir === "lower" ? cur * 1.15 : tgt * 1.1;
              const step = Math.max(0.01, (max - min) / 200);
              const pct = dir === "lower"
                ? Math.max(0, Math.min(100, ((cur - sv) / (cur - tgt || 1)) * 100))
                : Math.max(0, Math.min(100, ((sv - cur) / (tgt - cur || 1)) * 100));
              const months = monthKeysSorted(k.monthly);
              const lm = months[months.length - 1] || currentMonthStr();
              const simSt = simValues[k.id] !== undefined
                ? computeStatus({ ...k, monthly: { ...k.monthly, [lm]: sv } }).status
                : k._s.status;
              return (
                <div key={k.id} className={`bg-white rounded-xl border p-3.5 shadow-sm ${simSt === "green" ? "border-emerald-200" : simSt === "amber" ? "border-amber-200" : "border-red-200"}`}>
                  <div className="flex items-start justify-between gap-2 mb-2">
                    <div className="min-w-0">
                      <div className="text-sm font-semibold text-slate-800 truncate">{truncateLabel(k.kpiName, 44)}</div>
                      <div className="text-xs text-slate-400">{DEPT_META[k.department]?.short} · {k.workstation}</div>
                    </div>
                    <StatusBadge status={simSt} compact />
                  </div>
                  <div className="flex items-center gap-2">
                    <span className="text-xs text-slate-400 w-14 text-right shrink-0">{dir === "lower" ? "↓" : "↑"}&nbsp;{fmtVal(tgt)}</span>
                    <div className="flex-1">
                      <input type="range" min={min} max={max} step={step} value={sv}
                        onChange={e => setSimValues(p => ({ ...p, [k.id]: parseFloat(e.target.value) }))}
                        className="w-full accent-indigo-600" />
                      <div className="flex justify-between text-[10px] text-slate-400 mt-0.5">
                        <span>{dir === "lower" ? "Better →" : "← Worse"}</span>
                        <span className="font-semibold text-slate-600">{fmtVal(Math.round(sv * 100) / 100)} {k.uom}</span>
                        <span>{dir === "lower" ? "← Worse" : "Better →"}</span>
                      </div>
                    </div>
                    <span className="text-xs text-slate-400 w-14 shrink-0">Now:&nbsp;{fmtVal(cur)}</span>
                  </div>
                  {pct > 0 && (
                    <div className="mt-2 flex items-center gap-2">
                      <div className="flex-1 h-1 bg-slate-100 rounded-full overflow-hidden">
                        <div className="h-full bg-indigo-500 rounded-full transition-all" style={{ width: `${Math.min(100, pct)}%` }} />
                      </div>
                      <span className="text-[11px] font-semibold text-indigo-600">{Math.round(pct)}% to target</span>
                    </div>
                  )}
                </div>
              );
            })}
          {simKpis.length > 20 && <p className="text-xs text-slate-400 text-center py-1">+ {simKpis.length - 20} more KPIs not shown</p>}
        </div>
        <div className="flex flex-col items-center justify-center gap-3 bg-gradient-to-br from-indigo-50 to-violet-50 rounded-xl border border-indigo-100 p-5 shadow-sm">
          <div className="text-sm font-bold text-slate-700">Simulated Health</div>
          <HealthGauge percent={simHealth} size={128} />
          {delta !== 0 && (
            <div className={`inline-flex items-center gap-1.5 px-3 py-1.5 rounded-full text-sm font-bold ${delta > 0 ? "bg-emerald-100 text-emerald-700" : "bg-red-100 text-red-700"}`}>
              {delta > 0 ? <ArrowUpRight className="h-4 w-4" /> : <ArrowDownRight className="h-4 w-4" />}
              {delta > 0 ? "+" : ""}{delta}% vs current
            </div>
          )}
          <div className="text-center">
            <div className="text-xs text-slate-400">Current health</div>
            <div className="text-2xl font-bold text-slate-500">{baseHealth ?? "–"}%</div>
          </div>
          {nSim === 0 && <p className="text-xs text-slate-400 italic text-center">Move a slider to preview potential improvements</p>}
        </div>
      </div>
    </div>
  );
}

/* ============================================================================
   FEATURE 4 — TPM / 5S ACTION PLAN TRACKER (window.storage backed)
   ============================================================================ */
const IMPACT_CFG = {
  Safety:       { bg: "bg-red-100",     text: "text-red-700",     border: "border-red-200"     },
  Productivity: { bg: "bg-blue-100",    text: "text-blue-700",    border: "border-blue-200"    },
  Yield:        { bg: "bg-emerald-100", text: "text-emerald-700", border: "border-emerald-200" },
  Quality:      { bg: "bg-purple-100",  text: "text-purple-700",  border: "border-purple-200"  },
  Maintenance:  { bg: "bg-orange-100",  text: "text-orange-700",  border: "border-orange-200"  },
};
const ACT_ST_CFG = {
  "Pending":     { bg: "bg-slate-100",   text: "text-slate-600",   dot: "bg-slate-400"    },
  "In Progress": { bg: "bg-amber-100",   text: "text-amber-700",   dot: "bg-amber-500"    },
  "Completed":   { bg: "bg-emerald-100", text: "text-emerald-700", dot: "bg-emerald-500"  },
};
function AddActionModal({ onAdd, onClose }) {
  const [task, setTask] = useState("");
  const [owner, setOwner] = useState("");
  const [dept, setDept] = useState(DEPARTMENT_IDS[0]);
  const [date, setDate] = useState("");
  const [status, setStatus] = useState("Pending");
  const [impact, setImpact] = useState("Productivity");
  const [notes, setNotes] = useState("");
  const submit = () => {
    if (!task.trim() || !owner.trim()) return;
    onAdd({ id: `action-${Date.now()}`, task: task.trim(), owner: owner.trim(), dept, targetDate: date, status, impact, notes: notes.trim(), createdAt: new Date().toISOString() });
  };
  return (
    <div className="fixed inset-0 bg-slate-900/50 backdrop-blur-sm flex items-center justify-center p-4 z-50" onClick={onClose}>
      <div className="bg-white rounded-2xl shadow-2xl w-full max-w-lg max-h-[88vh] overflow-y-auto" onClick={e => e.stopPropagation()}>
        <div className="p-6 space-y-4">
          <div className="flex items-center justify-between">
            <div className="flex items-center gap-2">
              <div className="h-8 w-8 rounded-lg bg-teal-600 flex items-center justify-center"><Award className="h-4 w-4 text-white" /></div>
              <h3 className="text-lg font-bold text-slate-800">Add Kaizen / 5S Action Item</h3>
            </div>
            <button onClick={onClose} className="p-1 rounded-lg hover:bg-slate-100"><X className="h-4 w-4 text-slate-400" /></button>
          </div>
          <div className="space-y-3">
            <div>
              <label className="block text-xs font-semibold text-slate-600 mb-1">Task Description *</label>
              <textarea value={task} onChange={e => setTask(e.target.value)} rows={2} placeholder="e.g. Replace worn bearing in Mill Area Roller Stand 3"
                className="w-full rounded-lg border border-slate-200 px-3 py-2 text-sm focus:outline-none focus:ring-2 focus:ring-teal-400 resize-none" />
            </div>
            <div className="grid grid-cols-2 gap-3">
              <div>
                <label className="block text-xs font-semibold text-slate-600 mb-1">Owner *</label>
                <input value={owner} onChange={e => setOwner(e.target.value)} placeholder="e.g. Ashish Mendhe"
                  className="w-full rounded-lg border border-slate-200 px-3 py-2 text-sm focus:outline-none focus:ring-2 focus:ring-teal-400" />
              </div>
              <div>
                <label className="block text-xs font-semibold text-slate-600 mb-1">Department</label>
                <select value={dept} onChange={e => setDept(e.target.value)} className="w-full rounded-lg border border-slate-200 px-3 py-2 text-sm focus:outline-none focus:ring-2 focus:ring-teal-400">
                  {DEPARTMENT_IDS.map(id => <option key={id} value={id}>{DEPT_META[id].short}</option>)}
                </select>
              </div>
            </div>
            <div className="grid grid-cols-3 gap-3">
              <div>
                <label className="block text-xs font-semibold text-slate-600 mb-1">Target Date</label>
                <input type="date" value={date} onChange={e => setDate(e.target.value)} className="w-full rounded-lg border border-slate-200 px-3 py-2 text-sm focus:outline-none focus:ring-2 focus:ring-teal-400" />
              </div>
              <div>
                <label className="block text-xs font-semibold text-slate-600 mb-1">Status</label>
                <select value={status} onChange={e => setStatus(e.target.value)} className="w-full rounded-lg border border-slate-200 px-3 py-2 text-sm focus:outline-none focus:ring-2 focus:ring-teal-400">
                  {["Pending", "In Progress", "Completed"].map(s => <option key={s}>{s}</option>)}
                </select>
              </div>
              <div>
                <label className="block text-xs font-semibold text-slate-600 mb-1">Impact</label>
                <select value={impact} onChange={e => setImpact(e.target.value)} className="w-full rounded-lg border border-slate-200 px-3 py-2 text-sm focus:outline-none focus:ring-2 focus:ring-teal-400">
                  {Object.keys(IMPACT_CFG).map(k => <option key={k}>{k}</option>)}
                </select>
              </div>
            </div>
            <div>
              <label className="block text-xs font-semibold text-slate-600 mb-1">Notes (optional)</label>
              <textarea value={notes} onChange={e => setNotes(e.target.value)} rows={2} placeholder="Additional context or dependencies…"
                className="w-full rounded-lg border border-slate-200 px-3 py-2 text-sm focus:outline-none focus:ring-2 focus:ring-teal-400 resize-none" />
            </div>
          </div>
          <div className="flex justify-end gap-2 pt-1">
            <button onClick={onClose} className="px-4 py-2 text-sm text-slate-500 hover:text-slate-700">Cancel</button>
            <button onClick={submit} disabled={!task.trim() || !owner.trim()}
              className="px-5 py-2 text-sm font-bold text-white bg-teal-600 rounded-xl hover:bg-teal-700 shadow-sm disabled:opacity-50">
              Add Action Item
            </button>
          </div>
        </div>
      </div>
    </div>
  );
}
function ActionPlanTracker({ items, onSave }) {
  const toast = useToast();
  const [showAdd, setShowAdd] = useState(false);
  const [expanded, setExpanded] = useState(false);
  const [fStatus, setFStatus] = useState("all");
  const [fImpact, setFImpact] = useState("all");
  const counts = useMemo(() => {
    const c = { "Pending": 0, "In Progress": 0, "Completed": 0 };
    items.forEach(i => { if (c[i.status] !== undefined) c[i.status]++; });
    return c;
  }, [items]);
  const filtered = useMemo(() => items.filter(i => (fStatus === "all" || i.status === fStatus) && (fImpact === "all" || i.impact === fImpact)), [items, fStatus, fImpact]);
  const isOverdue = a => a.targetDate && a.status !== "Completed" && new Date(a.targetDate) < new Date();
  const addItem = item => { onSave([...items, item]); setShowAdd(false); toast("Action item added", "success"); };
  const removeItem = id => { onSave(items.filter(i => i.id !== id)); toast("Item removed", "info"); };
  const cycleStatus = id => {
    const statuses = ["Pending", "In Progress", "Completed"];
    onSave(items.map(i => i.id !== id ? i : { ...i, status: statuses[(statuses.indexOf(i.status) + 1) % 3] }));
  };
  return (
    <div className="rounded-xl border border-teal-200 bg-white shadow-sm overflow-hidden no-print">
      <div className="flex items-center justify-between px-5 py-3 bg-teal-700 text-white">
        <div className="flex items-center gap-2">
          <Award className="h-5 w-5 text-teal-200" />
          <span className="font-bold text-sm">TPM Kaizen & 5S Milestone Tracker</span>
          <div className="hidden sm:flex items-center gap-1 ml-2">
            <span className="text-[11px] bg-slate-500/40 px-2 py-0.5 rounded-full">{counts["Pending"]} Pending</span>
            <span className="text-[11px] bg-amber-500/40 px-2 py-0.5 rounded-full">{counts["In Progress"]} WIP</span>
            <span className="text-[11px] bg-emerald-500/40 px-2 py-0.5 rounded-full">{counts["Completed"]} Done</span>
          </div>
        </div>
        <button onClick={() => setExpanded(e => !e)} className="p-1 rounded hover:bg-teal-600">
          {expanded ? <ChevronUp className="h-4 w-4" /> : <ChevronDown className="h-4 w-4" />}
        </button>
      </div>
      {!expanded && (
        <div className="px-5 py-3 flex items-center justify-between">
          <div className="flex items-center gap-3">
            <span className="text-sm text-slate-500">{items.length} action item{items.length !== 1 ? "s" : ""}</span>
            {items.filter(isOverdue).length > 0 && (
              <span className="text-xs text-red-600 font-semibold bg-red-50 border border-red-200 px-2 py-0.5 rounded-full">
                ⚠ {items.filter(isOverdue).length} overdue
              </span>
            )}
          </div>
          <div className="flex items-center gap-2">
            <button onClick={() => { setShowAdd(true); setExpanded(true); }}
              className="inline-flex items-center gap-1 px-3 py-1.5 text-xs font-semibold bg-teal-600 text-white rounded-lg hover:bg-teal-700">
              <Plus className="h-3.5 w-3.5" />Add Item
            </button>
            {items.length > 0 && <button onClick={() => setExpanded(true)} className="text-xs text-teal-600 hover:text-teal-700 font-medium">View all →</button>}
          </div>
        </div>
      )}
      {expanded && (
        <div className="p-5 space-y-4">
          <div className="flex flex-wrap items-center gap-2 justify-between">
            <div className="flex items-center gap-2">
              <select value={fStatus} onChange={e => setFStatus(e.target.value)} className="text-xs rounded-lg border border-slate-200 px-2.5 py-1.5">
                <option value="all">All Status</option>
                {["Pending", "In Progress", "Completed"].map(s => <option key={s}>{s}</option>)}
              </select>
              <select value={fImpact} onChange={e => setFImpact(e.target.value)} className="text-xs rounded-lg border border-slate-200 px-2.5 py-1.5">
                <option value="all">All Impact</option>
                {Object.keys(IMPACT_CFG).map(k => <option key={k}>{k}</option>)}
              </select>
              <span className="text-xs text-slate-400">{filtered.length} of {items.length}</span>
            </div>
            <button onClick={() => setShowAdd(true)} className="inline-flex items-center gap-1.5 px-3 py-2 text-sm font-semibold bg-teal-600 text-white rounded-xl hover:bg-teal-700 shadow-sm">
              <Plus className="h-4 w-4" />Add Item
            </button>
          </div>
          {filtered.length === 0
            ? <div className="text-center py-8 text-slate-400 text-sm">{items.length === 0 ? "No action items yet. Add your first Kaizen or 5S task." : "No items match the filter."}</div>
            : (
              <div className="grid grid-cols-1 lg:grid-cols-2 xl:grid-cols-3 gap-3">
                {filtered.map(item => {
                  const sc = ACT_ST_CFG[item.status] || ACT_ST_CFG["Pending"];
                  const ic = IMPACT_CFG[item.impact] || IMPACT_CFG["Productivity"];
                  const ov = isOverdue(item);
                  return (
                    <div key={item.id} className={`rounded-xl border p-4 shadow-sm bg-white ${ov ? "border-red-300" : "border-slate-200"}`}>
                      <div className="flex items-start justify-between gap-2 mb-3">
                        <div className="flex-1 min-w-0">
                          <div className="text-sm font-semibold text-slate-800 leading-tight">{item.task}</div>
                          <div className="text-xs text-slate-400 mt-1">{DEPT_META[item.dept]?.short || item.dept} · {item.owner}</div>
                        </div>
                        <button onClick={() => removeItem(item.id)} className="p-1 rounded shrink-0 hover:bg-red-50">
                          <Trash2 className="h-3.5 w-3.5 text-slate-300 hover:text-red-500" />
                        </button>
                      </div>
                      <div className="flex items-center gap-2 flex-wrap">
                        <button onClick={() => cycleStatus(item.id)} title="Click to advance status"
                          className={`inline-flex items-center gap-1 px-2 py-0.5 rounded-full text-xs font-semibold border cursor-pointer hover:opacity-80 ${sc.bg} ${sc.text}`}>
                          <span className={`h-1.5 w-1.5 rounded-full ${sc.dot}`} />{item.status}
                        </button>
                        <span className={`inline-flex items-center px-2 py-0.5 rounded-full text-xs font-semibold border ${ic.bg} ${ic.text} ${ic.border}`}>{item.impact}</span>
                      </div>
                      {item.targetDate && (
                        <div className={`mt-2 flex items-center gap-1 text-xs ${ov ? "text-red-600 font-semibold" : "text-slate-400"}`}>
                          <CalendarPlus className="h-3 w-3" />{ov ? "⚠ Overdue: " : "Due: "}
                          {new Date(item.targetDate).toLocaleDateString("en-IN", { day: "numeric", month: "short", year: "numeric" })}
                        </div>
                      )}
                      {item.notes && <div className="mt-2 text-xs text-slate-500 bg-slate-50 rounded-lg p-2 leading-relaxed border border-slate-100">{item.notes}</div>}
                    </div>
                  );
                })}
              </div>
            )}
        </div>
      )}
      {showAdd && <AddActionModal onAdd={addItem} onClose={() => setShowAdd(false)} />}
    </div>
  );
}

/* ============================================================================
   FEATURE 5 — BACKUP / RESTORE PANEL (window.storage JSON export/import)
   ============================================================================ */
function BackupRestorePanel({ fetchAll, toast, allData }) {
  const fileRef = useRef();
  const [loading, setLoading] = useState(false);
  const handleBackup = async () => {
    setLoading(true);
    const backup = { _meta: { version: "1.0", app: APP_NAME, createdAt: new Date().toISOString() }, data: {} };
    const baseKeys = ["ui:darkMode", "ui:role", "tpm-actions", ...DEPARTMENT_IDS.map(id => `dept:${id}`)];
    for (const key of baseKeys) {
      try { const r = await window.storage.get(key, true); if (r?.value) backup.data[key] = r.value; } catch (_e) {}
    }
    try {
      const listRes = await window.storage.list("comment:", true);
      for (const key of (listRes?.keys || [])) {
        try { const r = await window.storage.get(key, true); if (r?.value) backup.data[key] = r.value; } catch (_e) {}
      }
    } catch (_e) {}
    const blob = new Blob([JSON.stringify(backup, null, 2)], { type: "application/json" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a"); a.href = url; a.download = `JindalOneView_Backup_${currentMonthStr()}.json`;
    document.body.appendChild(a); a.click(); document.body.removeChild(a); URL.revokeObjectURL(url);
    toast("Platform data backed up successfully", "success");
    setLoading(false);
  };
  const handleRestore = async (e) => {
    const file = e.target.files?.[0]; if (!file) return;
    setLoading(true);
    try {
      const text = await file.text();
      const backup = JSON.parse(text);
      const data = backup.data || backup;
      for (const [key, value] of Object.entries(data)) {
        if (key.startsWith("_")) continue;
        try { await window.storage.set(key, value, true); } catch (_e) {}
      }
      await fetchAll();
      toast(`Restored from ${file.name}`, "success");
    } catch (_e) { toast("Restore failed — invalid backup file", "error"); }
    setLoading(false);
    fileRef.current.value = "";
  };
  return (
    <div className="flex items-center gap-2">
      <button onClick={handleBackup} disabled={loading}
        className="inline-flex items-center gap-1.5 rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm font-medium text-slate-600 hover:bg-slate-50 shadow-sm disabled:opacity-50">
        <Database className="h-4 w-4" />Backup
      </button>
      <label className="inline-flex items-center gap-1.5 rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm font-medium text-slate-600 hover:bg-slate-50 shadow-sm cursor-pointer">
        <Upload className="h-4 w-4" />Restore
        <input ref={fileRef} type="file" accept=".json" onChange={handleRestore} className="hidden" />
      </label>
    </div>
  );
}

/* ============================================================================
   COMMON DASHBOARD (Top Management View)
   ============================================================================ */
function MethodologyModal({ onClose }) {
  return (
    <div className="fixed inset-0 bg-slate-900/40 flex items-center justify-center p-4 z-50" onClick={onClose}>
      <div className="bg-white rounded-xl p-5 w-full max-w-md space-y-3 max-h-[80vh] overflow-y-auto" onClick={(e) => e.stopPropagation()}>
        <div className="flex items-center justify-between">
          <h3 className="font-semibold text-slate-800">How status is calculated</h3>
          <button onClick={onClose}><X className="h-4 w-4 text-slate-400" /></button>
        </div>
        <div className="space-y-2 text-sm text-slate-600">
          <div className="flex items-start gap-2"><span className="h-2.5 w-2.5 rounded-full bg-emerald-500 mt-1 shrink-0" /><span><b>On Track</b> — latest value has met the commitment target.</span></div>
          <div className="flex items-start gap-2"><span className="h-2.5 w-2.5 rounded-full bg-amber-500 mt-1 shrink-0" /><span><b>Watch</b> — close to target, within a reasonable margin.</span></div>
          <div className="flex items-start gap-2"><span className="h-2.5 w-2.5 rounded-full bg-red-500 mt-1 shrink-0" /><span><b>Off Track</b> — a meaningful gap from the commitment.</span></div>
          <div className="flex items-start gap-2"><span className="h-2.5 w-2.5 rounded-full bg-slate-300 mt-1 shrink-0" /><span><b>No Data</b> — nothing logged for this KPI yet, or the target/direction couldn't be determined automatically.</span></div>
        </div>
        <p className="text-xs text-slate-400 pt-2 border-t border-slate-100">
          Direction (higher-is-better vs lower-is-better) is inferred automatically from the KPI name and from comparing baseline to commitment.
          For a few KPIs with mixed or unusual units this guess can be wrong — treat status as a quick first read, and confirm against the raw numbers for anything borderline.
        </p>
      </div>
    </div>
  );
}

function CommonDashboard({ allData, onOpenDept, actionItems, onSaveActionItems, fetchAll, onOpenExcelEditor }) {
  const dark = useDark();
  const ct = chartTheme(dark);
  const toast = useToast();
  const [search, setSearch] = useState("");
  const [statusFilter, setStatusFilter] = useState("all");
  const [deptFilter, setDeptFilter] = useState("all");
  const [showInfo, setShowInfo] = useState(false);
  const [showSim, setShowSim] = useState(false);
  const [printComments, setPrintComments] = useState({});
  const [printLoading, setPrintLoading] = useState(false);

  const prepareReport = async () => {
    setPrintLoading(true);
    const comments = {};
    try {
      const listRes = await window.storage.list("comment:", true);
      for (const key of (listRes?.keys || [])) {
        try { const r = await window.storage.get(key, true); if (r?.value) comments[key.replace("comment:", "")] = r.value; } catch (_e) {}
      }
    } catch (_e) {}
    setPrintComments(comments);
    setPrintLoading(false);
    setTimeout(() => window.print(), 350);
  };

  const flat = useMemo(() => {
    const out = [];
    for (const dept of DEPARTMENT_IDS) {
      for (const kpi of allData[dept] || []) {
        out.push({ ...kpi, _s: computeStatus(kpi) });
      }
    }
    return out;
  }, [allData]);

  /* FEATURE 1 — Smart Search: when search/dept filter active, aggregate metrics
     update live to reflect only the matching KPIs (health gauge, pie, trend). */
  const aggregateBase = useMemo(() => {
    if (!search && deptFilter === "all") return flat;
    return flat.filter((k) => {
      if (deptFilter !== "all" && k.department !== deptFilter) return false;
      if (search) {
        const hay = `${k.kpiName} ${k.leader} ${k.workstation} ${k.department}`.toLowerCase();
        if (!hay.includes(search.toLowerCase())) return false;
      }
      return true;
    });
  }, [flat, search, deptFilter]);

  const counts = useMemo(() => {
    const c = { green: 0, amber: 0, red: 0, neutral: 0, nodata: 0 };
    aggregateBase.forEach((k) => {
      const s = k._s?.status;
      if (s && c[s] !== undefined) c[s]++;
      else c.nodata++;
    });
    return c;
  }, [aggregateBase]);

  const trackedTotal = counts.green + counts.amber + counts.red;
  const overallHealth = trackedTotal ? Math.round((counts.green / trackedTotal) * 100) : null;
  /* Absolute health (unfiltered) — used by simulator as the true baseline */
  const absoluteHealth = useMemo(() => {
    let g = 0, e = 0;
    flat.forEach((k) => { const s = k._s.status; if (s === "green" || s === "amber" || s === "red") { e++; if (s === "green") g++; } });
    return e ? Math.round((g / e) * 100) : null;
  }, [flat]);

  const safetyKpis = useMemo(
    () => flat.filter((k) => /harm|incident|lti|first.aid/i.test(k.kpiName)),
    [flat]
  );
  const safetyBreaches = safetyKpis.filter((k) => {
    const v = k._s.latest;
    return v !== null && v > 0;
  });

  const deptStats = useMemo(() => {
    return DEPARTMENT_IDS.map((id) => {
      const kpis = (allData[id] || []).map((k) => ({ ...k, _s: computeStatus(k) }));
      const c = { green: 0, amber: 0, red: 0, neutral: 0, nodata: 0 };
      kpis.forEach((k) => {
        const s = k._s?.status;
        if (s && c[s] !== undefined) c[s]++;
        else c.nodata++;
      });
      const tracked = c.green + c.amber + c.red;
      const health = tracked ? Math.round((c.green / tracked) * 100) : null;
      const leaders = Array.from(new Set(kpis.map((k) => k.leader).filter(Boolean)));
      return { id, kpis, counts: c, health, leaders };
    });
  }, [allData]);

  const criticalAlerts = useMemo(
    () => flat.filter((k) => k._s.status === "red").sort((a, b) => a.department.localeCompare(b.department)),
    [flat]
  );

  const today = currentMonthStr();
  const staleDepts = useMemo(() => {
    return DEPARTMENT_IDS.filter((id) => {
      const kpis = allData[id] || [];
      if (!kpis.length) return false;
      return !kpis.some((k) => k.monthly && k.monthly[today] !== undefined);
    });
  }, [allData, today]);

  /* Trend history: uses filtered subset when search is active */
  const trendHistory = useMemo(() => {
    const isFiltered = !!(search || deptFilter !== "all");
    return isFiltered ? filteredHealthHistory(aggregateBase, 9) : plantHealthHistory(allData, 9);
  }, [allData, aggregateBase, search, deptFilter]);

  const deptBarData = useMemo(() => {
    return deptStats
      .map((d) => ({ id: d.id, name: DEPT_META[d.id]?.short || d.id, health: d.health, fill: tierColor(d.health) }))
      .sort((a, b) => (a.health ?? -1) - (b.health ?? -1));
  }, [deptStats]);

  const STATUS_NAME_TO_KEY = { "On Track": "green", Watch: "amber", "Off Track": "red", "No Data": "nodata" };
  const statusPieData = useMemo(() => {
    return [
      { name: "On Track", value: counts.green, color: "#10b981" },
      { name: "Watch", value: counts.amber, color: "#f59e0b" },
      { name: "Off Track", value: counts.red, color: "#ef4444" },
      { name: "No Data", value: counts.nodata + counts.neutral, color: "#cbd5e1" },
    ].filter((d) => d.value > 0);
  }, [counts]);

  const filteredTable = useMemo(() => {
    return aggregateBase.filter((k) => {
      if (statusFilter !== "all" && k._s.status !== statusFilter) return false;
      return true;
    });
  }, [aggregateBase, statusFilter]);

  const exportAll = () => {
    const rows = flat.map((k) => [
      DEPT_META[k.department]?.name || k.department, k.workstation, k.leader, k.kpiName, k.uom,
      fmtVal(k.baseline), fmtVal(k.commitment), monthLabel(k._s.latestMonth), fmtVal(k._s.latest), STATUS_STYLES[k._s.status].label,
    ]);
    downloadCSV("JindalOneView_Plantwide_Export.csv",
      ["Department", "Workstation", "Leader", "KPI", "UoM", "Baseline", "Commitment", "Latest Month", "Latest Value", "Status"], rows);
  };

  const printReport = prepareReport;

  return (
    <div className="space-y-6">
      <div className="flex flex-col sm:flex-row sm:items-end sm:justify-between gap-3">
        <div>
          <div className="flex items-center gap-2">
            <h1 className="text-2xl lg:text-3xl font-bold text-slate-900" style={{ fontFamily: "'Barlow Condensed', sans-serif" }}>
              Plant-Wide KPI Command Center
            </h1>
            <button onClick={() => setShowInfo(true)} title="How status is calculated" className="text-slate-400 hover:text-slate-600">
              <Info className="h-4 w-4" />
            </button>
          </div>
          <p className="text-sm text-slate-500 mt-0.5">Live snapshot across all 10 departments · {flat.length} KPIs tracked
            {(search || deptFilter !== "all") && <span className="ml-2 text-orange-600 font-medium">· Metrics filtered to {aggregateBase.length} KPIs</span>}
          </p>
        </div>
        <div className="flex items-center gap-2 no-print self-start flex-wrap">
          <button onClick={() => setShowSim(s => !s)}
            className={`inline-flex items-center gap-2 rounded-lg border px-3 py-2 text-sm font-medium ${showSim ? "bg-indigo-600 text-white border-indigo-600" : "border-slate-200 bg-white text-slate-700 hover:bg-slate-50"}`}>
            <Target className="h-4 w-4" /> Simulator
          </button>
          <button onClick={prepareReport} disabled={printLoading}
            className="inline-flex items-center gap-2 rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm font-medium text-slate-700 hover:bg-slate-50 disabled:opacity-60">
            {printLoading ? <Loader2 className="h-4 w-4 animate-spin" /> : <Printer className="h-4 w-4" />} Print Report
          </button>
          <button onClick={onOpenExcelEditor} className="inline-flex items-center gap-2 rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm font-medium text-slate-700 hover:bg-slate-50">
            <FileText className="h-4 w-4" /> Excel Manager & Download
          </button>
          <button onClick={exportAll} className="inline-flex items-center gap-2 rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm font-medium text-slate-700 hover:bg-slate-50">
            <Download className="h-4 w-4" /> CSV
          </button>
          <BackupRestorePanel fetchAll={fetchAll} toast={toast} allData={allData} />
        </div>
      </div>
      {showInfo && <MethodologyModal onClose={() => setShowInfo(false)} />}

      {/* PRINT-ONLY EXECUTIVE SUMMARY (Feature 5) */}
      <div className="print-only space-y-4">
        <div className="print-exec-header">
          <img src={LOGO_DATA_URI} alt="Jindal Steel" className="h-12" />
          <div>
            <div className="text-xl font-bold text-slate-900" style={{ fontFamily: "'Barlow Condensed',sans-serif" }}>{APP_NAME} — KPI Executive Report</div>
            <div className="text-sm text-slate-500">Generated: {new Date().toLocaleString("en-IN")} · JSPL Raigarh · Plant Health: {overallHealth ?? "–"}% On Track</div>
          </div>
        </div>
        <div className="text-sm font-bold text-slate-700 mb-1">Department Health Summary</div>
        <table className="print-kpi-table">
          <thead><tr><th>Department</th><th>Health %</th><th>On Track</th><th>Watch</th><th>Off Track</th><th>No Data</th></tr></thead>
          <tbody>
            {deptStats.map(({ id, counts: c, health }) => (
              <tr key={id}>
                <td>{DEPT_META[id].name}</td>
                <td style={{ color: health >= 80 ? "#059669" : health >= 50 ? "#d97706" : "#dc2626", fontWeight: 700 }}>{health ?? "–"}%</td>
                <td style={{ color: "#059669" }}>{c.green}</td>
                <td style={{ color: "#d97706" }}>{c.amber}</td>
                <td style={{ color: "#dc2626" }}>{c.red}</td>
                <td style={{ color: "#94a3b8" }}>{c.nodata + c.neutral}</td>
              </tr>
            ))}
          </tbody>
        </table>
        {criticalAlerts.length > 0 && <>
          <div className="text-sm font-bold text-red-700 mt-3">Critical Alerts — {criticalAlerts.length} KPIs Off Track</div>
          <table className="print-kpi-table">
            <thead><tr><th>Dept</th><th>KPI</th><th>Latest</th><th>Target</th><th>Commentary</th></tr></thead>
            <tbody>
              {criticalAlerts.slice(0, 20).map(k => (
                <tr key={k.id}>
                  <td>{DEPT_META[k.department]?.short}</td>
                  <td>{k.kpiName}</td>
                  <td style={{ color: "#dc2626", fontWeight: 600 }}>{fmtVal(k._s.latest)} {k.uom}</td>
                  <td>{fmtVal(k._s.target)}</td>
                  <td style={{ fontStyle: "italic", color: "#64748b" }}>{printComments[k.id] || "—"}</td>
                </tr>
              ))}
            </tbody>
          </table>
        </>}
        {actionItems && actionItems.length > 0 && <>
          <div className="text-sm font-bold text-slate-700 mt-3">TPM/5S Action Items ({actionItems.length} total)</div>
          <table className="print-kpi-table">
            <thead><tr><th>Task</th><th>Owner</th><th>Dept</th><th>Due</th><th>Status</th><th>Impact</th></tr></thead>
            <tbody>
              {actionItems.map(a => (
                <tr key={a.id}><td>{a.task}</td><td>{a.owner}</td><td>{DEPT_META[a.dept]?.short || a.dept}</td>
                  <td>{a.targetDate || "—"}</td><td>{a.status}</td><td>{a.impact}</td></tr>
              ))}
            </tbody>
          </table>
        </>}
        <div className="text-[10px] text-slate-400 border-t border-slate-200 pt-2 mt-4">
          Confidential — Jindal Steel &amp; Power Ltd. · {APP_NAME} v8 · Data as of {new Date().toLocaleDateString("en-IN")}
        </div>
      </div>

      {/* Top stat strip */}
      <div className="grid grid-cols-2 sm:grid-cols-4 gap-3">
        <div className="rounded-xl border border-slate-200 bg-white p-4 shadow-sm flex items-center gap-3">
          <HealthGauge percent={overallHealth} size={84} />
          <div>
            <div className="text-xs text-slate-500">Overall Health</div>
            <div className="text-xs text-slate-400">{trackedTotal} KPIs evaluated</div>
          </div>
        </div>
        <StatCard label="On Track" value={counts.green} color="emerald" />
        <StatCard label="Off Track" value={counts.red} color="red" />
        <StatCard label="Awaiting Data" value={counts.nodata + counts.neutral} color="slate" />
      </div>

      {/* Main analytics (trend + comparison) + right rail (status, safety, freshness) — true desktop layout from xl up */}
      <div className="grid grid-cols-1 xl:grid-cols-3 gap-4">
        <div className="xl:col-span-2 space-y-4">
          {/* Plant health trend */}
          {trendHistory.filter((t) => t.pct !== null).length >= 2 && (
            <div className="rounded-xl border border-slate-200 bg-white p-4 shadow-sm">
              <h2 className="text-sm font-semibold text-slate-700 mb-2 uppercase tracking-wide">Plant Health Trend</h2>
              <div className="h-48 xl:h-56">
                <ResponsiveContainer width="100%" height="100%">
                  <LineChart data={trendHistory} margin={{ top: 8, right: 16, left: -10, bottom: 8 }}>
                    <CartesianGrid strokeDasharray="3 3" stroke={ct.grid} />
                    <XAxis dataKey="label" tick={{ fontSize: 10, fill: ct.axis }} angle={-25} textAnchor="end" height={36} interval={trendHistory.length > 10 ? 1 : 0} />
                    <YAxis tick={{ fontSize: 11, fill: ct.axis }} domain={[0, 100]} width={34} />
                    <Tooltip contentStyle={ct.tooltip} formatter={(v) => [`${v}%`, "On Track"]} />
                    <Line type="monotone" dataKey="pct" stroke="#ea580c" strokeWidth={2.25} dot={{ r: 3 }} isAnimationActive={false} connectNulls />
                  </LineChart>
                </ResponsiveContainer>
              </div>
              <p className="text-xs text-slate-400 mt-1">% of evaluated KPIs meeting commitment, by month, across all departments.</p>
            </div>
          )}

          {/* Department comparison */}
          <div className="rounded-xl border border-slate-200 bg-white p-4 shadow-sm">
            <h2 className="text-sm font-semibold text-slate-700 mb-2 uppercase tracking-wide">Department Comparison</h2>
            <div style={{ height: Math.max(220, deptBarData.length * 30) }}>
              <ResponsiveContainer width="100%" height="100%">
                <BarChart data={deptBarData} layout="vertical" margin={{ top: 4, right: 24, left: 4, bottom: 4 }}>
                  <CartesianGrid strokeDasharray="3 3" stroke={ct.grid} horizontal={false} />
                  <XAxis type="number" domain={[0, 100]} tick={{ fontSize: 10, fill: ct.axis }} />
                  <YAxis type="category" dataKey="name" tick={{ fontSize: 11, fill: dark ? "#cbd5e1" : "#475569" }} width={84} />
                  <Tooltip contentStyle={ct.tooltip} formatter={(v) => [v === null ? "No data" : `${v}%`, "On Track"]} />
                  <Bar dataKey="health" radius={[0, 4, 4, 0]} barSize={14} className="cursor-pointer"
                    onClick={(data) => { if (data?.id) onOpenDept(data.id); }}>
                    {deptBarData.map((d, i) => <Cell key={i} fill={d.fill} />)}
                  </Bar>
                </BarChart>
              </ResponsiveContainer>
            </div>
            <p className="text-xs text-slate-400 mt-1 no-print">Click a bar to open that department.</p>
          </div>
        </div>

        <div className="space-y-4">
          {/* Status distribution */}
          <div className="rounded-xl border border-slate-200 bg-white p-4 shadow-sm">
            <h2 className="text-sm font-semibold text-slate-700 mb-2 uppercase tracking-wide">Status Distribution</h2>
            <div className="h-56 w-full flex items-center justify-center">
              <ResponsiveContainer width="100%" height="100%">
                <PieChart>
                  <Pie data={statusPieData} dataKey="value" nameKey="name" innerRadius={48} outerRadius={72} paddingAngle={2} className="cursor-pointer"
                    onClick={(d) => { if (d?.name) setStatusFilter(STATUS_NAME_TO_KEY[d.name] || "all"); }}>
                    {statusPieData.map((d, i) => <Cell key={i} fill={d.color} />)}
                  </Pie>
                  <Tooltip contentStyle={ct.tooltip} />
                  <Legend verticalAlign="bottom" height={36} wrapperStyle={{ fontSize: 11, color: dark ? "#cbd5e1" : "#475569" }} />
                </PieChart>
              </ResponsiveContainer>
            </div>
            <p className="text-xs text-slate-400 mt-1 no-print">Click a slice to filter the table below.</p>
          </div>

          {/* FEATURE 2 — What-If Scenario Simulator */}
          {showSim && <ScenarioSimulator flat={flat} baseHealth={absoluteHealth} onClose={() => setShowSim(false)} />}

          {/* Safety strip */}
          <div className={`rounded-xl border p-4 flex items-center gap-3 shadow-sm ${safetyBreaches.length ? "border-red-200 bg-red-50" : "border-emerald-200 bg-emerald-50"}`}>
            <ShieldCheck className={`h-6 w-6 shrink-0 ${safetyBreaches.length ? "text-red-600" : "text-emerald-600"}`} />
            <div className="flex-1">
              <div className={`text-sm font-semibold ${safetyBreaches.length ? "text-red-800" : "text-emerald-800"}`}>
                {safetyBreaches.length ? `${safetyBreaches.length} safety KPI(s) reporting incidents this month` : "Zero Harm — no safety incidents"}
              </div>
              <div className="text-xs text-slate-500 mt-0.5">{safetyKpis.length} Zero-Harm / safety KPIs monitored plant-wide</div>
            </div>
          </div>

          {/* Stale data banner */}
          {staleDepts.length > 0 && (
            <div className="rounded-xl border border-amber-200 bg-amber-50 p-4 flex flex-wrap items-start gap-3 shadow-sm">
              <AlertTriangle className="h-5 w-5 text-amber-600 shrink-0 mt-0.5" />
              <div className="flex-1 min-w-[160px]">
                <div className="text-sm font-semibold text-amber-800">{staleDepts.length} department(s) haven't logged {monthLabel(today)} data</div>
                <div className="text-xs text-amber-700/80 mt-0.5">{staleDepts.map((id) => DEPT_META[id]?.short || id).join(", ")}</div>
                <button onClick={() => onOpenDept(staleDepts[0])} className="text-xs font-medium text-amber-800 underline hover:text-amber-900 mt-1 no-print">Log now →</button>
              </div>
            </div>
          )}
        </div>
      </div>

      {/* Department gauges grid */}
      <div>
        <h2 className="text-sm font-semibold text-slate-700 mb-3 uppercase tracking-wide">Departments</h2>
        <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 xl:grid-cols-5 gap-3">
          {deptStats.map(({ id, counts: c, health, leaders }) => {
            const meta = DEPT_META[id] || { name: id, short: id, icon: Layers, accent: "orange" };
            const accent = ACCENT_CLASSES[meta.accent] || ACCENT_CLASSES.orange;
            const Icon = (typeof meta.icon === "string" ? ICON_MAP[meta.icon] : meta.icon) || Layers;
            return (
              <button key={id} onClick={() => onOpenDept(id)}
                className="rounded-xl border border-slate-200 bg-white p-4 text-left shadow-sm hover:shadow-md hover:border-slate-300 transition-all">
                <div className="flex items-center justify-between mb-1">
                  <div className={`flex items-center gap-1.5 text-xs font-semibold ${accent.text}`}>
                    <Icon className="h-3.5 w-3.5" /> {meta.short}
                  </div>
                  <ChevronRight className="h-4 w-4 text-slate-300" />
                </div>
                <div className="flex items-center justify-center -mx-2">
                  <HealthGauge percent={health} size={92} />
                </div>
                <div className="flex items-center justify-center gap-2 text-[11px] mt-1">
                  <span className="text-emerald-600 font-semibold">{c.green}G</span>
                  <span className="text-amber-600 font-semibold">{c.amber}A</span>
                  <span className="text-red-600 font-semibold">{c.red}R</span>
                  <span className="text-slate-400">{c.nodata + c.neutral} pending</span>
                </div>
                <div className="text-[11px] text-slate-400 mt-1.5 truncate">{leaders.slice(0, 2).join(", ")}{leaders.length > 2 ? ` +${leaders.length - 2}` : ""}</div>
              </button>
            );
          })}
        </div>
      </div>

      {/* Critical alerts */}
      {criticalAlerts.length > 0 && (
        <div className="rounded-xl border border-red-200 bg-white shadow-sm overflow-hidden">
          <div className="flex items-center gap-2 bg-red-50 px-4 py-2.5 border-b border-red-200">
            <AlertTriangle className="h-4 w-4 text-red-600" />
            <span className="text-sm font-semibold text-red-800">Critical Alerts — {criticalAlerts.length} KPI(s) off track</span>
          </div>
          <div className="divide-y divide-slate-100 max-h-72 overflow-y-auto scroll-area">
            {criticalAlerts.map((k) => (
              <button key={k.id} onClick={() => onOpenDept(k.department)} className="w-full flex items-center justify-between gap-3 px-4 py-2.5 hover:bg-slate-50 text-left">
                <div className="min-w-0">
                  <div className="text-sm font-medium text-slate-800 truncate">{k.kpiName}</div>
                  <div className="text-xs text-slate-400 truncate">{DEPT_META[k.department]?.short} · {k.workstation} · {k.leader}</div>
                </div>
                <div className="text-right shrink-0">
                  <div className="text-sm font-semibold text-red-600">{fmtVal(k._s.latest)} {k.uom}</div>
                  <div className="text-[11px] text-slate-400">target {fmtVal(k._s.target)}</div>
                </div>
              </button>
            ))}
          </div>
        </div>
      )}

      {/* FEATURE 4 — TPM/5S Action Plan Tracker */}
      <ActionPlanTracker items={actionItems || []} onSave={onSaveActionItems} />

      {/* Full searchable KPI table */}
      <div className="rounded-xl border border-slate-200 bg-white shadow-sm overflow-hidden">
        <div className="flex flex-col sm:flex-row gap-2 p-3 border-b border-slate-100 bg-slate-50 no-print">
          <div className="relative flex-1">
            <Search className="h-4 w-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2" />
            <input value={search} onChange={(e) => setSearch(e.target.value)} placeholder="Search KPI, leader, workstation…"
              className="w-full pl-9 pr-3 py-2 text-sm rounded-lg border border-slate-200 focus:outline-none focus:ring-2 focus:ring-orange-400" />
          </div>
          <select value={deptFilter} onChange={(e) => setDeptFilter(e.target.value)} className="text-sm rounded-lg border border-slate-200 px-3 py-2 focus:outline-none focus:ring-2 focus:ring-orange-400">
            <option value="all">All Departments</option>
            {DEPARTMENT_IDS.map((id) => <option key={id} value={id}>{DEPT_META[id]?.short || id}</option>)}
          </select>
          <select value={statusFilter} onChange={(e) => setStatusFilter(e.target.value)} className="text-sm rounded-lg border border-slate-200 px-3 py-2 focus:outline-none focus:ring-2 focus:ring-orange-400">
            <option value="all">All Status</option>
            <option value="green">On Track</option>
            <option value="amber">Watch</option>
            <option value="red">Off Track</option>
            <option value="nodata">No Data</option>
          </select>
        </div>
        <div className="overflow-x-auto max-h-[480px] scroll-area">
          <table className="w-full text-sm">
            <thead className="bg-white sticky top-0 border-b border-slate-200">
              <tr className="text-left text-xs text-slate-500 uppercase tracking-wide">
                <th className="px-4 py-2 font-medium">Department</th>
                <th className="px-4 py-2 font-medium">Workstation</th>
                <th className="px-4 py-2 font-medium">KPI</th>
                <th className="px-4 py-2 font-medium">Leader</th>
                <th className="px-4 py-2 font-medium">Latest</th>
                <th className="px-4 py-2 font-medium">Target</th>
                <th className="px-4 py-2 font-medium">Status</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100">
              {filteredTable.map((k) => (
                <tr key={k.id} className="hover:bg-slate-50 cursor-pointer" onClick={() => onOpenDept(k.department)}>
                  <td className="px-4 py-2 text-slate-600 whitespace-nowrap">{DEPT_META[k.department]?.short}</td>
                  <td className="px-4 py-2 text-slate-600 whitespace-nowrap">{k.workstation}</td>
                  <td className="px-4 py-2 text-slate-800 font-medium max-w-xs truncate">{k.kpiName}</td>
                  <td className="px-4 py-2 text-slate-500 whitespace-nowrap">{k.leader}</td>
                  <td className="px-4 py-2 text-slate-700 whitespace-nowrap">{fmtVal(k._s.latest)} {k._s.latest !== null ? k.uom : ""}</td>
                  <td className="px-4 py-2 text-slate-500 whitespace-nowrap">{fmtVal(k._s.target)}</td>
                  <td className="px-4 py-2"><StatusBadge status={k._s.status} /></td>
                </tr>
              ))}
              {filteredTable.length === 0 && (
                <tr><td colSpan={7} className="px-4 py-8 text-center text-slate-400">No KPIs match this filter.</td></tr>
              )}
            </tbody>
          </table>
        </div>
      </div>
    </div>
  );
}

function StatCard({ label, value, color }) {
  const map = { emerald: "text-emerald-600", red: "text-red-600", slate: "text-slate-500" };
  return (
    <div className="rounded-xl border border-slate-200 bg-white p-4 shadow-sm">
      <div className={`text-2xl font-bold ${map[color]}`}>{value}</div>
      <div className="text-xs text-slate-500 mt-0.5">{label}</div>
    </div>
  );
}

/* ============================================================================
   DEPARTMENT DASHBOARD
   ============================================================================ */
function DepartmentDashboard({ deptId, kpis, onLogData }) {
  const dark = useDark();
  const ct = chartTheme(dark);
  const meta = DEPT_META[deptId] || { name: deptId, short: deptId, icon: Layers, accent: "orange" };
  const accent = ACCENT_CLASSES[meta.accent] || ACCENT_CLASSES.orange;
  const Icon = (typeof meta.icon === "string" ? ICON_MAP[meta.icon] : meta.icon) || Layers;
  const [expanded, setExpanded] = useState(null);

  const enriched = useMemo(() => kpis.map((k) => ({ ...k, _s: computeStatus(k), _t: computeTrend(k) })), [kpis]);
  const counts = useMemo(() => {
    const c = { green: 0, amber: 0, red: 0, neutral: 0, nodata: 0 };
    enriched.forEach((k) => { const s = k._s?.status; if (s && c[s] !== undefined) c[s]++; else c.nodata++; });
    return c;
  }, [enriched]);
  const tracked = counts.green + counts.amber + counts.red;
  const health = tracked ? Math.round((counts.green / tracked) * 100) : null;
  const latestDataMonth = useMemo(() => {
    let max = null;
    enriched.forEach((k) => { const m = monthKeysSorted(k.monthly).pop(); if (m && (!max || m > max)) max = m; });
    return max;
  }, [enriched]);

  const workstations = useMemo(() => {
    const order = [];
    const map = {};
    enriched.forEach((k) => {
      const ws = k.workstation || "General";
      if (!map[ws]) { map[ws] = []; order.push(ws); }
      map[ws].push(k);
    });
    return order.map((ws) => ({ name: ws, leader: map[ws][0]?.leader, kpis: map[ws] }));
  }, [enriched]);

  const deptTrend = useMemo(() => deptHealthHistory(kpis, 9), [kpis]);

  const wsBarData = useMemo(() => {
    return workstations.map((ws) => {
      const c = { green: 0, amber: 0, red: 0 };
      ws.kpis.forEach((k) => { if (c[k._s.status] !== undefined) c[k._s.status]++; });
      const t = c.green + c.amber + c.red;
      const h = t ? Math.round((c.green / t) * 100) : null;
      return { name: truncateLabel(ws.name, 16), health: h, fill: tierColor(h) };
    }).sort((a, b) => (a.health ?? -1) - (b.health ?? -1));
  }, [workstations]);

  const exportDept = () => {
    const rows = enriched.map((k) => [
      k.workstation, k.leader, k.kpiName, k.uom, fmtVal(k.baseline), fmtVal(k.commitment),
      monthLabel(k._s.latestMonth), fmtVal(k._s.latest), STATUS_STYLES[k._s.status].label,
    ]);
    downloadCSV(`JindalOneView_${meta.short.replace(/\s+/g, "_")}_KPI.csv`,
      ["Workstation", "Leader", "KPI", "UoM", "Baseline", "Commitment", "Latest Month", "Latest Value", "Status"], rows);
  };

  return (
    <div className="space-y-6">
      <div className="rounded-xl border border-slate-200 bg-white shadow-sm p-5 flex flex-col sm:flex-row sm:items-center gap-4">
        <div className={`h-12 w-12 rounded-xl ${accent.soft} flex items-center justify-center shrink-0`}>
          <Icon className={`h-6 w-6 ${accent.text}`} />
        </div>
        <div className="flex-1">
          <h1 className="text-xl lg:text-2xl font-bold text-slate-900" style={{ fontFamily: "'Barlow Condensed', sans-serif" }}>{meta.name}</h1>
          <p className="text-sm text-slate-500">{workstations.length} workstations · {enriched.length} KPIs tracked · Data as of {monthLabel(latestDataMonth)}</p>
        </div>
        <HealthGauge percent={health} size={84} />
        <div className="flex flex-col gap-2 sm:items-end no-print">
          <button onClick={() => onLogData(deptId)} className={`inline-flex items-center gap-2 rounded-lg ${accent.bg} px-4 py-2 text-sm font-medium text-white hover:opacity-90`}>
            <ClipboardList className="h-4 w-4" /> Log Monthly Data
          </button>
          <button onClick={exportDept} className="inline-flex items-center gap-1.5 text-xs text-slate-500 hover:text-slate-700">
            <Download className="h-3.5 w-3.5" /> Export CSV
          </button>
        </div>
      </div>

      {(deptTrend.filter((t) => t.pct !== null).length >= 2 || wsBarData.length > 1) && (
        <div className="grid grid-cols-1 lg:grid-cols-2 gap-4">
          {deptTrend.filter((t) => t.pct !== null).length >= 2 && (
            <div className="rounded-xl border border-slate-200 bg-white p-4 shadow-sm">
              <h2 className="text-sm font-semibold text-slate-700 mb-2 uppercase tracking-wide">{meta.short} Health Trend</h2>
              <div className="h-48">
                <ResponsiveContainer width="100%" height="100%">
                  <LineChart data={deptTrend} margin={{ top: 8, right: 16, left: -10, bottom: 8 }}>
                    <CartesianGrid strokeDasharray="3 3" stroke={ct.grid} />
                    <XAxis dataKey="label" tick={{ fontSize: 10, fill: ct.axis }} angle={-25} textAnchor="end" height={36} interval={deptTrend.length > 10 ? 1 : 0} />
                    <YAxis tick={{ fontSize: 11, fill: ct.axis }} domain={[0, 100]} width={34} />
                    <Tooltip contentStyle={ct.tooltip} formatter={(v) => [`${v}%`, "On Track"]} />
                    <Line type="monotone" dataKey="pct" stroke={ACCENT_HEX[meta.accent]} strokeWidth={2.25} dot={{ r: 3 }} isAnimationActive={false} connectNulls />
                  </LineChart>
                </ResponsiveContainer>
              </div>
            </div>
          )}
          {wsBarData.length > 1 && (
            <div className="rounded-xl border border-slate-200 bg-white p-4 shadow-sm">
              <h2 className="text-sm font-semibold text-slate-700 mb-2 uppercase tracking-wide">Workstation Comparison</h2>
              <div style={{ height: Math.max(180, wsBarData.length * 34) }}>
                <ResponsiveContainer width="100%" height="100%">
                  <BarChart data={wsBarData} layout="vertical" margin={{ top: 4, right: 24, left: 4, bottom: 4 }}>
                    <CartesianGrid strokeDasharray="3 3" stroke={ct.grid} horizontal={false} />
                    <XAxis type="number" domain={[0, 100]} tick={{ fontSize: 10, fill: ct.axis }} />
                    <YAxis type="category" dataKey="name" tick={{ fontSize: 11, fill: dark ? "#cbd5e1" : "#475569" }} width={110} />
                    <Tooltip contentStyle={ct.tooltip} formatter={(v) => [v === null ? "No data" : `${v}%`, "On Track"]} />
                    <Bar dataKey="health" radius={[0, 4, 4, 0]} barSize={14}>
                      {wsBarData.map((d, i) => <Cell key={i} fill={d.fill} />)}
                    </Bar>
                  </BarChart>
                </ResponsiveContainer>
              </div>
            </div>
          )}
        </div>
      )}

      {workstations.map((ws) => (
        <div key={ws.name} className="rounded-xl border border-slate-200 bg-white shadow-sm overflow-hidden">
          <div className="flex items-center justify-between px-4 py-3 bg-slate-50 border-b border-slate-200">
            <div className="flex items-center gap-2">
              <span className="text-sm font-semibold text-slate-800">{ws.name}</span>
              {ws.leader && <span className="inline-flex items-center gap-1 text-xs text-slate-500"><Users className="h-3 w-3" />{ws.leader}</span>}
            </div>
            <span className="text-xs text-slate-400">{ws.kpis.length} KPIs</span>
          </div>
          <div className="divide-y divide-slate-100">
            {ws.kpis.map((k) => (
              <div key={k.id}>
                <button onClick={() => setExpanded(expanded === k.id ? null : k.id)} className="w-full flex items-start sm:items-center gap-3 px-4 py-3 hover:bg-slate-50 text-left">
                  <ChevronDown className={`h-4 w-4 text-slate-400 shrink-0 mt-0.5 sm:mt-0 transition-transform ${expanded === k.id ? "rotate-0" : "-rotate-90"}`} />
                  <div className="flex-1 min-w-0 flex flex-col sm:flex-row sm:items-center gap-2 sm:gap-3">
                    <div className="flex-1 min-w-0">
                      <div className="text-sm font-medium text-slate-800 truncate">{k.kpiName}</div>
                      <div className="text-xs text-slate-400 truncate">Baseline {fmtVal(k.baseline)} · Commitment {fmtVal(k.commitment)} {k.uom}</div>
                    </div>
                    <div className="hidden md:block shrink-0"><Sparkline kpi={k} /></div>
                    <div className="flex items-center justify-between sm:justify-end gap-3 shrink-0">
                      <div className="text-right sm:w-24 shrink-0">
                        <div className="text-sm font-semibold text-slate-800">{fmtVal(k._s.latest)} {k._s.latest !== null ? k.uom : ""}</div>
                        <div className="flex items-center justify-end gap-1 text-[11px] text-slate-400">
                          <TrendIcon trend={k._t} /> {monthLabel(k._s.latestMonth)}
                        </div>
                      </div>
                      <div className="shrink-0"><StatusBadge status={k._s.status} /></div>
                    </div>
                  </div>
                </button>
                {expanded === k.id && <KPIDetail kpi={k} />}
              </div>
            ))}
          </div>
        </div>
      ))}
    </div>
  );
}

function KPIDetail({ kpi }) {
  const dark = useDark();
  const ct = chartTheme(dark);
  const months = monthKeysSorted(kpi.monthly);
  const data = months.map((m) => ({ month: monthLabel(m), v: parseNumeric(kpi.monthly[m]).num }));
  const target = parseNumeric(kpi.commitment).num;
  const baseline = parseNumeric(kpi.baseline).num;
  const labelsClose = target !== null && baseline !== null && Math.abs(target - baseline) < (Math.max(Math.abs(target), Math.abs(baseline), 1) * 0.12);
  return (
    <div className="px-4 pb-4 bg-slate-50/50">
      {data.length >= 2 ? (
        <div className="h-60 bg-white rounded-lg border border-slate-100 p-2">
          <ResponsiveContainer width="100%" height="100%">
            <LineChart data={data} margin={{ top: 10, right: 16, left: -10, bottom: 16 }}>
              <CartesianGrid strokeDasharray="3 3" stroke={ct.grid} />
              <XAxis dataKey="month" tick={{ fontSize: 10, fill: ct.axis }} angle={-30} textAnchor="end" height={34} interval={data.length > 12 ? Math.ceil(data.length / 12) - 1 : 0} />
              <YAxis tick={{ fontSize: 11, fill: ct.axis }} width={34} />
              <Tooltip contentStyle={ct.tooltip} />
              {target !== null && <ReferenceLine y={target} stroke="#f59e0b" strokeDasharray="4 4" label={{ value: "Target", fontSize: 10, fill: "#f59e0b", position: "insideTopRight" }} />}
              {baseline !== null && <ReferenceLine y={baseline} stroke="#94a3b8" strokeDasharray="2 2" label={labelsClose ? undefined : { value: "Baseline", fontSize: 10, fill: "#94a3b8", position: "insideBottomLeft" }} />}
              <Line type="monotone" dataKey="v" stroke="#ea580c" strokeWidth={2.25} dot={{ r: 3 }} isAnimationActive={false} />
            </LineChart>
          </ResponsiveContainer>
        </div>
      ) : (
        <div className="h-24 flex items-center justify-center text-sm text-slate-400 bg-white rounded-lg border border-slate-100">
          Not enough monthly history yet — log data to build the trend.
        </div>
      )}
      <div className="grid grid-cols-2 sm:grid-cols-4 gap-3 mt-3 text-xs">
        <InfoStat label="Inception" value={kpi.inceptionDate || "—"} />
        <InfoStat label="UoM" value={kpi.uom || "—"} />
        <InfoStat label="Baseline" value={fmtVal(kpi.baseline)} />
        <InfoStat label="Commitment" value={fmtVal(kpi.commitment)} />
      </div>
      {/* FEATURE 3 — Corrective Action Commentary Box */}
      <CommentaryBox kpiId={kpi.id} kpiName={kpi.kpiName} />
    </div>
  );
}
function InfoStat({ label, value }) {
  return (
    <div className="bg-white rounded-lg border border-slate-100 px-3 py-2">
      <div className="text-slate-400">{label}</div>
      <div className="text-slate-700 font-medium">{value}</div>
    </div>
  );
}

/* ============================================================================
   LOG DATA PAGE
   ============================================================================ */
function AddKpiModal({ deptId, workstations, onAdd, onClose }) {
  const [ws, setWs] = useState(workstations[0] || "");
  const [newWs, setNewWs] = useState("");
  const [leader, setLeader] = useState("");
  const [kpiName, setKpiName] = useState("");
  const [uom, setUom] = useState("");
  const [baseline, setBaseline] = useState("");
  const [commitment, setCommitment] = useState("");

  const finalWs = ws === "__new__" ? newWs : ws;

  const submit = () => {
    if (!finalWs.trim() || !kpiName.trim()) return;
    onAdd({
      id: `kpi-new-${Date.now()}`, department: deptId, workstation: finalWs.trim(), leader: leader.trim(),
      inceptionDate: null, kpiName: kpiName.trim(), uom: uom.trim(), goodnessIndicator: null,
      baseline: baseline.trim() || null, commitment: commitment.trim() || null, monthly: {},
    });
  };

  return (
    <div className="fixed inset-0 bg-slate-900/40 flex items-center justify-center p-4 z-50" onClick={onClose}>
      <div className="bg-white rounded-xl p-5 w-full max-w-md space-y-3 max-h-[85vh] overflow-y-auto" onClick={(e) => e.stopPropagation()}>
        <div className="flex items-center justify-between">
          <h3 className="font-semibold text-slate-800">Add New KPI</h3>
          <button onClick={onClose}><X className="h-4 w-4 text-slate-400" /></button>
        </div>
        <div className="space-y-2">
          <label className="block text-xs text-slate-500">Workstation</label>
          <select value={ws} onChange={(e) => setWs(e.target.value)} className="w-full rounded-lg border border-slate-200 px-3 py-2 text-sm">
            {workstations.map((w) => <option key={w} value={w}>{w}</option>)}
            <option value="__new__">➕ New workstation…</option>
          </select>
          {ws === "__new__" && (
            <input value={newWs} onChange={(e) => setNewWs(e.target.value)} placeholder="New workstation name"
              className="w-full rounded-lg border border-slate-200 px-3 py-2 text-sm" />
          )}
          <input value={leader} onChange={(e) => setLeader(e.target.value)} placeholder="Leader / owner name"
            className="w-full rounded-lg border border-slate-200 px-3 py-2 text-sm" />
          <input value={kpiName} onChange={(e) => setKpiName(e.target.value)} placeholder="KPI name (e.g. Equipment Availability >90%)"
            className="w-full rounded-lg border border-slate-200 px-3 py-2 text-sm" />
          <div className="grid grid-cols-3 gap-2">
            <input value={uom} onChange={(e) => setUom(e.target.value)} placeholder="UoM (%, Nos)" className="rounded-lg border border-slate-200 px-3 py-2 text-sm" />
            <input value={baseline} onChange={(e) => setBaseline(e.target.value)} placeholder="Baseline" className="rounded-lg border border-slate-200 px-3 py-2 text-sm" />
            <input value={commitment} onChange={(e) => setCommitment(e.target.value)} placeholder="Commitment" className="rounded-lg border border-slate-200 px-3 py-2 text-sm" />
          </div>
        </div>
        <div className="flex justify-end gap-2 pt-2">
          <button onClick={onClose} className="px-3 py-2 text-sm text-slate-500">Cancel</button>
          <button onClick={submit} className="px-4 py-2 text-sm font-medium text-white bg-orange-600 rounded-lg hover:bg-orange-700">Add KPI</button>
        </div>
      </div>
    </div>
  );
}

function LogDataPage({ deptId, kpis, onSave, onPickDept }) {
  const [draft, setDraft] = useState(() => [...kpis]);
  const [extraMonths, setExtraMonths] = useState(0);
  const [showAddModal, setShowAddModal] = useState(false);
  const [saving, setSaving] = useState(false);
  const [savedFlash, setSavedFlash] = useState(false);
  const [dirty, setDirty] = useState(false);
  // kpis excluded from deps — allData[null]||[] creates new [] every render → infinite loop
  // key={logDeptId ?? '__picker__'} in App handles proper reset on dept change
  // eslint-disable-next-line react-hooks/exhaustive-deps
  useEffect(() => { setDraft([...kpis]); setExtraMonths(0); setDirty(false); }, [deptId]);

  if (!deptId) {
    return (
      <div className="space-y-4">
        <h1 className="text-xl lg:text-2xl font-bold text-slate-900" style={{ fontFamily: "'Barlow Condensed', sans-serif" }}>Log Monthly Data</h1>
        <p className="text-sm text-slate-500">Pick a department to enter this month's actuals.</p>
        <div className="grid grid-cols-2 sm:grid-cols-3 lg:grid-cols-5 gap-3">
          {DEPARTMENT_IDS.map((id) => {
            const meta = DEPT_META[id] || { name: id, short: id, icon: Layers, accent: "orange" };
            const accent = ACCENT_CLASSES[meta.accent] || ACCENT_CLASSES.orange;
            const Icon = (typeof meta.icon === "string" ? ICON_MAP[meta.icon] : meta.icon) || Layers;
            return (
              <button key={id} onClick={() => onPickDept(id)} className="rounded-xl border border-slate-200 bg-white p-4 shadow-sm hover:shadow-md hover:border-slate-300 text-left">
                <div className={`h-9 w-9 rounded-lg ${accent.soft} flex items-center justify-center mb-2`}><Icon className={`h-5 w-5 ${accent.text}`} /></div>
                <div className="text-sm font-semibold text-slate-800">{meta.short}</div>
              </button>
            );
          })}
        </div>
      </div>
    );
  }

  const meta = DEPT_META[deptId] || { name: deptId, short: deptId, icon: Layers, accent: "orange" };
  const allMonthsSet = new Set();
  draft.forEach((k) => Object.keys(k.monthly || {}).forEach((m) => allMonthsSet.add(m)));
  let monthsArr = Array.from(allMonthsSet).sort();
  const today = currentMonthStr();
  if (!monthsArr.length) monthsArr = [today];
  let lastMonth = monthsArr[monthsArr.length - 1];
  if (lastMonth < today) { monthsArr.push(today); lastMonth = today; }
  for (let i = 1; i <= extraMonths; i++) monthsArr.push(addMonths(lastMonth, i));

  const workstations = [];
  const wsMap = {};
  draft.forEach((k, idx) => {
    const ws = k.workstation || "General";
    if (!wsMap[ws]) { wsMap[ws] = []; workstations.push(ws); }
    wsMap[ws].push(idx);
  });

  const updateCell = (idx, month, value) => {
    setDraft((prev) => {
      const next = [...prev];
      const rec = { ...next[idx], monthly: { ...next[idx].monthly } };
      if (value === "") delete rec.monthly[month];
      else rec.monthly[month] = value;
      next[idx] = rec;
      return next;
    });
    setDirty(true);
  };

  const addKpi = (rec) => { setDraft((prev) => [...prev, rec]); setDirty(true); setShowAddModal(false); };
  const removeKpi = (idx) => { setDraft((prev) => prev.filter((_, i) => i !== idx)); setDirty(true); };

  const save = async () => {
    setSaving(true);
    await onSave(deptId, draft);
    setSaving(false); setDirty(false); setSavedFlash(true);
    setTimeout(() => setSavedFlash(false), 2000);
  };

  const exportDept = () => {
    const rows = draft.map((k) => [k.workstation, k.leader, k.kpiName, k.uom, fmtVal(k.baseline), fmtVal(k.commitment), ...monthsArr.map((m) => fmtVal(k.monthly[m]))]);
    downloadCSV(`JindalOneView_${meta.short.replace(/\s+/g, "_")}_LogSheet.csv`, ["Workstation", "Leader", "KPI", "UoM", "Baseline", "Commitment", ...monthsArr.map(monthLabel)], rows);
  };

  return (
    <div className="space-y-4">
      <div className="flex flex-wrap items-center justify-between gap-3">
        <div>
          <button onClick={() => onPickDept(null)} className="text-xs text-slate-400 hover:text-slate-600 mb-1">← Change department</button>
          <h1 className="text-xl lg:text-2xl font-bold text-slate-900" style={{ fontFamily: "'Barlow Condensed', sans-serif" }}>Log Data — {meta.name}</h1>
        </div>
        <div className="flex items-center gap-2 flex-wrap">
          <button onClick={() => setExtraMonths((n) => n + 1)} className="inline-flex items-center gap-1.5 rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm font-medium text-slate-700 hover:bg-slate-50">
            <CalendarPlus className="h-4 w-4" /> Add Month
          </button>
          <button onClick={exportDept} className="inline-flex items-center gap-1.5 rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm font-medium text-slate-700 hover:bg-slate-50">
            <Download className="h-4 w-4" /> CSV
          </button>
        </div>
      </div>

      <p className="text-xs text-slate-400">Tip: type values directly into a cell — text like "Zero", "NA" or "&gt;90" works too. Click "Save Changes" when done; data is shared with everyone using this dashboard.</p>

      <div className="rounded-xl border border-slate-200 bg-white shadow-sm overflow-hidden">
        <div className="overflow-x-auto">
          <table className="text-sm border-collapse">
            <thead>
              <tr className="bg-slate-50 border-b border-slate-200">
                <th className="sticky left-0 bg-slate-50 px-3 py-2 text-left font-medium text-slate-500 text-xs uppercase z-10 min-w-[220px]">KPI</th>
                <th className="px-2 py-2 text-left font-medium text-slate-500 text-xs uppercase min-w-[70px]">UoM</th>
                <th className="px-2 py-2 text-left font-medium text-slate-500 text-xs uppercase min-w-[80px]">Target</th>
                {monthsArr.map((m) => (
                  <th key={m} className={`px-2 py-2 text-center font-medium text-xs uppercase min-w-[88px] ${m === today ? "text-orange-600 bg-orange-50" : "text-slate-500"}`}>{monthLabel(m)}</th>
                ))}
                <th className="px-2 py-2 min-w-[40px]"></th>
              </tr>
            </thead>
            <tbody>
              {workstations.map((ws) => (
                <React.Fragment key={ws}>
                  <tr className="bg-slate-100/70">
                    <td colSpan={monthsArr.length + 4} className="px-3 py-1.5 text-xs font-semibold text-slate-600 sticky left-0 bg-slate-100/70">
                      {ws} {wsMap[ws][0] !== undefined && draft[wsMap[ws][0]].leader ? `· ${draft[wsMap[ws][0]].leader}` : ""}
                    </td>
                  </tr>
                  {wsMap[ws].map((idx) => {
                    const k = draft[idx];
                    return (
                      <tr key={k.id} className="border-b border-slate-50 hover:bg-slate-50/60">
                        <td className="sticky left-0 bg-white px-3 py-1.5 text-slate-700 z-10">{k.kpiName}</td>
                        <td className="px-2 py-1.5 text-slate-400 text-xs">{k.uom}</td>
                        <td className="px-2 py-1.5 text-slate-400 text-xs whitespace-nowrap">{fmtVal(k.commitment)}</td>
                        {monthsArr.map((m) => (
                          <td key={m} className={`px-1 py-1 ${m === today ? "bg-orange-50/40" : ""}`}>
                            <input value={k.monthly[m] ?? ""} onChange={(e) => updateCell(idx, m, e.target.value)}
                              placeholder="—" className="w-20 rounded border border-slate-200 px-1.5 py-1 text-xs text-center focus:outline-none focus:ring-1 focus:ring-orange-400" />
                          </td>
                        ))}
                        <td className="px-2 py-1.5 text-center">
                          <button onClick={() => removeKpi(idx)} title="Remove KPI"><Trash2 className="h-3.5 w-3.5 text-slate-300 hover:text-red-500" /></button>
                        </td>
                      </tr>
                    );
                  })}
                </React.Fragment>
              ))}
            </tbody>
          </table>
        </div>
      </div>

      <div className="sticky bottom-3 flex justify-end">
        <button onClick={save} disabled={!dirty || saving}
          className={`inline-flex items-center gap-2 rounded-lg px-5 py-2.5 text-sm font-semibold shadow-lg ${dirty ? "bg-orange-600 text-white hover:bg-orange-700" : "bg-slate-200 text-slate-400"}`}>
          {saving ? <Loader2 className="h-4 w-4 animate-spin" /> : savedFlash ? <CheckCircle2 className="h-4 w-4" /> : <Save className="h-4 w-4" />}
          {savedFlash ? "Saved" : saving ? "Saving…" : "Save Changes"}
        </button>
      </div>

      {showAddModal && <AddKpiModal deptId={deptId} workstations={workstations} onAdd={addKpi} onClose={() => setShowAddModal(false)} />}
    </div>
  );
}

/* ============================================================================
   EXCEL EDITOR MODAL
   ============================================================================ */
function ExcelEditorModal({ allData, onUpdateAllData, onClose }) {
  const toast = useToast();
  const [mode, setMode] = useState("add"); // "add" or "delete"
  const [target, setTarget] = useState("row"); // "row" or "column"

  // Form state: Add Row
  const [isManualDept, setIsManualDept] = useState(false);
  const [newDeptName, setNewDeptName] = useState("");
  const [selectedDept, setSelectedDept] = useState(DEPARTMENT_IDS[0]);
  const [isManualWorkstation, setIsManualWorkstation] = useState(false);
  const [workstation, setWorkstation] = useState("");
  const [leader, setLeader] = useState("");
  const [kpiName, setKpiName] = useState("");
  const [uom, setUom] = useState("");
  const [baseline, setBaseline] = useState("");
  const [commitment, setCommitment] = useState("");
  const existingMonths = useMemo(() => allMonthsAcross(allData), [allData]);
  const [monthlyVals, setMonthlyVals] = useState({});
  const [rowPosition, setRowPosition] = useState("at-end"); // "at-start", "at-end", "after-kpi"
  const [rowPositionKpiId, setRowPositionKpiId] = useState("");

  // Form state: Add Column
  const [newMonthYear, setNewMonthYear] = useState("2026-06");
  const [newColVals, setNewColVals] = useState({}); // { kpiId: value }
  const [colPosition, setColPosition] = useState("at-end"); // "at-start", "at-end", "after-month"
  const [colPositionMonth, setColPositionMonth] = useState("");

  // Form state: Delete Row
  const [deleteDept, setDeleteDept] = useState(DEPARTMENT_IDS[0]);
  const [deleteKpiId, setDeleteKpiId] = useState("");

  // Form state: Delete Column
  const [deleteMonth, setDeleteMonth] = useState(existingMonths[0] || "");

  // Reset/sync state when dependencies change
  const deptKpis = useMemo(() => allData[selectedDept] || [], [allData, selectedDept]);
  const deleteDeptKpis = useMemo(() => allData[deleteDept] || [], [allData, deleteDept]);

  const existingWorkstations = useMemo(() => {
    if (isManualDept || !allData[selectedDept]) return [];
    const set = new Set();
    allData[selectedDept].forEach(kpi => {
      if (kpi.workstation) set.add(kpi.workstation.trim());
    });
    return Array.from(set);
  }, [allData, selectedDept, isManualDept]);

  useEffect(() => {
    if (existingWorkstations.length > 0) {
      setIsManualWorkstation(false);
      setWorkstation(existingWorkstations[0]);
    } else {
      setIsManualWorkstation(true);
      setWorkstation("");
    }
  }, [existingWorkstations]);

  useEffect(() => {
    if (deptKpis.length > 0) {
      setRowPositionKpiId(deptKpis[0].id);
    } else {
      setRowPositionKpiId("");
    }
  }, [deptKpis]);

  useEffect(() => {
    if (deleteDeptKpis.length > 0) {
      setDeleteKpiId(deleteDeptKpis[0].id);
    } else {
      setDeleteKpiId("");
    }
  }, [deleteDeptKpis]);

  useEffect(() => {
    if (existingMonths.length > 0) {
      if (!existingMonths.includes(colPositionMonth)) {
        setColPositionMonth(existingMonths[existingMonths.length - 1] || existingMonths[0]);
      }
      if (!existingMonths.includes(deleteMonth)) {
        setDeleteMonth(existingMonths[0]);
      }
    }
  }, [existingMonths, colPositionMonth, deleteMonth]);

  // Reset target tab to row if switching from delete to add while on dept
  useEffect(() => {
    if (mode === "add" && target === "dept") {
      setTarget("row");
    }
  }, [mode, target]);

  const handleDownload = async () => {
    // Deep clone allData to prevent mutating state directly
    const nextData = JSON.parse(JSON.stringify(allData));

    let targetDept = selectedDept;

    if (mode === "add" && target === "row") {
      if (isManualDept) {
        const name = newDeptName.trim();
        if (!name) {
          toast("Please enter a department name", "error");
          return;
        }
        // Generate alphanumeric ID
        const newId = name.replace(/[^a-zA-Z0-9]/g, "");
        if (!newId) {
          toast("Invalid department name", "error");
          return;
        }
        if (!DEPARTMENT_IDS.includes(newId)) {
          DEPARTMENT_IDS.push(newId);
          DEPT_META[newId] = {
            name: name,
            short: name.slice(0, 16),
            icon: "Layers",
            accent: "orange"
          };
          localStorage.setItem("ui:department-ids", JSON.stringify(DEPARTMENT_IDS));
          // Store custom metadata
          const customs = {};
          DEPARTMENT_IDS.filter(id => !["PlateMill", "Raipur", "SPM", "Rail Mill", "BF-2", "BF-1", "SMS-2", "SMS-3", "RMH-1", "RMH-3"].includes(id)).forEach(id => {
            customs[id] = {
              name: DEPT_META[id].name,
              short: DEPT_META[id].short,
              icon: "Layers",
              accent: "orange"
            };
          });
          localStorage.setItem("ui:custom-dept-meta", JSON.stringify(customs));
        }
        targetDept = newId;
        if (!nextData[newId]) nextData[newId] = [];
      }

      if (!workstation.trim() || !kpiName.trim()) {
        toast("Please fill in workstation and KPI name", "error");
        return;
      }

      const newKpi = {
        id: `kpi-new-${Date.now()}`,
        department: targetDept,
        workstation: workstation.trim(),
        leader: leader.trim(),
        inceptionDate: null,
        kpiName: kpiName.trim(),
        uom: uom.trim(),
        goodnessIndicator: null,
        baseline: baseline.trim() || null,
        commitment: commitment.trim() || null,
        monthly: {}
      };

      existingMonths.forEach(m => {
        const val = monthlyVals[m];
        if (val !== undefined && val !== "") {
          newKpi.monthly[m] = isNaN(Number(val)) ? val : Number(val);
        }
      });

      // Insert at target position
      const list = nextData[targetDept] || [];
      if (rowPosition === "at-start") {
        list.unshift(newKpi);
      } else if (rowPosition === "after-kpi" && rowPositionKpiId && !isManualDept) {
        const idx = list.findIndex(k => k.id === rowPositionKpiId);
        if (idx !== -1) {
          list.splice(idx + 1, 0, newKpi);
        } else {
          list.push(newKpi);
        }
      } else {
        list.push(newKpi);
      }
      nextData[targetDept] = list;

      await onUpdateAllData(nextData);
      exportExcelReport(nextData);
      toast("Row added and Excel sheet downloaded", "success");
      onClose();
    } 
    else if (mode === "add" && target === "column") {
      if (!/^\d{4}-\d{2}$/.test(newMonthYear)) {
        toast("Please specify a valid month in YYYY-MM format", "error");
        return;
      }
      if (existingMonths.includes(newMonthYear)) {
        toast("This month column already exists", "error");
        return;
      }
      // Add column with values
      DEPARTMENT_IDS.forEach(dept => {
        if (!nextData[dept]) nextData[dept] = [];
        nextData[dept].forEach(kpi => {
          const val = newColVals[kpi.id];
          if (val !== undefined && val !== "") {
            kpi.monthly[newMonthYear] = isNaN(Number(val)) ? val : Number(val);
          } else {
            kpi.monthly[newMonthYear] = "";
          }
        });
      });

      // Update custom month order in local storage
      const currentOrder = getSortedMonthsSync(existingMonths);
      if (!currentOrder.includes(newMonthYear)) {
        if (colPosition === "at-start") {
          currentOrder.unshift(newMonthYear);
        } else if (colPosition === "after-month" && colPositionMonth) {
          const idx = currentOrder.indexOf(colPositionMonth);
          if (idx !== -1) {
            currentOrder.splice(idx + 1, 0, newMonthYear);
          } else {
            currentOrder.push(newMonthYear);
          }
        } else {
          currentOrder.push(newMonthYear);
        }
        localStorage.setItem("ui:month-order", JSON.stringify(currentOrder));
      }

      await onUpdateAllData(nextData);
      exportExcelReport(nextData);
      toast("Column added and Excel sheet downloaded", "success");
      onClose();
    } 
    else if (mode === "delete" && target === "row") {
      if (!deleteKpiId) {
        toast("No KPI selected to delete", "error");
        return;
      }
      nextData[deleteDept] = nextData[deleteDept].filter(k => k.id !== deleteKpiId);
      await onUpdateAllData(nextData);
      exportExcelReport(nextData);
      toast("Row deleted and Excel sheet downloaded", "success");
      onClose();
    } 
    else if (mode === "delete" && target === "column") {
      if (!deleteMonth) {
        toast("No month selected to delete", "error");
        return;
      }
      DEPARTMENT_IDS.forEach(dept => {
        if (nextData[dept]) {
          nextData[dept].forEach(kpi => {
            if (kpi.monthly) {
              delete kpi.monthly[deleteMonth];
            }
          });
        }
      });
      await onUpdateAllData(nextData);
      exportExcelReport(nextData);
      toast("Column deleted and Excel sheet downloaded", "success");
      onClose();
    }
    else if (mode === "delete" && target === "dept") {
      if (!deleteDept) {
        toast("No department selected to delete", "error");
        return;
      }
      // Remove from nextData
      delete nextData[deleteDept];

      // Update DEPARTMENT_IDS registry
      const nextDeptIds = DEPARTMENT_IDS.filter(id => id !== deleteDept);
      DEPARTMENT_IDS.length = 0; // Clear array
      nextDeptIds.forEach(id => DEPARTMENT_IDS.push(id)); // Refill
      localStorage.setItem("ui:department-ids", JSON.stringify(DEPARTMENT_IDS));
      
      // Update custom metadata if needed
      const customs = JSON.parse(localStorage.getItem("ui:custom-dept-meta") || "{}");
      if (customs[deleteDept]) {
        delete customs[deleteDept];
        localStorage.setItem("ui:custom-dept-meta", JSON.stringify(customs));
      }
      
      // Clear key in window.storage
      await window.storage.set(`dept:${deleteDept}`, "", true);

      await onUpdateAllData(nextData);
      exportExcelReport(nextData);
      toast("Department deleted and Excel sheet downloaded", "success");
      onClose();
    }
  };

  return (
    <div className="fixed inset-0 bg-slate-900/50 backdrop-blur-sm flex items-center justify-center p-4 z-50" onClick={onClose}>
      <div className="bg-white rounded-2xl shadow-2xl w-full max-w-2xl max-h-[90vh] flex flex-col overflow-hidden" onClick={e => e.stopPropagation()}>
        
        {/* Header */}
        <div className="px-6 py-4 border-b border-slate-100 flex items-center justify-between bg-slate-50 shrink-0">
          <div className="flex items-center gap-2">
            <Database className="h-5 w-5 text-indigo-600" />
            <div>
              <h3 className="text-base font-bold text-slate-800">Excel Sheet Row & Column Manager</h3>
              <p className="text-xs text-slate-400">Modify the data grid structure and download the spreadsheet</p>
            </div>
          </div>
          <button onClick={onClose} className="p-1 rounded-lg hover:bg-slate-200"><X className="h-4 w-4 text-slate-400" /></button>
        </div>

        {/* Tab Selector */}
        <div className="px-6 py-3 border-b border-slate-100 flex items-center justify-between gap-4 shrink-0 bg-slate-50/50">
          <div className="flex rounded-lg border border-slate-200 overflow-hidden text-xs">
            <button onClick={() => setMode("add")} className={`px-4 py-2 font-semibold ${mode === "add" ? "bg-indigo-600 text-white" : "bg-white text-slate-600 hover:bg-slate-50"}`}>Add Data</button>
            <button onClick={() => setMode("delete")} className={`px-4 py-2 font-semibold ${mode === "delete" ? "bg-indigo-600 text-white" : "bg-white text-slate-600 hover:bg-slate-50"}`}>Delete Data</button>
          </div>
          <div className="flex rounded-lg border border-slate-200 overflow-hidden text-xs">
            <button onClick={() => setTarget("row")} className={`px-4 py-2 font-semibold ${target === "row" ? "bg-indigo-600 text-white" : "bg-white text-slate-600 hover:bg-slate-50"}`}>Row (KPI)</button>
            <button onClick={() => setTarget("column")} className={`px-4 py-2 font-semibold ${target === "column" ? "bg-indigo-600 text-white" : "bg-white text-slate-600 hover:bg-slate-50"}`}>Column (Month)</button>
            {mode === "delete" && (
              <button onClick={() => setTarget("dept")} className={`px-4 py-2 font-semibold ${target === "dept" ? "bg-indigo-600 text-white" : "bg-white text-slate-600 hover:bg-slate-50"}`}>Department</button>
            )}
          </div>
        </div>

        {/* Scrollable Form Body */}
        <div className="flex-1 overflow-y-auto p-6 space-y-5">
          
          {/* Mode: ADD, Target: ROW */}
          {mode === "add" && target === "row" && (
            <div className="space-y-5">
              <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
                
                {/* Department Field */}
                <div>
                  <div className="flex items-center gap-2 mb-1 justify-between">
                    <label className="block text-xs font-semibold text-slate-600">Department</label>
                    <button type="button" onClick={() => setIsManualDept(!isManualDept)} className="text-[10px] text-indigo-600 hover:text-indigo-800 hover:underline font-bold transition-all">
                      {isManualDept ? "Select Existing" : "➕ Add New"}
                    </button>
                  </div>
                  {isManualDept ? (
                    <input value={newDeptName} onChange={e => setNewDeptName(e.target.value)} placeholder="Enter new department name" className="w-full rounded-lg border border-slate-200 px-3 py-2 text-sm focus:ring-2 focus:ring-indigo-400" />
                  ) : (
                    <select value={selectedDept} onChange={e => setSelectedDept(e.target.value)} className="w-full rounded-lg border border-slate-200 px-3 py-2 text-sm focus:ring-2 focus:ring-indigo-400">
                      {DEPARTMENT_IDS.map(id => <option key={id} value={id}>{DEPT_META[id]?.name || id}</option>)}
                    </select>
                  )}
                </div>

                <div>
                  <div className="flex items-center gap-2 mb-1 justify-between">
                    <label className="block text-xs font-semibold text-slate-600">Workstation *</label>
                    {!isManualDept && existingWorkstations.length > 0 && (
                      <button type="button" onClick={() => setIsManualWorkstation(!isManualWorkstation)} className="text-[10px] text-indigo-600 hover:text-indigo-800 hover:underline font-bold transition-all">
                        {isManualWorkstation ? "Select Existing" : "➕ Add New"}
                      </button>
                    )}
                  </div>
                  {isManualWorkstation ? (
                    <input value={workstation} onChange={e => setWorkstation(e.target.value)} placeholder="Enter new workstation name" className="w-full rounded-lg border border-slate-200 px-3 py-2 text-sm focus:ring-2 focus:ring-indigo-400" />
                  ) : (
                    <select value={workstation} onChange={e => setWorkstation(e.target.value)} className="w-full rounded-lg border border-slate-200 px-3 py-2 text-sm focus:ring-2 focus:ring-indigo-400">
                      {existingWorkstations.map(ws => <option key={ws} value={ws}>{ws}</option>)}
                    </select>
                  )}
                </div>
                <div>
                  <label className="block text-xs font-semibold text-slate-600 mb-1">Leader Name</label>
                  <input value={leader} onChange={e => setLeader(e.target.value)} placeholder="e.g. John Doe" className="w-full rounded-lg border border-slate-200 px-3 py-2 text-sm focus:ring-2 focus:ring-indigo-400" />
                </div>
                <div>
                  <label className="block text-xs font-semibold text-slate-600 mb-1">KPI Name *</label>
                  <input value={kpiName} onChange={e => setKpiName(e.target.value)} placeholder="e.g. Yield Rate >98%" className="w-full rounded-lg border border-slate-200 px-3 py-2 text-sm focus:ring-2 focus:ring-indigo-400" />
                </div>
                <div>
                  <label className="block text-xs font-semibold text-slate-600 mb-1">Unit of Measure (UoM)</label>
                  <input value={uom} onChange={e => setUom(e.target.value)} placeholder="e.g. %, MT, Min" className="w-full rounded-lg border border-slate-200 px-3 py-2 text-sm focus:ring-2 focus:ring-indigo-400" />
                </div>
                <div>
                  <label className="block text-xs font-semibold text-slate-600 mb-1">Baseline Value</label>
                  <input value={baseline} onChange={e => setBaseline(e.target.value)} placeholder="e.g. 92" className="w-full rounded-lg border border-slate-200 px-3 py-2 text-sm focus:ring-2 focus:ring-indigo-400" />
                </div>
                <div>
                  <label className="block text-xs font-semibold text-slate-600 mb-1">Commitment Target</label>
                  <input value={commitment} onChange={e => setCommitment(e.target.value)} placeholder="e.g. 95" className="w-full rounded-lg border border-slate-200 px-3 py-2 text-sm focus:ring-2 focus:ring-indigo-400" />
                </div>
                <div>
                  <label className="block text-xs font-semibold text-slate-600 mb-1">Row Placement Position</label>
                  <select value={rowPosition} onChange={e => setRowPosition(e.target.value)} className="w-full rounded-lg border border-slate-200 px-3 py-2 text-sm focus:ring-2 focus:ring-indigo-400">
                    <option value="at-end">At the end of department list</option>
                    <option value="at-start">At the beginning of department list</option>
                    {deptKpis.length > 0 && <option value="after-kpi">Insert after specific KPI</option>}
                  </select>
                </div>
                {rowPosition === "after-kpi" && deptKpis.length > 0 && (
                  <div className="md:col-span-2">
                    <label className="block text-xs font-semibold text-slate-600 mb-1">Insert After KPI</label>
                    <select value={rowPositionKpiId} onChange={e => setRowPositionKpiId(e.target.value)} className="w-full rounded-lg border border-slate-200 px-3 py-2 text-sm focus:ring-2 focus:ring-indigo-400">
                      {deptKpis.map(kpi => (
                        <option key={kpi.id} value={kpi.id}>[{kpi.workstation}] {kpi.kpiName}</option>
                      ))}
                    </select>
                  </div>
                )}
              </div>

              {/* Monthly actual inputs */}
              <div className="border-t border-slate-100 pt-4">
                <h4 className="text-xs font-bold text-slate-700 mb-2 uppercase tracking-wide">Enter Monthly Actuals History</h4>
                <p className="text-[11px] text-slate-400 mb-4">Input actual logged data values for existing months if available.</p>
                <div className="grid grid-cols-2 sm:grid-cols-3 md:grid-cols-4 gap-3">
                  {existingMonths.map(m => (
                    <div key={m}>
                      <label className="block text-[10px] font-semibold text-slate-500 mb-0.5">{monthLabel(m)} ({m})</label>
                      <input value={monthlyVals[m] ?? ""} onChange={e => setMonthlyVals(p => ({ ...p, [m]: e.target.value }))} placeholder="—" className="w-full rounded border border-slate-200 px-2.5 py-1.5 text-xs focus:ring-1 focus:ring-indigo-400 text-center" />
                    </div>
                  ))}
                </div>
              </div>
            </div>
          )}

          {/* Mode: ADD, Target: COLUMN */}
          {mode === "add" && target === "column" && (
            <div className="space-y-5">
              
              {/* Column Settings and Placement */}
              <div className="grid grid-cols-1 md:grid-cols-2 gap-4 bg-slate-50/50 p-4 rounded-xl border border-slate-100">
                <div>
                  <label className="block text-xs font-semibold text-slate-600 mb-1">New Month (YYYY-MM) *</label>
                  <input type="month" value={newMonthYear} onChange={e => setNewMonthYear(e.target.value)} className="w-full rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm focus:ring-2 focus:ring-indigo-400" />
                </div>
                <div>
                  <label className="block text-xs font-semibold text-slate-600 mb-1">Column Position Placement</label>
                  <select value={colPosition} onChange={e => setColPosition(e.target.value)} className="w-full rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm focus:ring-2 focus:ring-indigo-400">
                    <option value="at-end">At the end (rightmost)</option>
                    <option value="at-start">At the beginning (leftmost)</option>
                    {existingMonths.length > 0 && <option value="after-month">After an existing month</option>}
                  </select>
                </div>
                {colPosition === "after-month" && existingMonths.length > 0 && (
                  <div className="md:col-span-2">
                    <label className="block text-xs font-semibold text-slate-600 mb-1">Insert After Month</label>
                    <select value={colPositionMonth} onChange={e => setColPositionMonth(e.target.value)} className="w-full max-w-xs rounded-lg border border-slate-200 bg-white px-3 py-2 text-sm focus:ring-2 focus:ring-indigo-400">
                      {existingMonths.map(m => (
                        <option key={m} value={m}>{monthLabel(m)} ({m})</option>
                      ))}
                    </select>
                  </div>
                )}
              </div>

              <div className="border-t border-slate-100 pt-4">
                <h4 className="text-xs font-bold text-slate-700 mb-2 uppercase tracking-wide">Enter KPI actuals for {monthLabel(newMonthYear)}</h4>
                <p className="text-[11px] text-slate-400 mb-4">Input values for the new column column across any department and workstation below.</p>
                
                <div className="space-y-4 max-h-80 overflow-y-auto pr-2">
                  {DEPARTMENT_IDS.map(deptId => {
                    const meta = DEPT_META[deptId];
                    const kpis = allData[deptId] || [];
                    if (kpis.length === 0) return null;
                    return (
                      <div key={deptId} className="border border-slate-100 rounded-xl overflow-hidden">
                        <div className="bg-slate-50 px-3 py-1.5 text-xs font-bold text-slate-700">{meta?.name || deptId}</div>
                        <div className="divide-y divide-slate-100">
                          {kpis.map(kpi => (
                            <div key={kpi.id} className="p-3 flex flex-col sm:flex-row sm:items-center justify-between gap-3 text-sm">
                              <div className="min-w-0">
                                <div className="font-semibold text-slate-800 truncate">{kpi.kpiName}</div>
                                <div className="text-xs text-slate-400">{kpi.workstation} · {kpi.leader}</div>
                              </div>
                              <div className="flex items-center gap-2 shrink-0">
                                <span className="text-xs text-slate-400">{kpi.uom}</span>
                                <input value={newColVals[kpi.id] ?? ""} onChange={e => setNewColVals(p => ({ ...p, [kpi.id]: e.target.value }))} placeholder="—" className="w-24 rounded border border-slate-200 px-2 py-1 text-xs text-center focus:ring-1 focus:ring-indigo-400" />
                              </div>
                            </div>
                          ))}
                        </div>
                      </div>
                    );
                  })}
                </div>
              </div>
            </div>
          )}

          {/* Mode: DELETE, Target: ROW */}
          {mode === "delete" && target === "row" && (
            <div className="space-y-4">
              <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
                <div>
                  <label className="block text-xs font-semibold text-slate-600 mb-1">Select Department</label>
                  <select value={deleteDept} onChange={e => setDeleteDept(e.target.value)} className="w-full rounded-lg border border-slate-200 px-3 py-2 text-sm focus:ring-2 focus:ring-indigo-400">
                    {DEPARTMENT_IDS.map(id => <option key={id} value={id}>{DEPT_META[id]?.name || id}</option>)}
                  </select>
                </div>
                <div>
                  <label className="block text-xs font-semibold text-slate-600 mb-1">Select KPI to Delete</label>
                  <select value={deleteKpiId} onChange={e => setDeleteKpiId(e.target.value)} className="w-full rounded-lg border border-slate-200 px-3 py-2 text-sm focus:ring-2 focus:ring-indigo-400">
                    {deleteDeptKpis.length === 0 ? <option value="">No KPIs in this department</option> : deleteDeptKpis.map(kpi => (
                      <option key={kpi.id} value={kpi.id}>[{kpi.workstation}] {truncateLabel(kpi.kpiName, 40)}</option>
                    ))}
                  </select>
                </div>
              </div>
              {deleteKpiId && (
                <div className="rounded-xl bg-red-50 border border-red-200 p-4 text-xs text-red-800 flex items-start gap-2">
                  <AlertTriangle className="h-4 w-4 shrink-0 mt-0.5" />
                  <div>
                    <span className="font-bold">Warning:</span> Deleting this row will remove the KPI and all its monthly data history from the active dataset and the exported Excel sheets.
                  </div>
                </div>
              )}
              {deleteKpiId && (
                <div className="pt-2 flex justify-end">
                  <button onClick={handleDownload} className="inline-flex items-center gap-2 px-4 py-2 rounded-xl text-xs font-bold bg-red-600 text-white hover:bg-red-700 shadow transition-colors">
                    <Trash2 className="h-3.5 w-3.5" /> Confirm and Delete Row
                  </button>
                </div>
              )}
            </div>
          )}

          {/* Mode: DELETE, Target: COLUMN */}
          {mode === "delete" && target === "column" && (
            <div className="space-y-4">
              <div className="max-w-xs">
                <label className="block text-xs font-semibold text-slate-600 mb-1">Select Month Column to Delete</label>
                <select value={deleteMonth} onChange={e => setDeleteMonth(e.target.value)} className="w-full rounded-lg border border-slate-200 px-3 py-2 text-sm focus:ring-2 focus:ring-indigo-400">
                  {existingMonths.length === 0 ? <option value="">No monthly data columns available</option> : existingMonths.map(m => (
                    <option key={m} value={m}>{monthLabel(m)} ({m})</option>
                  ))}
                </select>
              </div>
              {deleteMonth && (
                <div className="rounded-xl bg-red-50 border border-red-200 p-4 text-xs text-red-800 flex items-start gap-2">
                  <AlertTriangle className="h-4 w-4 shrink-0 mt-0.5" />
                  <div>
                    <span className="font-bold">Warning:</span> Deleting this column will permanently remove the month **{monthLabel(deleteMonth)}** and all logged actual values for this month across all departments.
                  </div>
                </div>
              )}
              {deleteMonth && (
                <div className="pt-2 flex justify-end">
                  <button onClick={handleDownload} className="inline-flex items-center gap-2 px-4 py-2 rounded-xl text-xs font-bold bg-red-600 text-white hover:bg-red-700 shadow transition-colors">
                    <Trash2 className="h-3.5 w-3.5" /> Confirm and Delete Column
                  </button>
                </div>
              )}
            </div>
          )}

          {/* Mode: DELETE, Target: DEPARTMENT */}
          {mode === "delete" && target === "dept" && (
            <div className="space-y-4">
              <div className="max-w-xs">
                <label className="block text-xs font-semibold text-slate-600 mb-1">Select Department to Delete</label>
                <select value={deleteDept} onChange={e => setDeleteDept(e.target.value)} className="w-full rounded-lg border border-slate-200 px-3 py-2 text-sm focus:ring-2 focus:ring-indigo-400">
                  {DEPARTMENT_IDS.map(id => <option key={id} value={id}>{DEPT_META[id]?.name || id}</option>)}
                </select>
              </div>
              {deleteDept && (
                <div className="rounded-xl bg-red-50 border border-red-200 p-4 text-xs text-red-800 flex items-start gap-2">
                  <AlertTriangle className="h-4 w-4 shrink-0 mt-0.5" />
                  <div>
                    <span className="font-bold">Warning:</span> Deleting this department will remove it completely from the active dataset, sidebar, comparison graphs, and all exported worksheets. This will also delete all KPIs registered under this department.
                  </div>
                </div>
              )}
              {deleteDept && (
                <div className="pt-2 flex justify-end">
                  <button onClick={handleDownload} className="inline-flex items-center gap-2 px-4 py-2 rounded-xl text-xs font-bold bg-red-600 text-white hover:bg-red-700 shadow transition-colors">
                    <Trash2 className="h-3.5 w-3.5" /> Confirm and Delete Department
                  </button>
                </div>
              )}
            </div>
          )}

        </div>

        {/* Footer */}
        <div className="px-6 py-4 border-t border-slate-100 flex items-center justify-end gap-3 bg-slate-50 shrink-0">
          <button onClick={onClose} className="px-4 py-2 rounded-xl text-sm font-semibold border border-slate-200 bg-white text-slate-600 hover:bg-slate-50">Cancel</button>
          <button onClick={handleDownload} className={`inline-flex items-center gap-2 px-5 py-2 rounded-xl text-sm font-bold text-white shadow-md transition-all ${
            mode === "delete" ? "bg-red-600 hover:bg-red-700" : "bg-indigo-600 hover:bg-indigo-700"
          }`}>
            {mode === "delete" ? <Trash2 className="h-4 w-4" /> : <Download className="h-4 w-4" />}
            {mode === "delete" ? "Delete & Download Excel" : "Download Updated Excel"}
          </button>
        </div>

      </div>
    </div>
  );
}

/* ============================================================================
   APP SHELL
   ============================================================================ */
export default function App() {
  const [allData, setAllData] = useState(null);
  const [view, setView] = useState({ type: "common" });
  const [logDeptId, setLogDeptId] = useState(null);
  const [mobileNavOpen, setMobileNavOpen] = useState(false);
  const [roleMode, setRoleMode] = useState("management");
  const [leaderDept, setLeaderDept] = useState(null);
  const [dark, setDark] = useState(false);
  const [refreshing, setRefreshing] = useState(false);
  const [lastRefreshed, setLastRefreshed] = useState(null);
  /* Feature 4 — action items, loaded from + saved to window.storage */
  const [actionItems, setActionItems] = useState([]);
  const [toastMessage, setToastMessage] = useState(null);
  const [showExcelEditor, setShowExcelEditor] = useState(false);

  useEffect(() => {
    let timer;
    const handler = (e) => {
      setToastMessage(e.detail);
      if (timer) clearTimeout(timer);
      timer = setTimeout(() => setToastMessage(null), 3000);
    };
    window.addEventListener("show-toast", handler);
    return () => {
      window.removeEventListener("show-toast", handler);
      if (timer) clearTimeout(timer);
    };
  }, []);

  const fetchAll = useCallback(async () => {
    const result = {};
    for (const dept of DEPARTMENT_IDS) result[dept] = await loadDepartment(dept);
    setAllData(result);
    setLastRefreshed(new Date().toISOString());
    /* load action items */
    try {
      const r = await window.storage.get("tpm-actions", true);
      if (r?.value) setActionItems(JSON.parse(r.value));
    } catch (_e) {}
  }, []);

  useEffect(() => { fetchAll(); }, [fetchAll]);

  useEffect(() => {
    (async () => {
      try {
        const res = await window.storage.get("ui:darkMode", false);
        if (res && res.value === "1") setDark(true);
      } catch (e) { /* no preference saved yet */ }
      try {
        const res2 = await window.storage.get("ui:role", false);
        if (res2 && res2.value) {
          const parsed = JSON.parse(res2.value);
          if (parsed.roleMode) setRoleMode(parsed.roleMode);
          if (parsed.leaderDept) setLeaderDept(parsed.leaderDept);
        }
      } catch (e) { /* no preference saved yet */ }
    })();
  }, []);

  const persistRole = (nextRoleMode, nextLeaderDept) => {
    window.storage.set("ui:role", JSON.stringify({ roleMode: nextRoleMode, leaderDept: nextLeaderDept }), false).catch(() => {});
  };

  const chooseRoleMode = (mode) => {
    setRoleMode(mode);
    persistRole(mode, leaderDept);
  };

  const chooseLeaderDept = (id) => {
    setLeaderDept(id);
    persistRole(roleMode, id);
    if (id) { setLogDeptId(id); setView({ type: "log" }); }
  };

  const toggleDark = () => {
    setDark((d) => {
      const next = !d;
      window.storage.set("ui:darkMode", next ? "1" : "0", false).catch(() => {});
      return next;
    });
  };

  useEffect(() => {
    let prevTheme = dark;
    const before = () => { prevTheme = dark; setDark(false); };
    const after = () => setDark(prevTheme);
    window.addEventListener("beforeprint", before);
    window.addEventListener("afterprint", after);
    return () => {
      window.removeEventListener("beforeprint", before);
      window.removeEventListener("afterprint", after);
    };
  }, [dark]);

  const refreshAll = async () => {
    setRefreshing(true);
    await fetchAll();
    setTimeout(() => setRefreshing(false), 500);
  };

  const handleSaveDept = useCallback(async (deptId, data) => {
    await saveDepartment(deptId, data);
    setAllData((prev) => ({ ...prev, [deptId]: data }));
  }, []);

  const handleUpdateAllData = useCallback(async (nextAllData) => {
    for (const deptId of DEPARTMENT_IDS) {
      if (nextAllData[deptId]) {
        await saveDepartment(deptId, nextAllData[deptId]);
      }
    }
    setAllData(nextAllData);
  }, []);

  const handleSaveActionItems = useCallback(async (items) => {
    setActionItems(items);
    try { await window.storage.set("tpm-actions", JSON.stringify(items), true); }
    catch (_e) {}
  }, []);

  const openDept = (id) => { setView({ type: "department", id }); setMobileNavOpen(false); };
  const openLog = (id) => { setLogDeptId(id); setView({ type: "log" }); setMobileNavOpen(false); };
  const openLogDefault = () => {
    if (roleMode === "leader" && leaderDept) { setLogDeptId(leaderDept); setView({ type: "log" }); }
    else { setView({ type: "log" }); }
    setMobileNavOpen(false);
  };

  /* ── MUST be before the early return — React hooks cannot be after conditional return ── */
  const overallPlantHealth = useMemo(() => {
    if (!allData) return null;
    let green = 0, evaluated = 0;
    DEPARTMENT_IDS.forEach((id) => {
      (allData[id] || []).forEach((k) => {
        const s = computeStatus(k).status;
        if (s === "green" || s === "amber" || s === "red") { evaluated++; if (s === "green") green++; }
      });
    });
    return evaluated ? Math.round((green / evaluated) * 100) : null;
  }, [allData]);

  if (!allData) {
    return (
      <div className={`min-h-[480px] flex items-center justify-center ${dark ? "bg-slate-950" : "bg-slate-50"}`}>
        <div className="flex flex-col items-center gap-3 text-slate-400">
          <Loader2 className="h-7 w-7 animate-spin" />
          <span className="text-sm">Loading plant KPI data…</span>
        </div>
      </div>
    );
  }

  const deptHealthDot = (id) => {
    const kpis = allData[id] || [];
    let worst = "green";
    for (const k of kpis) {
      const s = computeStatus(k).status;
      if (s === "red") { worst = "red"; break; }
      if (s === "amber") worst = "amber";
    }
    return worst;
  };

  const NavContent = (
    <>
      <div className="px-4 py-4 flex items-center gap-2.5 border-b border-slate-800">
        <div className="h-9 w-9 rounded-lg bg-white flex items-center justify-center shrink-0 p-1">
          <img src={LOGO_DATA_URI} alt="Jindal Steel" className="max-h-full max-w-full object-contain" />
        </div>
        <div className="min-w-0">
          <div className="text-white font-semibold text-sm leading-tight truncate" style={{ fontFamily: "'Barlow Condensed', sans-serif" }}>{APP_NAME}</div>
          <div className="text-slate-400 text-[10.5px] leading-tight truncate">{APP_TAGLINE}</div>
        </div>
      </div>
      <nav className="flex-1 overflow-y-auto py-3 px-2 space-y-0.5">
        <NavItem icon={LayoutDashboard} label="Command Center" active={view.type === "common"} onClick={() => { setView({ type: "common" }); setMobileNavOpen(false); }} />
        <div className="px-3 pt-4 pb-1 text-[11px] font-semibold text-slate-500 uppercase tracking-wide">Departments</div>
        {DEPARTMENT_IDS.map((id) => {
          const meta = DEPT_META[id] || { name: id, short: id, icon: Layers, accent: "orange" };
          const Icon = (typeof meta.icon === "string" ? ICON_MAP[meta.icon] : meta.icon) || Layers;
          const dot = deptHealthDot(id);
          const dotClass = dot === "red" ? "bg-red-500" : dot === "amber" ? "bg-amber-500" : "bg-emerald-500";
          const isMine = roleMode === "leader" && leaderDept === id;
          return (
            <button key={id} onClick={() => openDept(id)}
              className={`w-full flex items-center gap-2.5 px-3 py-2 rounded-lg text-sm transition-colors ${view.type === "department" && view.id === id ? "bg-slate-800 text-white" : isMine ? "bg-orange-600/15 text-orange-300 ring-1 ring-orange-600/40" : "text-slate-300 hover:bg-slate-800/60"}`}>
              <Icon className="h-4 w-4 shrink-0" />
              <span className="flex-1 text-left truncate">{meta.short}</span>
              {isMine && <span className="text-[10px] uppercase tracking-wide text-orange-300/80 shrink-0">You</span>}
              <span className={`h-1.5 w-1.5 rounded-full ${dotClass} shrink-0`} />
            </button>
          );
        })}
        <div className="px-3 pt-4 pb-1 text-[11px] font-semibold text-slate-500 uppercase tracking-wide">Data Entry</div>
        <NavItem icon={ClipboardList} label="Log Monthly Data" active={view.type === "log"} onClick={openLogDefault} />
      </nav>
      <div className="px-3 py-3 border-t border-slate-800 text-[11px] text-slate-500">
        Browser trial mode — data is shared across everyone using this dashboard link.
      </div>
    </>
  );

  let body;
  if (view.type === "common") body = <CommonDashboard allData={allData} onOpenDept={openDept} actionItems={actionItems} onSaveActionItems={handleSaveActionItems} fetchAll={fetchAll} onOpenExcelEditor={() => setShowExcelEditor(true)} />;
  else if (view.type === "department") body = <DepartmentDashboard deptId={view.id} kpis={allData[view.id] || []} onLogData={openLog} />;
  else body = <LogDataPage key={logDeptId ?? "__picker__"} deptId={logDeptId} kpis={logDeptId ? (allData[logDeptId] || []) : []} onSave={handleSaveDept} onPickDept={(id) => setLogDeptId(id)} />;

  return (
    <ThemeContext.Provider value={dark}>
    <div className={`flex h-full min-h-[640px] ${dark ? "dark-mode bg-slate-950" : "bg-slate-50"}`} style={{ fontFamily: "'Inter', sans-serif" }}>
      <style>{GLOBAL_STYLE}</style>

      <aside className="hidden md:flex md:w-64 lg:w-72 flex-col bg-slate-900 shrink-0 no-print shadow-xl z-10">{NavContent}</aside>

      {mobileNavOpen && (
        <div className="fixed inset-0 z-40 md:hidden no-print">
          <div className="absolute inset-0 bg-black/40" onClick={() => setMobileNavOpen(false)} />
          <aside className="absolute left-0 top-0 h-full w-64 bg-slate-900 flex flex-col">{NavContent}</aside>
        </div>
      )}

      <div className="flex-1 flex flex-col min-w-0">
        <div className="md:hidden flex items-center gap-3 px-4 py-3 bg-slate-900 text-white no-print">
          <button onClick={() => setMobileNavOpen(true)}><Menu className="h-5 w-5" /></button>
          <div className="h-6 w-6 rounded bg-white flex items-center justify-center shrink-0 p-0.5">
            <img src={LOGO_DATA_URI} alt="Jindal Steel" className="max-h-full max-w-full object-contain" />
          </div>
          <span className="font-semibold text-sm" style={{ fontFamily: "'Barlow Condensed', sans-serif" }}>{APP_NAME}</span>
        </div>
        <div className={`flex items-center justify-end gap-2 px-4 sm:px-6 py-2.5 border-b flex-wrap ${dark ? "border-slate-800 bg-slate-900" : "border-slate-200 bg-white"} no-print`}>
          <button onClick={refreshAll} title="Refresh data" className={`p-1.5 rounded-lg mr-1 ${dark ? "text-slate-400 hover:bg-slate-800" : "text-slate-400 hover:bg-slate-100"}`}>
            <RefreshCw className={`h-4 w-4 ${refreshing ? "animate-spin" : ""}`} />
          </button>
          <button onClick={toggleDark} title="Toggle dark mode" className={`p-1.5 rounded-lg mr-1 ${dark ? "text-amber-300 hover:bg-slate-800" : "text-slate-500 hover:bg-slate-100"}`}>
            {dark ? <Sun className="h-4 w-4" /> : <Moon className="h-4 w-4" />}
          </button>
          {overallPlantHealth !== null && (
            <button onClick={() => setView({ type: "common" })} title="Overall plant health — go to Command Center"
              className={`hidden sm:inline-flex items-center gap-1.5 mr-2 px-2.5 py-1 rounded-full text-xs font-semibold ${
                overallPlantHealth >= 80 ? (dark ? "bg-emerald-500/15 text-emerald-300" : "bg-emerald-50 text-emerald-700 border border-emerald-200")
                : overallPlantHealth >= 50 ? (dark ? "bg-amber-500/15 text-amber-300" : "bg-amber-50 text-amber-700 border border-amber-200")
                : (dark ? "bg-red-500/15 text-red-300" : "bg-red-50 text-red-700 border border-red-200")
              }`}>
              <span className={`h-1.5 w-1.5 rounded-full ${overallPlantHealth >= 80 ? "bg-emerald-500" : overallPlantHealth >= 50 ? "bg-amber-500" : "bg-red-500"}`} />
              Plant Health {overallPlantHealth}%
            </button>
          )}
          <span className="text-xs text-slate-400 mr-1 hidden sm:inline">Viewing as</span>
          <div className={`inline-flex rounded-lg border overflow-hidden text-xs ${dark ? "border-slate-700" : "border-slate-200"}`}>
            <button onClick={() => chooseRoleMode("management")} className={`px-2.5 py-1.5 font-medium ${roleMode === "management" ? "bg-orange-600 text-white" : dark ? "bg-slate-900 text-slate-300" : "bg-white text-slate-600"}`}>Top Management</button>
            <button onClick={() => chooseRoleMode("leader")} className={`px-2.5 py-1.5 font-medium ${roleMode === "leader" ? "bg-orange-600 text-white" : dark ? "bg-slate-900 text-slate-300" : "bg-white text-slate-600"}`}>Department Leader</button>
          </div>
          {roleMode === "leader" && (
            <select value={leaderDept || ""} onChange={(e) => chooseLeaderDept(e.target.value || null)}
              className={`text-xs rounded-lg border px-2 py-1.5 font-medium ${dark ? "bg-slate-900 border-slate-700 text-slate-200" : "bg-white border-slate-200 text-slate-700"}`}>
              <option value="">Your department…</option>
              {DEPARTMENT_IDS.map((id) => <option key={id} value={id}>{DEPT_META[id]?.short || id}</option>)}
            </select>
          )}
        </div>
        <main className="flex-1 overflow-y-auto p-4 sm:p-6 lg:p-8 print-area">
          <div className="max-w-[1800px] mx-auto">{body}</div>
        </main>
      {toastMessage && (
        <div className={`fixed bottom-5 right-5 z-50 flex items-center gap-2.5 px-4.5 py-3 rounded-xl shadow-2xl text-white text-sm font-semibold transition-all duration-300 border ${
          toastMessage.type === "success" ? "bg-emerald-600 border-emerald-500" :
          toastMessage.type === "error" ? "bg-red-600 border-red-500" :
          "bg-slate-800 border-slate-700"
        }`}>
          {toastMessage.message}
        </div>
      )}
      {showExcelEditor && (
        <ExcelEditorModal
          allData={allData}
          onUpdateAllData={handleUpdateAllData}
          onClose={() => setShowExcelEditor(false)}
        />
      )}
      </div>
    </div>
    </ThemeContext.Provider>
  );
}

function NavItem({ icon: Icon, label, active, onClick }) {
  return (
    <button onClick={onClick} className={`w-full flex items-center gap-2.5 px-3 py-2 rounded-lg text-sm transition-colors ${active ? "bg-slate-800 text-white" : "text-slate-300 hover:bg-slate-800/60"}`}>
      <Icon className="h-4 w-4 shrink-0" />
      <span className="flex-1 text-left">{label}</span>
    </button>
  );
}
