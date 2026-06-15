import { useState, useRef, useCallback, useEffect } from "react";
import * as XLSX from "xlsx";
import {
  BarChart, Bar, LineChart, Line, AreaChart, Area, ComposedChart,
  PieChart, Pie, Cell,
  XAxis, YAxis, CartesianGrid, Tooltip, Legend,
  ResponsiveContainer, ReferenceLine
} from "recharts";

const T = {
  bg:"#050A12", sidebar:"#080F1C", card:"#0C1628", card2:"#0A1220",
  border:"#152035", border2:"#1E3050",
  orange:"#F97316", amber:"#FBBF24", green:"#22C55E", red:"#EF4444",
  blue:"#3B82F6", cyan:"#06B6D4", purple:"#A855F7", pink:"#EC4899",
  teal:"#14B8A6",
  text:"#E2E8F0", muted:"#4B6080", sub:"#7A95B8",
};

const nv = (v) => { const x = parseFloat(v); return isNaN(x) ? null : x; };
const fmt = (v, d=0) => v != null ? Number(v).toLocaleString("en-IN", { maximumFractionDigits: d }) : "–";
const fmtL = (v) => v != null ? `${Math.round(v).toLocaleString("en-IN")} MT` : "–";
const pct = (v, d=1) => v != null ? `${Number(v).toFixed(d)}%` : "–";
const nowStr = () => new Date().toLocaleString("en-IN", { day:"2-digit", month:"short", year:"numeric", hour:"2-digit", minute:"2-digit" });

function exportToExcel(data, stats, fileName) {
  const wb = XLSX.utils.book_new();

  // Sheet 1: Production
  const prodRows = data.production.monthly.map(m => ({
    Month: m.month,
    "SMS-2 Target": m.sms2_target, "SMS-2 Actual": m.sms2_actual, "SMS-2 Heats": m.sms2_heats, "SMS-2 Heat Size": m.sms2_heatsize, "SMS-2 Perf%": m.sms2_perf,
    "SMS-3 Target": m.sms3_target, "SMS-3 Actual": m.sms3_actual, "SMS-3 Heats": m.sms3_heats, "SMS-3 Perf%": m.sms3_perf,
    "SMS Total Target": m.smsc_target, "SMS Total Actual": m.smsc_actual, "SMS Total Heats": m.smsc_heats, "SMS Total Perf%": m.smsc_perf,
  }));
  if (data.production.totals) {
    prodRows.push({
      Month: "TOTAL",
      "SMS-2 Target": data.production.totals.sms2_target, "SMS-2 Actual": data.production.totals.sms2_actual, "SMS-2 Heats": data.production.totals.sms2_heats, "SMS-2 Heat Size":"", "SMS-2 Perf%": data.production.totals.sms2_perf,
      "SMS-3 Target":"", "SMS-3 Actual": data.production.totals.sms3_actual, "SMS-3 Heats": data.production.totals.sms3_heats, "SMS-3 Perf%": data.production.totals.sms3_perf,
      "SMS Total Target": data.production.totals.smsc_target, "SMS Total Actual": data.production.totals.smsc_actual, "SMS Total Heats": data.production.totals.smsc_heats, "SMS Total Perf%": data.production.totals.smsc_perf,
    });
  }
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(prodRows), "Production");

  // Sheet 2: Availability + OEE
  const availRows = data.avail.map(r => ({
    Day: r.day, "NOF Delay": r.nof_delay, "EAF2 Delay": r.eaf2_delay, "EAF3 Delay": r.eaf3_delay,
    "NOF Avail%": r.nof_avail, "EAF2 Avail%": r.eaf2_avail, "EAF3 Avail%": r.eaf3_avail,
    "Prod NOF": r.prod_nof, "Prod EAF2": r.prod_eaf2, "Prod EAF3": r.prod_eaf3, "Prod SMSC": r.prod_smsc,
    "Perf NOF": r.perf_nof, "Perf EAF2": r.perf_eaf2, "Perf EAF3": r.perf_eaf3,
    "OEE NOF": r.oee_nof, "OEE EAF2": r.oee_eaf2, "OEE EAF3": r.oee_eaf3, "OEE SMSC": r.oee_smsc,
    FTR: r.ftr, "FTD%": r.ftd,
  }));
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(availRows), "Availability-OEE");

  // Sheet 3: Energy
  const energyRows = data.energy.map(r => ({
    Day: r.day, "EAF2-EAF": r.eaf2_eaf, "EAF2-LRF": r.eaf2_lrf, "EAF2-AUX": r.eaf2_aux, "EAF2-Total": r.eaf2_tot,
    "NOF-EAF": r.nof_eaf, "NOF-LRF": r.nof_lrf, "NOF-AUX": r.nof_aux, "NOF-Total": r.nof_tot,
    "SMS2-Total": r.sms2_tot,
    "EAF3-EAF": r.eaf3_eaf, "EAF3-LRF": r.eaf3_lrf, "EAF3-AUX": r.eaf3_aux, "EAF3-Total": r.eaf3_tot,
    "SMSC-EAF": r.smsc_eaf, "SMSC-LRF": r.smsc_lrf, "SMSC-AUX": r.smsc_aux, "SMSC-Export": r.smsc_export, "SMSC-Total": r.smsc_tot,
    "Electrode-EAF": r.elec_eaf, "Electrode-LRF": r.elec_lrf,
  }));
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(energyRows), "Energy");

  // Sheet 4: Caster
  const casterRows = data.caster.map(r => ({
    Day: r.day, "Tap SMS": r.tap_sms, "Prod SMS": r.prod_sms,
    "EAF2 Heats": r.eaf2_heats, "NOF Heats": r.neof_heats,
    "CC BLM": r.cc_blm, "CC BEAM": r.cc_beam, "CC RND": r.cc_rnd, "CC SLB": r.cc_slb,
    "BC RND": r.bc_rnd, "BC BLM": r.bc_blm, "BC BLT": r.bc_blt, "Prod SMS2": r.prod_sms2,
    "EAF3 Heats": r.eaf3_heats, "SMS3 CC BLM": r.sms3_cc_blm, "SMS3 CC BEAM": r.sms3_cc_beam,
    "SMS3 CC RND": r.sms3_cc_rnd, "SMS3 BC BLT": r.sms3_bc_blt, "Prod SMS3": r.prod_sms3,
  }));
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(casterRows), "Caster");

  // Sheet 5: Slab
  const slabRows = data.slab.map(r => ({
    Date: r.date, "Production MT": r.production, "Availability%": r.availability,
    Performance: r.performance, "FTR Day%": r.ftr_day, OEE: r.oee, Remarks: r.remarks,
  }));
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(slabRows), "Slab");

  // Sheet 6: Charge Mix
  const chargeRows = data.charge.map(r => ({
    Day: r.day,
    "NOF Scrap": r.nof_scrap, "NOF BRQ": r.nof_brq, "NOF Skull": r.nof_skull,
    "NOF DRI-L": r.nof_dril, "NOF DRI-F": r.nof_drif, "NOF HM": r.nof_hm, "NOF Total": r.nof_total,
    "EAF2 Scrap": r.eaf2_scrap, "EAF2 BRQ": r.eaf2_brq, "EAF2 Skull": r.eaf2_skull,
    "EAF2 DRI-L": r.eaf2_dril, "EAF2 DRI-F": r.eaf2_drif, "EAF2 HM": r.eaf2_hm, "EAF2 Total": r.eaf2_total,
    "EAF3 Buckets": r.eaf3_buckets, "EAF3 Flux": r.eaf3_flux,
    "EAF3 DRI-L": r.eaf3_dril, "EAF3 DRI-F": r.eaf3_drif, "EAF3 HM": r.eaf3_hm, "EAF3 Total": r.eaf3_total,
    "Yield EAF2": r.yield_eaf2, "Yield NOF": r.yield_nof, "Yield EAF3": r.yield_eaf3, "Yield SMSC": r.yield_smsc,
  }));
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(chargeRows), "ChargeMix");

  // Sheet 7: KPI Summary
  const kpiRows = [
    ["Parameter","Value"],
    ["SMS Total Actual (MT)", stats.smsc_total_actual],
    ["SMS Total Target (MT)", stats.smsc_total_target],
    ["SMS Total Performance %", stats.smsc_total_perf],
    ["SMS-2 Performance %", stats.sms2_total_perf],
    ["SMS-3 Performance %", stats.sms3_total_perf],
    ["Avg NOF Availability %", stats.avg_nof_avail],
    ["Avg EAF-2 Availability %", stats.avg_eaf2_avail],
    ["Avg EAF-3 Availability %", stats.avg_eaf3_avail],
    ["Avg NOF OEE %", stats.avg_oee_nof],
    ["Avg EAF-2 OEE %", stats.avg_oee_eaf2],
    ["Avg EAF-3 OEE %", stats.avg_oee_eaf3],
    ["SMS Total OEE %", stats.avg_oee_smsc],
    ["Avg FTD Quality %", stats.avg_ftd],
    ["EAF-2 Avg Energy KwH/T", stats.avg_eaf2_energy],
    ["EAF-3 Avg Energy KwH/T", stats.avg_eaf3_energy],
    ["SMS Total Avg Energy KwH/T", stats.avg_smsc_energy],
    ["Electrode Consumption Kg/T", stats.avg_elec_eaf],
    ["Total Slab Production MT", stats.total_slab_prod],
    ["Slab Avg Availability %", stats.avg_slab_avail],
    ["NOF Yield %", stats.avg_yield_nof],
    ["EAF-2 Yield %", stats.avg_yield_eaf2],
    ["EAF-3 Yield %", stats.avg_yield_eaf3],
    ["SMS Total Yield %", stats.avg_yield_smsc],
  ];
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(kpiRows), "KPI Summary");

  const stamp = new Date().toISOString().slice(0,10);
  XLSX.writeFile(wb, `SMS_MIS_Export_${stamp}.xlsx`);
}

function detectAlerts(data, stats) {
  const alerts = [];
  // Availability alerts
  data.avail.forEach(r => {
    if (nv(r.nof_avail) != null && nv(r.nof_avail) < 75) alerts.push({sev:"red", area:"NOF Availability", day:r.day, msg:`Day ${r.day}: NOF Availability ${nv(r.nof_avail).toFixed(1)}% (< 75%)`});
    if (nv(r.eaf2_avail) != null && nv(r.eaf2_avail) < 75) alerts.push({sev:"red", area:"EAF-2 Availability", day:r.day, msg:`Day ${r.day}: EAF-2 Availability ${nv(r.eaf2_avail).toFixed(1)}% (< 75%)`});
    if (nv(r.eaf3_avail) != null && nv(r.eaf3_avail) < 75) alerts.push({sev:"red", area:"EAF-3 Availability", day:r.day, msg:`Day ${r.day}: EAF-3 Availability ${nv(r.eaf3_avail).toFixed(1)}% (< 75%)`});
    if (nv(r.ftd) != null && nv(r.ftd) < 75) alerts.push({sev:"amber", area:"FTD Quality", day:r.day, msg:`Day ${r.day}: FTD Quality ${nv(r.ftd).toFixed(1)}% (< 75%)`});
  });
  // Energy alerts
  data.energy.forEach(r => {
    if (nv(r.smsc_tot) != null && nv(r.smsc_tot) > 480) alerts.push({sev:"amber", area:"SMS Energy", day:r.day, msg:`Day ${r.day}: SMS Total Energy ${nv(r.smsc_tot).toFixed(0)} KwH/T (> 480 benchmark)`});
  });
  // Performance alert
  data.production.monthly.forEach(m => {
    if (nv(m.smsc_perf) != null && nv(m.smsc_perf) < 90) alerts.push({sev:"red", area:"Monthly Performance", day:m.month, msg:`${m.month}: SMS Total Performance ${nv(m.smsc_perf).toFixed(1)}% (< 90% target)`});
  });
  return alerts;
}

function parseExcel(workbook) {
  const sheets = workbook.SheetNames;
  const get = (name) => {
    const found = sheets.find(s => s.toLowerCase().replace(/[^a-z]/g,"").includes(name.toLowerCase().replace(/[^a-z]/g,"")));
    if (!found) return null;
    return XLSX.utils.sheet_to_json(workbook.Sheets[found], { header: 1, defval: null, raw: true });
  };

  let production = { monthly: [], totals: null };
  const prodRaw = get("Prod");
  if (prodRaw) {
    for (let i = 2; i <= 13; i++) {
      const r = prodRaw[i] || [];
      if (!r[0]) continue;
      production.monthly.push({
        month: String(r[0]).trim(),
        sms2_target: nv(r[1]), sms2_actual: nv(r[2]), sms2_heats: nv(r[3]), sms2_heatsize: nv(r[4]), sms2_perf: nv(r[5]),
        sms3_target: nv(r[8]), sms3_actual: nv(r[9]), sms3_heats: nv(r[10]), sms3_heatsize: nv(r[11]), sms3_perf: nv(r[12]),
        smsc_target: nv(r[15]), smsc_actual: nv(r[16]), smsc_heats: nv(r[17]), smsc_heatsize: nv(r[18]), smsc_perf: nv(r[19]),
      });
    }
    const t = prodRaw[14] || [];
    production.totals = {
      sms2_target: nv(t[1]), sms2_actual: nv(t[2]), sms2_heats: nv(t[3]), sms2_perf: nv(t[5]),
      sms3_actual: nv(t[9]), sms3_heats: nv(t[10]), sms3_perf: nv(t[12]),
      smsc_target: nv(t[15]), smsc_actual: nv(t[16]), smsc_heats: nv(t[17]), smsc_perf: nv(t[19]),
    };
  }

  let caster = [];
  const castRaw = get("Caster");
  if (castRaw) {
    for (let i = 2; i < castRaw.length; i++) {
      const r = castRaw[i] || [];
      const day = nv(r[1]);
      if (day == null || day < 1 || day > 31) continue;
      caster.push({
        day, tap_sms: nv(r[2]), prod_sms: nv(r[3]),
        eaf2_heats: nv(r[4]), neof_heats: nv(r[5]),
        cc_blm: nv(r[6]), cc_beam: nv(r[7]), cc_rnd: nv(r[8]), cc_slb: nv(r[9]),
        bc_rnd: nv(r[10]), bc_blm: nv(r[11]), bc_blt: nv(r[12]), prod_sms2: nv(r[13]),
        eaf3_heats: nv(r[16]), sms3_cc_blm: nv(r[17]), sms3_cc_beam: nv(r[18]),
        sms3_cc_rnd: nv(r[19]), sms3_bc_blt: nv(r[20]), prod_sms3: nv(r[21]),
      });
    }
  }

  let energy = [];
  const enRaw = get("Energy");
  if (enRaw) {
    for (let i = 2; i < enRaw.length; i++) {
      const r = enRaw[i] || [];
      const day = nv(r[0]);
      if (day == null || day < 1 || day > 31) continue;
      energy.push({
        day,
        eaf2_eaf: nv(r[1]), eaf2_lrf: nv(r[2]), eaf2_aux: nv(r[3]), eaf2_tot: nv(r[4]),
        nof_eaf: nv(r[6]), nof_lrf: nv(r[7]), nof_aux: nv(r[8]), nof_tot: nv(r[9]),
        sms2_tot: nv(r[14]),
        eaf3_eaf: nv(r[16]), eaf3_lrf: nv(r[17]), eaf3_aux: nv(r[18]), eaf3_tot: nv(r[19]),
        smsc_eaf: nv(r[21]), smsc_lrf: nv(r[22]), smsc_aux: nv(r[23]), smsc_export: nv(r[24]), smsc_tot: nv(r[25]),
        elec_eaf: nv(r[27]), elec_lrf: nv(r[28]),
      });
    }
  }

  let avail = [];
  const avRaw = get("AVAIL");
  if (avRaw) {
    for (let i = 2; i < avRaw.length; i++) {
      const r = avRaw[i] || [];
      const day = nv(r[47]);
      if (day == null || day < 1 || day > 31) continue;
      avail.push({
        day,
        nof_delay: nv(r[48]), eaf2_delay: nv(r[49]), eaf3_delay: nv(r[50]),
        nof_avail: nv(r[51]), eaf2_avail: nv(r[52]), eaf3_avail: nv(r[53]),
        prod_nof: nv(r[54]), prod_eaf2: nv(r[55]), prod_eaf3: nv(r[56]), prod_smsc: nv(r[57]),
        perf_nof: nv(r[58]), perf_eaf2: nv(r[59]), perf_eaf3: nv(r[60]),
        insp_total: nv(r[61]), ftr: nv(r[62]), ftd: nv(r[63]),
        oee_nof: nv(r[64]), oee_eaf2: nv(r[65]), oee_eaf3: nv(r[66]), oee_smsc: nv(r[67]),
      });
    }
  }

  let slab = [];
  const slabRaw = get("Slab");
  if (slabRaw) {
    for (let i = 1; i < slabRaw.length; i++) {
      const r = slabRaw[i] || [];
      if (!r[0] || !String(r[0]).includes("2025")) continue;
      const dateStr = String(r[0]).split(" ")[0];
      slab.push({
        date: dateStr, production: nv(r[1]), availability: nv(r[2]),
        performance: nv(r[3]), ftr_day: nv(r[4]), oee: nv(r[5]),
        remarks: r[9] ? String(r[9]).trim() : "",
      });
    }
  }

  let charge = [];
  const chgRaw = get("ChargeM") || get("Charge");
  if (chgRaw) {
    for (let i = 2; i < chgRaw.length; i++) {
      const r = chgRaw[i] || [];
      const day = nv(r[0]);
      if (day == null || day < 1 || day > 31) continue;
      charge.push({
        day,
        nof_scrap: nv(r[1]), nof_brq: nv(r[2]), nof_skull: nv(r[3]),
        nof_dril: nv(r[7]), nof_drif: nv(r[8]), nof_hm: nv(r[9]), nof_total: nv(r[10]),
        eaf2_scrap: nv(r[12]), eaf2_brq: nv(r[13]), eaf2_skull: nv(r[14]),
        eaf2_dril: nv(r[18]), eaf2_drif: nv(r[19]), eaf2_hm: nv(r[20]), eaf2_total: nv(r[21]),
        eaf3_buckets: nv(r[24]), eaf3_flux: nv(r[25]),
        eaf3_dril: nv(r[28]), eaf3_drif: nv(r[29]), eaf3_hm: nv(r[30]), eaf3_total: nv(r[31]),
        yield_eaf2: nv(r[34]), yield_nof: nv(r[35]), yield_eaf3: nv(r[36]), yield_smsc: nv(r[37]),
      });
    }
  }

  return { production, caster, energy, avail, slab, charge };
}

function computeStats(data) {
  const { production, caster, energy, avail, slab, charge } = data;
  const avg = (arr, key) => {
    const valid = arr.map(r => nv(r[key])).filter(v => v != null && v > 0);
    return valid.length ? valid.reduce((a,b)=>a+b,0)/valid.length : null;
  };
  const sum = (arr, key) => arr.map(r => nv(r[key]) || 0).reduce((a,b)=>a+b,0);
  const mavg = (key) => {
    const valid = avail.map(r=>nv(r[key])).filter(v=>v!=null);
    return valid.length ? valid.reduce((a,b)=>a+b,0)/valid.length : null;
  };
  const completedMonths = production.monthly.filter(m => m.smsc_actual != null && m.smsc_actual > 0);
  const lastMonth = completedMonths.slice(-1)[0];
  const bestMonth = completedMonths.reduce((b,m)=>m.smsc_perf>(b?.smsc_perf||0)?m:b, null);

  return {
    smsc_total_actual: production.totals?.smsc_actual,
    smsc_total_target: production.totals?.smsc_target,
    smsc_total_perf: production.totals?.smsc_perf,
    sms2_total_actual: production.totals?.sms2_actual,
    sms2_total_perf: production.totals?.sms2_perf,
    sms3_total_actual: production.totals?.sms3_actual,
    sms3_total_perf: production.totals?.sms3_perf,
    smsc_total_heats: production.totals?.smsc_heats,
    last_month: lastMonth, completed_months: completedMonths.length, best_month: bestMonth,
    avg_tap_sms: avg(caster,"tap_sms"), avg_prod_sms2: avg(caster,"prod_sms2"), avg_prod_sms3: avg(caster,"prod_sms3"),
    total_eaf2_heats: sum(caster,"eaf2_heats"), total_nof_heats: sum(caster,"neof_heats"), total_eaf3_heats: sum(caster,"eaf3_heats"),
    avg_eaf2_energy: avg(energy,"eaf2_tot"), avg_nof_energy: avg(energy,"nof_tot"),
    avg_eaf3_energy: avg(energy,"eaf3_tot"), avg_smsc_energy: avg(energy,"smsc_tot"),
    avg_elec_eaf: avg(energy,"elec_eaf"),
    avg_nof_avail: mavg("nof_avail"), avg_eaf2_avail: mavg("eaf2_avail"), avg_eaf3_avail: mavg("eaf3_avail"),
    avg_oee_nof: mavg("oee_nof"), avg_oee_eaf2: mavg("oee_eaf2"), avg_oee_eaf3: mavg("oee_eaf3"),
    avg_oee_smsc: mavg("oee_smsc"), avg_ftd: mavg("ftd"),
    total_slab_prod: sum(slab,"production"), avg_slab_avail: avg(slab,"availability"), avg_slab_oee: avg(slab,"oee"),
    avg_nof_hm: avg(charge,"nof_hm"), avg_eaf2_hm: avg(charge,"eaf2_hm"), avg_eaf3_hm: avg(charge,"eaf3_hm"),
    avg_nof_dri: (avg(charge,"nof_dril")||0)+(avg(charge,"nof_drif")||0),
    avg_yield_nof: avg(charge,"yield_nof"), avg_yield_eaf2: avg(charge,"yield_eaf2"),
    avg_yield_eaf3: avg(charge,"yield_eaf3"), avg_yield_smsc: avg(charge,"yield_smsc"),
    avg_flux: avg(charge,"eaf3_flux"),
  };
}

function Gauge({ value, max=100, label, size=110, target }) {
  const r=36, circumference=2*Math.PI*r;
  const stroke = circumference*(1-Math.min((value||0)/max,1));
  const col = value==null?T.muted:value>=(target||max*0.9)?T.green:value>=(target||max*0.9)*0.85?T.amber:T.red;
  return (
    <div style={{textAlign:"center"}}>
      <svg width={size} height={size} viewBox="0 0 100 100">
        <circle cx="50" cy="50" r={r} fill="none" stroke={T.border} strokeWidth={8} />
        <circle cx="50" cy="50" r={r} fill="none" stroke={col} strokeWidth={8}
          strokeDasharray={circumference} strokeDashoffset={stroke} strokeLinecap="round"
          transform="rotate(-90 50 50)"
          style={{transition:"stroke-dashoffset 1.2s ease",filter:`drop-shadow(0 0 5px ${col})`}} />
        {target && <circle cx="50" cy="50" r={r} fill="none" stroke={T.amber} strokeWidth={2}
          strokeDasharray={`2 ${circumference-2}`}
          strokeDashoffset={circumference*(1-Math.min(target/max,1))}
          transform="rotate(-90 50 50)" opacity={0.6} />}
        <text x="50" y="47" textAnchor="middle" fontSize="15" fontWeight="900" fill={col} fontFamily="Consolas,monospace">{value!=null?value.toFixed(1):"–"}</text>
        <text x="50" y="60" textAnchor="middle" fontSize="8" fill={T.muted}>/{max}%</text>
      </svg>
      <div style={{fontSize:9,color:T.muted,marginTop:-6,textTransform:"uppercase",letterSpacing:0.8}}>{label}</div>
    </div>
  );
}

function KPIBlock({label,value,sub,color=T.orange,icon,trend,target,unit="",grade}) {
  const gc=grade==="A"?T.green:grade==="B"?T.amber:grade==="C"?T.orange:grade==="D"?T.red:null;
  return (
    <div style={{background:T.card,border:`1px solid ${color}30`,borderRadius:12,padding:"14px 16px",position:"relative",overflow:"hidden",boxShadow:`0 4px 24px ${color}08`}}>
      <div style={{position:"absolute",top:-20,right:-20,width:70,height:70,background:`radial-gradient(circle,${color}18,transparent)`,borderRadius:"50%"}}/>
      {gc && <div style={{position:"absolute",top:10,right:10,background:`${gc}20`,color:gc,borderRadius:4,padding:"2px 7px",fontSize:10,fontWeight:800}}>{grade}</div>}
      <div style={{fontSize:9,color:T.muted,textTransform:"uppercase",letterSpacing:1.5,marginBottom:5}}>{icon&&<span style={{marginRight:4}}>{icon}</span>}{label}</div>
      <div style={{fontSize:24,fontWeight:900,color,fontFamily:"Consolas,monospace",lineHeight:1.1,marginBottom:4}}>{value}{unit}</div>
      {target && (
        <div style={{marginBottom:5}}>
          <div style={{display:"flex",justifyContent:"space-between",marginBottom:3}}>
            <span style={{fontSize:9,color:T.muted}}>vs Target: {target}{unit}</span>
            <span style={{fontSize:9,color:nv(value)>=nv(target)?T.green:T.amber}}>{nv(value)&&nv(target)?`${((nv(value)/nv(target))*100).toFixed(1)}%`:""}</span>
          </div>
          <div style={{height:4,background:T.border,borderRadius:2,overflow:"hidden"}}>
            <div style={{height:"100%",width:`${Math.min((nv(value)||0)/(nv(target)||1)*100,100)}%`,background:`linear-gradient(90deg,${color},${color}88)`,borderRadius:2,transition:"width 1s"}}/>
          </div>
        </div>
      )}
      {sub && <div style={{fontSize:10,color:T.sub,marginTop:2}}>{sub}</div>}
      {trend!=null && (
        <div style={{marginTop:6,display:"inline-flex",alignItems:"center",gap:3,background:trend>=0?`${T.green}18`:`${T.red}18`,borderRadius:20,padding:"2px 8px",fontSize:10,color:trend>=0?T.green:T.red,fontWeight:700}}>
          {trend>=0?"▲":"▼"} {Math.abs(trend).toFixed(1)}%
        </div>
      )}
    </div>
  );
}

const Tip = ({active,payload,label}) => {
  if(!active||!payload?.length) return null;
  return (
    <div style={{background:"#0C1628",border:`1px solid ${T.border2}`,borderRadius:8,padding:"10px 14px",fontSize:11}}>
      <div style={{color:T.amber,fontWeight:700,marginBottom:5}}>{label}</div>
      {payload.map((p,i)=>(
        <div key={i} style={{color:p.color,marginBottom:2}}>{p.name}: <b>{typeof p.value==="number"?p.value.toLocaleString("en-IN",{maximumFractionDigits:2}):p.value}</b></div>
      ))}
    </div>
  );
};

const SH = ({title,sub,color=T.orange}) => (
  <div style={{marginBottom:14}}>
    <div style={{display:"flex",alignItems:"center",gap:8}}>
      <div style={{width:3,height:20,background:`linear-gradient(${color},${T.amber})`,borderRadius:2}}/>
      <div style={{fontSize:15,fontWeight:800,color:T.text}}>{title}</div>
    </div>
    {sub && <div style={{marginLeft:11,fontSize:11,color:T.muted,marginTop:2}}>{sub}</div>}
  </div>
);

const RAG = ({value,targets}) => {
  const v=nv(value);
  if(v==null) return <span style={{color:T.muted}}>–</span>;
  const col=v>=targets[0]?T.green:v>=targets[1]?T.amber:T.red;
  const lbl=v>=targets[0]?"🟢 GREEN":v>=targets[1]?"🟡 AMBER":"🔴 RED";
  return <span style={{background:`${col}20`,color:col,borderRadius:5,padding:"2px 8px",fontSize:10,fontWeight:800}}>{lbl}</span>;
};

function UploadScreen({onLoad}) {
  const [drag,setDrag]=useState(false);
  const [err,setErr]=useState("");
  const ref=useRef();

  const process = (file) => {
    if(!file) return;
    if(!["xlsx","xls"].includes(file.name.split(".").pop().toLowerCase())) {setErr("Sirf .xlsx/.xls file!"); return;}
    const reader=new FileReader();
    reader.onload=(e)=>{
      try { const wb=XLSX.read(e.target.result,{type:"array",cellDates:true}); onLoad(parseExcel(wb),file.name); }
      catch(ex) { setErr("Parse error: "+ex.message); }
    };
    reader.readAsArrayBuffer(file);
  };

  return (
    <div style={{minHeight:"100vh",background:T.bg,display:"flex",alignItems:"center",justifyContent:"center",fontFamily:"Segoe UI,Tahoma,sans-serif"}}>
      <div style={{width:700,textAlign:"center"}}>
        <div style={{marginBottom:40}}>
          <div style={{fontSize:52,marginBottom:12}}>⚙️</div>
          <div style={{fontSize:34,fontWeight:900,background:`linear-gradient(90deg,${T.orange},${T.amber})`,WebkitBackgroundClip:"text",WebkitTextFillColor:"transparent",letterSpacing:1}}>
            SMS PRODUCTION (Raigarh) MIS
          </div>
          <div style={{fontSize:12,color:T.muted,letterSpacing:3,marginTop:8}}>JINDAL STEEL LIMITED · STEEL MELTING SHOP · FY 2025-26</div>
        </div>

        <div onDragOver={e=>{e.preventDefault();setDrag(true);}} onDragLeave={()=>setDrag(false)}
          onDrop={e=>{e.preventDefault();setDrag(false);process(e.dataTransfer.files[0]);}}
          onClick={()=>ref.current.click()}
          style={{border:`2px dashed ${drag?T.orange:T.border2}`,borderRadius:20,padding:"50px 40px",cursor:"pointer",
            background:drag?`${T.orange}08`:T.card,transition:"all 0.3s",position:"relative",overflow:"hidden"}}>
          <div style={{position:"absolute",top:0,left:0,right:0,height:3,background:drag?`linear-gradient(90deg,${T.orange},${T.amber})`:"transparent",transition:"background 0.3s"}}/>
          <div style={{fontSize:56,marginBottom:16}}>{drag?"📂":"📊"}</div>
          <div style={{fontSize:20,fontWeight:700,color:T.text,marginBottom:10}}>{drag?"File Drop Karo!":"Excel File Upload Karo"}</div>
          <div style={{fontSize:13,color:T.muted,marginBottom:20,lineHeight:2}}>
            Apna filled <strong style={{color:T.orange}}>TOC Production Report</strong> Excel file yahan drop karo<br/>
            ya click karo — <strong style={{color:T.sub}}>.xlsx / .xls</strong> supported
          </div>
          <div style={{display:"flex",gap:8,flexWrap:"wrap",justifyContent:"center",marginBottom:22}}>
            {["Prod-Yr25","Caster-Yr25","Energy-Yr25","AVAIL-Yr25","Slab-Yr25","Charge Mix-Yr25"].map(s=>(
              <span key={s} style={{background:T.border2,color:T.sub,borderRadius:6,padding:"4px 12px",fontSize:10,fontWeight:600}}>{s}</span>
            ))}
          </div>
          <div style={{display:"inline-block",background:`linear-gradient(135deg,${T.orange},${T.amber})`,borderRadius:10,padding:"13px 36px",color:"#050A12",fontWeight:800,fontSize:15}}>
            📂 Choose Excel File
          </div>
          <input ref={ref} type="file" accept=".xlsx,.xls" style={{display:"none"}} onChange={e=>process(e.target.files[0])}/>
        </div>

        {err && <div style={{marginTop:16,background:`${T.red}15`,border:`1px solid ${T.red}40`,borderRadius:8,padding:"10px 16px",color:T.red,fontSize:12}}>⚠️ {err}</div>}

        <div style={{marginTop:24,display:"grid",gridTemplateColumns:"repeat(3,1fr)",gap:12}}>
          {[{icon:"🔄",t:"Auto-Parse",d:"6 sheets automatic read"},{icon:"📊",t:"Live Charts",d:"18+ dynamic charts"},{icon:"🎯",t:"Smart KPIs + Gauges",d:"RAG status + Grade A-D"},{icon:"🔔",t:"Auto Alerts",d:"Threshold breach detection"},{icon:"📥",t:"Excel Export",d:"Full data + KPI summary"},{icon:"🖨️",t:"Print / PDF",d:"HOD-ready report layout"}].map((f,i)=>(
            <div key={i} style={{background:T.card,border:`1px solid ${T.border}`,borderRadius:10,padding:"16px"}}>
              <div style={{fontSize:24,marginBottom:6}}>{f.icon}</div>
              <div style={{fontSize:12,fontWeight:700,color:T.text}}>{f.t}</div>
              <div style={{fontSize:10,color:T.muted,marginTop:2}}>{f.d}</div>
            </div>
          ))}
        </div>
      </div>
    </div>
  );
}

function DashboardMain({data,fileName,onReset}) {
  const [tab,setTab]=useState("overview");
  const [search,setSearch]=useState("");
  const [showAlerts,setShowAlerts]=useState(false);
  const [drillDay,setDrillDay]=useState(null);
  const stats=computeStats(data);
  const {production,caster,energy,avail,slab,charge}=data;
  const avg=(arr,key)=>{const v=arr.map(r=>nv(r[key])).filter(v=>v!=null&&v>0);return v.length?v.reduce((a,b)=>a+b,0)/v.length:null;};
  const alerts = detectAlerts(data, stats);

  const prodChart=production.monthly.map(m=>({month:m.month?.substr(0,3),SMS2:nv(m.sms2_actual),SMS3:nv(m.sms3_actual),Target:nv(m.smsc_target),Perf:nv(m.smsc_perf)})).filter(m=>m.SMS2!=null||m.SMS3!=null);
  const perfChart=production.monthly.filter(m=>m.sms2_perf!=null).map(m=>({month:m.month?.substr(0,3),SMS2:nv(m.sms2_perf),SMS3:nv(m.sms3_perf),SMSC:nv(m.smsc_perf)}));
  const availChart=avail.slice(0,30).map(r=>({day:`D${r.day}`,NOF:nv(r.nof_avail),EAF2:nv(r.eaf2_avail),EAF3:nv(r.eaf3_avail)}));
  const oeeChart=avail.slice(0,20).map(r=>({day:`D${r.day}`,NOF:nv(r.oee_nof),EAF2:nv(r.oee_eaf2),EAF3:nv(r.oee_eaf3),SMSC:nv(r.oee_smsc)}));
  const energyChart=energy.slice(0,30).map(r=>({day:`D${r.day}`,"EAF-2":nv(r.eaf2_tot),NOF:nv(r.nof_tot),"EAF-3":nv(r.eaf3_tot),"SMS Total":nv(r.smsc_tot)}));
  const slabChart=slab.slice(-25).map(r=>({date:r.date?.substr(5),Prod:nv(r.production),Avail:nv(r.availability)}));
  const chargeChart=charge.slice(0,20).map(r=>({day:`D${r.day}`,"NOF HM%":nv(r.nof_hm),"EAF2 HM%":nv(r.eaf2_hm),"EAF3 HM%":nv(r.eaf3_hm)}));
  const yieldChart=charge.slice(0,20).map(r=>({day:`D${r.day}`,NOF:nv(r.yield_nof),EAF2:nv(r.yield_eaf2),EAF3:nv(r.yield_eaf3)}));
  const heatsChart=production.monthly.filter(m=>m.sms2_heats).map(m=>({month:m.month?.substr(0,3),SMS2:nv(m.sms2_heats),SMS3:nv(m.sms3_heats)}));

  const gradeOf=(v,g=100,b=90,c=80)=>v==null?"–":v>=g?"A":v>=b?"B":v>=c?"C":"D";

  const TABS=[
    {id:"overview",label:"🏠 Overview",c:T.orange},
    {id:"production",label:"📋 Production",c:T.purple},
    {id:"availability",label:"🔧 Availability + OEE",c:T.green},
    {id:"energy",label:"⚡ Energy",c:T.amber},
    {id:"caster",label:"🔩 Caster",c:"#8B5CF6"},
    {id:"slab",label:"🧱 Slab",c:T.blue},
    {id:"charge",label:"⚗️ Charge Mix",c:T.pink},
    {id:"kpitable",label:"📊 Full KPI Summary",c:T.cyan},
    {id:"processflow",label:"🔄 Process Flow",c:T.teal},
  ];

  return (
    <div style={{minHeight:"100vh",background:T.bg,fontFamily:"Segoe UI,Tahoma,sans-serif",color:T.text}}>
      {/* TOP BAR */}
      <div style={{background:T.sidebar,borderBottom:`1px solid ${T.border}`,padding:"0 24px"}}>
        <div style={{display:"flex",justifyContent:"space-between",alignItems:"center",paddingTop:12,paddingBottom:8,flexWrap:"wrap",gap:8}}>
          <div>
            <div style={{fontSize:20,fontWeight:900,background:`linear-gradient(90deg,${T.orange},${T.amber})`,WebkitBackgroundClip:"text",WebkitTextFillColor:"transparent"}}>
              ⚙️ SMS PRODUCTION (Raigarh) MIS · FY 2025-26
            </div>
            <div style={{fontSize:10,color:T.muted,letterSpacing:2}}>STEEL MELTING SHOP (Raigarh) · SMS-2: NOF+EAF-II (3 LRF) | SMS-3: EAF-III (2 LRF) | Total 5 LRF · {nowStr()}</div>
          </div>
          <div style={{display:"flex",gap:10,alignItems:"center",flexWrap:"wrap"}}>
            <div style={{background:`${T.green}15`,border:`1px solid ${T.green}40`,borderRadius:8,padding:"5px 14px",fontSize:11,color:T.green,fontWeight:700}}>📂 {fileName}</div>
            <div style={{background:`${T.orange}15`,border:`1px solid ${T.orange}40`,borderRadius:8,padding:"5px 14px",fontSize:11,color:T.orange,fontWeight:700}}>{production.monthly.filter(m=>m.smsc_actual).length} Months · {avail.length} Days Avail · {energy.length} Days Energy</div>
            <div style={{position:"relative"}}>
              <button onClick={()=>setShowAlerts(s=>!s)} style={{background:alerts.length?`${T.red}15`:T.border,border:`1px solid ${alerts.length?T.red+"50":T.border2}`,borderRadius:8,padding:"5px 14px",color:alerts.length?T.red:T.sub,cursor:"pointer",fontSize:11,fontWeight:700,position:"relative"}}>
                🔔 Alerts {alerts.length>0 && <span style={{background:T.red,color:"#fff",borderRadius:10,padding:"1px 6px",fontSize:9,marginLeft:4}}>{alerts.length}</span>}
              </button>
              {showAlerts && (
                <div style={{position:"absolute",top:"110%",right:0,width:380,maxHeight:400,overflowY:"auto",background:T.card,border:`1px solid ${T.border2}`,borderRadius:10,boxShadow:"0 10px 40px rgba(0,0,0,0.5)",zIndex:100,padding:10}}>
                  <div style={{fontSize:12,fontWeight:800,color:T.text,marginBottom:8,display:"flex",justifyContent:"space-between"}}>
                    <span>⚠️ Auto-Detected Alerts ({alerts.length})</span>
                    <span style={{cursor:"pointer",color:T.muted}} onClick={()=>setShowAlerts(false)}>✕</span>
                  </div>
                  {alerts.length===0 && <div style={{fontSize:11,color:T.green,padding:"8px 0"}}>✅ No threshold breaches detected.</div>}
                  {alerts.map((a,i)=>(
                    <div key={i} style={{padding:"6px 8px",borderRadius:6,background:a.sev==="red"?`${T.red}12`:`${T.amber}12`,borderLeft:`3px solid ${a.sev==="red"?T.red:T.amber}`,marginBottom:5,fontSize:10,color:T.text}}>
                      <span style={{color:T.muted,fontWeight:700}}>[{a.area}]</span> {a.msg}
                    </div>
                  ))}
                </div>
              )}
            </div>
            <button onClick={()=>exportToExcel(data,stats,fileName)} className="no-print" style={{background:`${T.green}15`,border:`1px solid ${T.green}40`,borderRadius:8,padding:"5px 14px",color:T.green,cursor:"pointer",fontSize:11,fontWeight:700}}>📥 Export Excel</button>
            <button onClick={()=>window.print()} className="no-print" style={{background:`${T.blue}15`,border:`1px solid ${T.blue}40`,borderRadius:8,padding:"5px 14px",color:T.blue,cursor:"pointer",fontSize:11,fontWeight:700}}>🖨️ Print / PDF</button>
            <button onClick={onReset} className="no-print" style={{background:T.border,border:`1px solid ${T.border2}`,borderRadius:8,padding:"5px 14px",color:T.sub,cursor:"pointer",fontSize:11,fontWeight:700}}>🔄 Upload New File</button>
          </div>
        </div>

        {/* KPI STRIP */}
        <div style={{display:"grid",gridTemplateColumns:"repeat(auto-fit,minmax(140px,1fr))",gap:8,paddingBottom:14}}>
          {[
            {l:"SMS Total (MT)",v:fmtL(stats.smsc_total_actual),c:T.orange},
            {l:"SMS Total Target (MT)",v:fmtL(stats.smsc_total_target),c:T.muted},
            {l:"SMS Total Perf%",v:pct(stats.smsc_total_perf),c:stats.smsc_total_perf>=90?T.green:T.red},
            {l:"SMS-2 Actual (MT)",v:fmtL(stats.sms2_total_actual),c:T.purple},
            {l:"SMS-3 Actual (MT)",v:fmtL(stats.sms3_total_actual),c:T.cyan},
            {l:"Avg NOF Avail",v:pct(stats.avg_nof_avail),c:stats.avg_nof_avail>=90?T.green:T.amber},
            {l:"SMS-C KwH/T",v:stats.avg_smsc_energy?.toFixed(1)||"–",c:T.amber},
            {l:"Slab Total MT",v:fmt(stats.total_slab_prod),c:T.blue},
          ].map((k,i)=>(
            <div key={i} style={{background:"#060E1A",border:`1px solid ${k.c}25`,borderRadius:8,padding:"8px 12px"}}>
              <div style={{fontSize:8,color:T.muted,textTransform:"uppercase",letterSpacing:1.2}}>{k.l}</div>
              <div style={{fontSize:17,fontWeight:900,color:k.c,fontFamily:"monospace",marginTop:2}}>{k.v}</div>
            </div>
          ))}
        </div>

        {/* TABS */}
        <div style={{display:"flex",overflowX:"auto",alignItems:"center",gap:8}}>
          <div style={{display:"flex",overflowX:"auto",flex:1}}>
            {TABS.map(t=>(
              <button key={t.id} onClick={()=>setTab(t.id)} style={{padding:"10px 16px",background:"none",border:"none",cursor:"pointer",fontSize:12,fontWeight:tab===t.id?700:500,color:tab===t.id?t.c:T.muted,borderBottom:tab===t.id?`2px solid ${t.c}`:"2px solid transparent",transition:"all 0.2s",whiteSpace:"nowrap"}}>{t.label}</button>
            ))}
          </div>
          {(tab==="production"||tab==="availability"||tab==="kpitable"||tab==="slab") && (
            <input
              value={search}
              onChange={e=>setSearch(e.target.value)}
              placeholder="🔍 Filter table rows..."
              className="no-print"
              style={{background:"#060E1A",border:`1px solid ${T.border2}`,borderRadius:8,padding:"6px 12px",color:T.text,fontSize:11,outline:"none",minWidth:180,marginBottom:6}}
            />
          )}
        </div>
      </div>

      <style>{`
        @media print {
          .no-print { display: none !important; }
          body { background: #fff !important; }
        }
        @media (max-width: 900px) {
          .sms-2col { grid-template-columns: 1fr !important; }
          .sms-3col { grid-template-columns: 1fr !important; }
        }
        input::placeholder { color: ${T.muted}; }
      `}</style>

      {/* CONTENT */}
      <div style={{padding:"22px 24px",maxWidth:1900,margin:"0 auto"}}>

        {/* OVERVIEW */}
        {tab==="overview" && (
          <div>
            <SH title="📊 HOD Executive Overview — Plant Structure" sub="SMS-2 (NOF · EAF-2 · LRF-1 · LRF-2 · Combi · Billet)  |  SMS-3 (EAF-3 · LRF-3 · Combi · Slab Caster)" />

            {/* ── SMS-2 | SMS-3 | SMS TOTAL TOP STRIP ── */}
            <div style={{background:"linear-gradient(135deg,#0F1E35,#0A1525)",border:`2px solid ${T.orange}40`,borderRadius:14,padding:"14px 20px",marginBottom:14}}>
              <div style={{fontSize:10,fontWeight:800,color:T.orange,textTransform:"uppercase",letterSpacing:2,marginBottom:12,display:"flex",alignItems:"center",gap:8}}>
                <div style={{width:3,height:16,background:`linear-gradient(${T.orange},${T.amber})`,borderRadius:2}}/>
                🏭 SMS PRODUCTION (Raigarh) — FY 2025-26 SNAPSHOT
              </div>
              <div style={{display:"grid",gridTemplateColumns:"repeat(auto-fit,minmax(110px,1fr))",gap:8}}>
                {[
                  {l:"SMS-C Actual MT",v:fmtL(stats.smsc_total_actual),c:T.orange,bold:true},
                  {l:"SMS-C Target MT",v:fmtL(stats.smsc_total_target),c:T.muted},
                  {l:"SMS-C Perf %",v:pct(stats.smsc_total_perf),c:stats.smsc_total_perf>=100?T.green:stats.smsc_total_perf>=90?T.amber:T.red,bold:true},
                  {l:"SMS-2 Actual MT",v:fmtL(stats.sms2_total_actual),c:T.purple,bold:true},
                  {l:"SMS-2 Perf %",v:pct(stats.sms2_total_perf),c:stats.sms2_total_perf>=100?T.green:stats.sms2_total_perf>=90?T.amber:T.red},
                  {l:"SMS-3 Actual MT",v:fmtL(stats.sms3_total_actual),c:T.cyan,bold:true},
                  {l:"SMS-3 Perf %",v:pct(stats.sms3_total_perf),c:stats.sms3_total_perf>=100?T.green:stats.sms3_total_perf>=90?T.amber:T.red},
                  {l:"Total Heats",v:fmt(stats.smsc_total_heats),c:T.sub},
                  {l:"SMS Total OEE %",v:pct(stats.avg_oee_smsc),c:stats.avg_oee_smsc>=75?T.green:T.amber},
                  {l:"Best Month",v:stats.best_month?.month||"–",c:T.green},
                ].map((k,i)=>(
                  <div key={i} style={{background:"#060E1A",border:`1px solid ${k.c}20`,borderRadius:8,padding:"8px 10px",textAlign:"center"}}>
                    <div style={{fontSize:8,color:T.muted,textTransform:"uppercase",letterSpacing:1,marginBottom:3}}>{k.l}</div>
                    <div style={{fontSize:k.bold?16:14,fontWeight:900,color:k.c,fontFamily:"monospace"}}>{k.v}</div>
                  </div>
                ))}
              </div>
            </div>

            {/* ── SMS-2 & SMS-3 PLANT BLOCKS ── */}
            <div className="sms-2col" style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:14,marginBottom:14}}>

              {/* ════ SMS-2 BLOCK ════ */}
              <div style={{background:"#080F1C",border:`2px solid ${T.purple}50`,borderRadius:14,padding:16}}>
                <div style={{fontSize:11,fontWeight:900,color:T.purple,textTransform:"uppercase",letterSpacing:2,marginBottom:14,display:"flex",alignItems:"center",gap:8}}>
                  <div style={{width:3,height:18,background:`linear-gradient(${T.purple},#8B5CF6)`,borderRadius:2}}/>
                  ⚙️ SMS-2  <span style={{fontSize:9,color:T.muted,fontWeight:500,letterSpacing:1}}>NOF · EAF-2 · LRF-1 · LRF-2 · Combi · Billet</span>
                  <div style={{marginLeft:"auto",background:`${stats.sms2_total_perf>=100?T.green:stats.sms2_total_perf>=90?T.amber:T.red}20`,color:stats.sms2_total_perf>=100?T.green:stats.sms2_total_perf>=90?T.amber:T.red,borderRadius:6,padding:"3px 10px",fontSize:11,fontWeight:800}}>
                    {pct(stats.sms2_total_perf)}
                  </div>
                </div>

                {/* NOF + EAF-2 Furnaces */}
                <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:10,marginBottom:10}}>
                  {/* NOF */}
                  <div style={{background:T.card,border:`1px solid ${T.orange}30`,borderRadius:10,padding:12}}>
                    <div style={{fontSize:10,fontWeight:800,color:T.orange,marginBottom:8,display:"flex",alignItems:"center",gap:5}}>
                      🔥 NOF (Natural Gas Oxygen Furnace)
                    </div>
                    <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:6}}>
                      {[
                        {l:"Availability %",v:pct(stats.avg_nof_avail),c:stats.avg_nof_avail>=90?T.green:T.amber},
                        {l:"OEE %",v:pct(stats.avg_oee_nof),c:stats.avg_oee_nof>=75?T.green:T.amber},
                        {l:"Perf (35T/Hr)",v:avail.length?`${(avail.reduce((s,r)=>s+(nv(r.perf_nof)||0),0)/Math.max(avail.filter(r=>r.perf_nof).length,1)).toFixed(1)}`:"-",c:T.sub},
                        {l:"Energy KwH/T",v:stats.avg_nof_energy?.toFixed(1)||"–",c:T.amber},
                        {l:"Avg Prod/Day",v:avail.length?fmt(avail.reduce((s,r)=>s+(nv(r.prod_nof)||0),0)/Math.max(avail.filter(r=>r.prod_nof).length,1),0):"–",c:T.orange},
                        {l:"HM %",v:pct(stats.avg_nof_hm,1),c:T.pink},
                      ].map((p,j)=>(
                        <div key={j} style={{background:"#060E1A",borderRadius:6,padding:"5px 7px"}}>
                          <div style={{fontSize:8,color:T.muted,textTransform:"uppercase",letterSpacing:0.8}}>{p.l}</div>
                          <div style={{fontSize:13,fontWeight:800,color:p.c,fontFamily:"monospace"}}>{p.v}</div>
                        </div>
                      ))}
                    </div>
                  </div>

                  {/* EAF-2 */}
                  <div style={{background:T.card,border:`1px solid ${T.purple}30`,borderRadius:10,padding:12}}>
                    <div style={{fontSize:10,fontWeight:800,color:T.purple,marginBottom:8}}>
                      ⚡ EAF-2 (Electric Arc Furnace)
                    </div>
                    <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:6}}>
                      {[
                        {l:"Availability %",v:pct(stats.avg_eaf2_avail),c:stats.avg_eaf2_avail>=90?T.green:T.amber},
                        {l:"OEE %",v:pct(stats.avg_oee_eaf2),c:stats.avg_oee_eaf2>=75?T.green:T.amber},
                        {l:"Perf (35T/Hr)",v:avail.length?`${(avail.reduce((s,r)=>s+(nv(r.perf_eaf2)||0),0)/Math.max(avail.filter(r=>r.perf_eaf2).length,1)).toFixed(1)}`:"-",c:T.sub},
                        {l:"Energy KwH/T",v:stats.avg_eaf2_energy?.toFixed(1)||"–",c:T.amber},
                        {l:"Avg Prod/Day",v:avail.length?fmt(avail.reduce((s,r)=>s+(nv(r.prod_eaf2)||0),0)/Math.max(avail.filter(r=>r.prod_eaf2).length,1),0):"–",c:T.purple},
                        {l:"HM %",v:pct(stats.avg_eaf2_hm,1),c:T.pink},
                      ].map((p,j)=>(
                        <div key={j} style={{background:"#060E1A",borderRadius:6,padding:"5px 7px"}}>
                          <div style={{fontSize:8,color:T.muted,textTransform:"uppercase",letterSpacing:0.8}}>{p.l}</div>
                          <div style={{fontSize:13,fontWeight:800,color:p.c,fontFamily:"monospace"}}>{p.v}</div>
                        </div>
                      ))}
                    </div>
                  </div>
                </div>

                {/* LRF-1 & LRF-2 */}
                <div style={{background:T.card,border:`1px solid ${T.teal}30`,borderRadius:10,padding:10,marginBottom:10}}>
                  <div style={{fontSize:10,fontWeight:800,color:T.teal,marginBottom:8}}>🌡️ LRF-1 &amp; LRF-2 (Ladle Refining Furnace)</div>
                  <div style={{display:"grid",gridTemplateColumns:"repeat(4,1fr)",gap:6}}>
                    {[
                      {l:"NOF-LRF KwH/T",v:energy.length?`${(energy.filter(r=>r.nof_lrf!=null).reduce((s,r)=>s+(nv(r.nof_lrf)||0),0)/Math.max(energy.filter(r=>r.nof_lrf!=null).length,1)).toFixed(1)}`:"–",c:T.orange},
                      {l:"EAF2-LRF KwH/T",v:energy.length?`${(energy.filter(r=>r.eaf2_lrf!=null).reduce((s,r)=>s+(nv(r.eaf2_lrf)||0),0)/Math.max(energy.filter(r=>r.eaf2_lrf!=null).length,1)).toFixed(1)}`:"–",c:T.purple},
                      {l:"SMS-2 LRF Avg",v:energy.length?`${((energy.filter(r=>r.nof_lrf).reduce((s,r)=>s+(nv(r.nof_lrf)||0),0)/Math.max(energy.filter(r=>r.nof_lrf).length,1)+energy.filter(r=>r.eaf2_lrf).reduce((s,r)=>s+(nv(r.eaf2_lrf)||0),0)/Math.max(energy.filter(r=>r.eaf2_lrf).length,1))/2).toFixed(1)}`:"–",c:T.teal},
                      {l:"Electrode Kg/T",v:stats.avg_elec_eaf?.toFixed(2)||"–",c:T.amber},
                    ].map((p,j)=>(
                      <div key={j} style={{background:"#060E1A",borderRadius:6,padding:"6px 8px",textAlign:"center"}}>
                        <div style={{fontSize:8,color:T.muted,textTransform:"uppercase",letterSpacing:0.8}}>{p.l}</div>
                        <div style={{fontSize:14,fontWeight:800,color:p.c,fontFamily:"monospace"}}>{p.v}</div>
                      </div>
                    ))}
                  </div>
                </div>

                {/* Combi + Billet Caster */}
                <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:10}}>
                  {/* Combi Caster */}
                  <div style={{background:T.card,border:`1px solid ${"#8B5CF6"}30`,borderRadius:10,padding:10}}>
                    <div style={{fontSize:10,fontWeight:800,color:"#8B5CF6",marginBottom:8}}>🔩 Combi Caster (SMS-2)</div>
                    <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:5}}>
                      {[
                        {l:"BLM Avg MT/Day",v:caster.length?fmt(caster.filter(r=>r.cc_blm!=null).reduce((s,r)=>s+(nv(r.cc_blm)||0),0)/Math.max(caster.filter(r=>r.cc_blm!=null).length,1),0):"–",c:T.sub},
                        {l:"BEAM Avg MT/Day",v:caster.length?fmt(caster.filter(r=>r.cc_beam!=null).reduce((s,r)=>s+(nv(r.cc_beam)||0),0)/Math.max(caster.filter(r=>r.cc_beam!=null).length,1),0):"–",c:T.sub},
                        {l:"RND Avg MT/Day",v:caster.length?fmt(caster.filter(r=>r.cc_rnd!=null).reduce((s,r)=>s+(nv(r.cc_rnd)||0),0)/Math.max(caster.filter(r=>r.cc_rnd!=null).length,1),0):"–",c:T.sub},
                        {l:"SLB Avg MT/Day",v:caster.length?fmt(caster.filter(r=>r.cc_slb!=null).reduce((s,r)=>s+(nv(r.cc_slb)||0),0)/Math.max(caster.filter(r=>r.cc_slb!=null).length,1),0):"–",c:T.sub},
                      ].map((p,j)=>(
                        <div key={j} style={{background:"#060E1A",borderRadius:5,padding:"5px 7px"}}>
                          <div style={{fontSize:8,color:T.muted,textTransform:"uppercase",letterSpacing:0.5}}>{p.l}</div>
                          <div style={{fontSize:12,fontWeight:800,color:p.c,fontFamily:"monospace"}}>{p.v}</div>
                        </div>
                      ))}
                    </div>
                  </div>
                  {/* Billet Caster */}
                  <div style={{background:T.card,border:`1px solid ${"#7C3AED"}30`,borderRadius:10,padding:10}}>
                    <div style={{fontSize:10,fontWeight:800,color:"#7C3AED",marginBottom:8}}>🔩 Billet Caster (SMS-2)</div>
                    <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:5}}>
                      {[
                        {l:"RND Avg MT/Day",v:caster.length?fmt(caster.filter(r=>r.bc_rnd!=null).reduce((s,r)=>s+(nv(r.bc_rnd)||0),0)/Math.max(caster.filter(r=>r.bc_rnd!=null).length,1),0):"–",c:T.sub},
                        {l:"BLM Avg MT/Day",v:caster.length?fmt(caster.filter(r=>r.bc_blm!=null).reduce((s,r)=>s+(nv(r.bc_blm)||0),0)/Math.max(caster.filter(r=>r.bc_blm!=null).length,1),0):"–",c:T.sub},
                        {l:"BLT Avg MT/Day",v:caster.length?fmt(caster.filter(r=>r.bc_blt!=null).reduce((s,r)=>s+(nv(r.bc_blt)||0),0)/Math.max(caster.filter(r=>r.bc_blt!=null).length,1),0):"–",c:T.sub},
                        {l:"SMS-2 Yield %",v:pct(stats.avg_yield_eaf2),c:stats.avg_yield_eaf2>=85?T.green:T.amber},
                      ].map((p,j)=>(
                        <div key={j} style={{background:"#060E1A",borderRadius:5,padding:"5px 7px"}}>
                          <div style={{fontSize:8,color:T.muted,textTransform:"uppercase",letterSpacing:0.5}}>{p.l}</div>
                          <div style={{fontSize:12,fontWeight:800,color:p.c,fontFamily:"monospace"}}>{p.v}</div>
                        </div>
                      ))}
                    </div>
                  </div>
                </div>
              </div>

              {/* ════ SMS-3 BLOCK ════ */}
              <div style={{background:"#080F1C",border:`2px solid ${T.cyan}50`,borderRadius:14,padding:16}}>
                <div style={{fontSize:11,fontWeight:900,color:T.cyan,textTransform:"uppercase",letterSpacing:2,marginBottom:14,display:"flex",alignItems:"center",gap:8}}>
                  <div style={{width:3,height:18,background:`linear-gradient(${T.cyan},#0891B2)`,borderRadius:2}}/>
                  ⚙️ SMS-3  <span style={{fontSize:9,color:T.muted,fontWeight:500,letterSpacing:1}}>EAF-3 · LRF-3 · Combi Caster · Slab Caster</span>
                  <div style={{marginLeft:"auto",background:`${stats.sms3_total_perf>=100?T.green:stats.sms3_total_perf>=90?T.amber:T.red}20`,color:stats.sms3_total_perf>=100?T.green:stats.sms3_total_perf>=90?T.amber:T.red,borderRadius:6,padding:"3px 10px",fontSize:11,fontWeight:800}}>
                    {pct(stats.sms3_total_perf)}
                  </div>
                </div>

                {/* EAF-3 */}
                <div style={{background:T.card,border:`1px solid ${T.cyan}30`,borderRadius:10,padding:12,marginBottom:10}}>
                  <div style={{fontSize:10,fontWeight:800,color:T.cyan,marginBottom:8}}>⚡ EAF-3 (Electric Arc Furnace)</div>
                  <div style={{display:"grid",gridTemplateColumns:"repeat(3,1fr)",gap:6}}>
                    {[
                      {l:"Availability %",v:pct(stats.avg_eaf3_avail),c:stats.avg_eaf3_avail>=90?T.green:T.amber},
                      {l:"OEE %",v:pct(stats.avg_oee_eaf3),c:stats.avg_oee_eaf3>=75?T.green:T.amber},
                      {l:"Perf (36T/Hr)",v:avail.length?`${(avail.reduce((s,r)=>s+(nv(r.perf_eaf3)||0),0)/Math.max(avail.filter(r=>r.perf_eaf3).length,1)).toFixed(1)}`:"-",c:T.sub},
                      {l:"Energy KwH/T",v:stats.avg_eaf3_energy?.toFixed(1)||"–",c:T.amber},
                      {l:"Avg Prod/Day",v:avail.length?fmt(avail.reduce((s,r)=>s+(nv(r.prod_eaf3)||0),0)/Math.max(avail.filter(r=>r.prod_eaf3).length,1),0):"–",c:T.cyan},
                      {l:"HM %",v:pct(stats.avg_eaf3_hm,1),c:T.pink},
                      {l:"Yield %",v:pct(stats.avg_yield_eaf3),c:stats.avg_yield_eaf3>=85?T.green:T.amber},
                      {l:"NOF Yield %",v:pct(stats.avg_yield_nof),c:stats.avg_yield_nof>=85?T.green:T.amber},
                      {l:"SMS Total Yield %",v:pct(stats.avg_yield_smsc),c:stats.avg_yield_smsc>=85?T.green:T.amber},
                    ].map((p,j)=>(
                      <div key={j} style={{background:"#060E1A",borderRadius:6,padding:"6px 8px"}}>
                        <div style={{fontSize:8,color:T.muted,textTransform:"uppercase",letterSpacing:0.8}}>{p.l}</div>
                        <div style={{fontSize:13,fontWeight:800,color:p.c,fontFamily:"monospace"}}>{p.v}</div>
                      </div>
                    ))}
                  </div>
                </div>

                {/* LRF-3 */}
                <div style={{background:T.card,border:`1px solid ${"#14B8A6"}30`,borderRadius:10,padding:10,marginBottom:10}}>
                  <div style={{fontSize:10,fontWeight:800,color:"#14B8A6",marginBottom:8}}>🌡️ LRF-3 (Ladle Refining Furnace)</div>
                  <div style={{display:"grid",gridTemplateColumns:"repeat(3,1fr)",gap:6}}>
                    {[
                      {l:"EAF3-LRF KwH/T",v:energy.length?`${(energy.filter(r=>r.eaf3_lrf!=null).reduce((s,r)=>s+(nv(r.eaf3_lrf)||0),0)/Math.max(energy.filter(r=>r.eaf3_lrf!=null).length,1)).toFixed(1)}`:"–",c:"#14B8A6"},
                      {l:"EAF3-LRF EAF",v:energy.length?`${(energy.filter(r=>r.eaf3_eaf!=null).reduce((s,r)=>s+(nv(r.eaf3_eaf)||0),0)/Math.max(energy.filter(r=>r.eaf3_eaf!=null).length,1)).toFixed(1)}`:"–",c:T.cyan},
                      {l:"EAF3-AUX KwH/T",v:energy.length?`${(energy.filter(r=>r.eaf3_aux!=null).reduce((s,r)=>s+(nv(r.eaf3_aux)||0),0)/Math.max(energy.filter(r=>r.eaf3_aux!=null).length,1)).toFixed(1)}`:"–",c:T.sub},
                    ].map((p,j)=>(
                      <div key={j} style={{background:"#060E1A",borderRadius:6,padding:"6px 8px",textAlign:"center"}}>
                        <div style={{fontSize:8,color:T.muted,textTransform:"uppercase",letterSpacing:0.8}}>{p.l}</div>
                        <div style={{fontSize:14,fontWeight:800,color:p.c,fontFamily:"monospace"}}>{p.v}</div>
                      </div>
                    ))}
                  </div>
                </div>

                {/* SMS-3 Combi Caster + Slab Caster side by side */}
                <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:10}}>
                  {/* SMS-3 Combi Caster */}
                  <div style={{background:T.card,border:`1px solid ${"#0891B2"}30`,borderRadius:10,padding:10}}>
                    <div style={{fontSize:10,fontWeight:800,color:"#0891B2",marginBottom:8}}>🔩 Combi Caster (SMS-3)</div>
                    <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:5}}>
                      {[
                        {l:"BLM Avg MT/Day",v:caster.length?fmt(caster.filter(r=>nv(r.sms3_cc_blm)>0).reduce((s,r)=>s+(nv(r.sms3_cc_blm)||0),0)/Math.max(caster.filter(r=>nv(r.sms3_cc_blm)>0).length,1),0):"–",c:T.sub},
                        {l:"BEAM Avg MT/Day",v:caster.length?fmt(caster.filter(r=>nv(r.sms3_cc_beam)>0).reduce((s,r)=>s+(nv(r.sms3_cc_beam)||0),0)/Math.max(caster.filter(r=>nv(r.sms3_cc_beam)>0).length,1),0):"–",c:T.sub},
                        {l:"RND Avg MT/Day",v:caster.length?fmt(caster.filter(r=>nv(r.sms3_cc_rnd)>0).reduce((s,r)=>s+(nv(r.sms3_cc_rnd)||0),0)/Math.max(caster.filter(r=>nv(r.sms3_cc_rnd)>0).length,1),0):"–",c:T.sub},
                        {l:"EAF-3 Yield %",v:pct(stats.avg_yield_eaf3),c:stats.avg_yield_eaf3>=85?T.green:T.amber},
                      ].map((p,j)=>(
                        <div key={j} style={{background:"#060E1A",borderRadius:5,padding:"5px 7px"}}>
                          <div style={{fontSize:8,color:T.muted,textTransform:"uppercase",letterSpacing:0.5}}>{p.l}</div>
                          <div style={{fontSize:12,fontWeight:800,color:p.c,fontFamily:"monospace"}}>{p.v}</div>
                        </div>
                      ))}
                    </div>
                  </div>
                  {/* SMS-3 Total Summary */}
                  <div style={{background:T.card,border:`1px solid ${T.blue}30`,borderRadius:10,padding:10}}>
                    <div style={{fontSize:10,fontWeight:800,color:T.blue,marginBottom:8}}>📦 SMS-3 Total Summary</div>
                    <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:5}}>
                      {[
                        {l:"SMS-3 Actual MT",v:fmtL(stats.sms3_total_actual),c:T.cyan},
                        {l:"SMS-3 Perf %",v:pct(stats.sms3_total_perf),c:stats.sms3_total_perf>=100?T.green:stats.sms3_total_perf>=90?T.amber:T.red},
                        {l:"Total EAF-3 Heats",v:fmt(stats.total_eaf3_heats),c:T.sub},
                        {l:"EAF-3 Avail %",v:pct(stats.avg_eaf3_avail),c:stats.avg_eaf3_avail>=90?T.green:T.amber},
                        {l:"EAF-3 OEE %",v:pct(stats.avg_oee_eaf3),c:stats.avg_oee_eaf3>=75?T.green:T.amber},
                        {l:"Avg Prod/Day MT",v:stats.avg_prod_sms3?.toFixed(0)||"–",c:T.orange},
                      ].map((p,j)=>(
                        <div key={j} style={{background:"#060E1A",borderRadius:5,padding:"5px 7px"}}>
                          <div style={{fontSize:8,color:T.muted,textTransform:"uppercase",letterSpacing:0.5}}>{p.l}</div>
                          <div style={{fontSize:12,fontWeight:800,color:p.c,fontFamily:"monospace"}}>{p.v}</div>
                        </div>
                      ))}
                    </div>
                  </div>
                </div>
              </div>
            </div>

            {/* ── AUTO INSIGHTS ── */}
            {(()=>{
              const insights=[];
              if(stats.smsc_total_perf!=null){
                insights.push(stats.smsc_total_perf>=100
                  ? `✅ SMS Total Performance at ${pct(stats.smsc_total_perf)} — running AHEAD of annual target.`
                  : stats.smsc_total_perf>=90
                    ? `🟡 SMS Total Performance at ${pct(stats.smsc_total_perf)} — within acceptable range but below 100% target.`
                    : `🔴 SMS Total Performance at ${pct(stats.smsc_total_perf)} — BELOW 90% threshold, needs HOD attention.`);
              }
              const availArr=[["NOF",stats.avg_nof_avail],["EAF-2",stats.avg_eaf2_avail],["EAF-3",stats.avg_eaf3_avail]].filter(([,v])=>v!=null);
              if(availArr.length){
                const worst=availArr.reduce((a,b)=>b[1]<a[1]?b:a);
                if(worst[1]<90) insights.push(`⚠️ ${worst[0]} has the lowest availability at ${pct(worst[1])} (target ≥90%) — check delay logs for root cause.`);
              }
              if(stats.best_month) insights.push(`🏆 Best performing month so far: ${stats.best_month.month} at ${pct(stats.best_month.smsc_perf)} performance.`);
              if(stats.avg_smsc_energy!=null) insights.push(`⚡ SMS Total average energy consumption: ${stats.avg_smsc_energy.toFixed(1)} KwH/T (benchmark < 430 KwH/T).`);
              if(stats.avg_ftd!=null && stats.avg_ftd<90) insights.push(`🔍 FTD Quality average ${pct(stats.avg_ftd)} is below the 90% target — review inspection rejection trends.`);
              if(stats.avg_yield_smsc!=null) insights.push(`📦 SMS Total metallurgical yield: ${pct(stats.avg_yield_smsc)} (benchmark ≥85%).`);
              if(!insights.length) return null;
              return (
                <div style={{background:T.card,border:`1px solid ${T.border}`,borderRadius:12,padding:"14px 18px",marginBottom:14}}>
                  <div style={{fontSize:12,fontWeight:800,color:T.text,marginBottom:8}}>💡 Auto-Generated Insights</div>
                  <div style={{display:"grid",gridTemplateColumns:"repeat(auto-fit,minmax(280px,1fr))",gap:8}}>
                    {insights.map((ins,i)=>(
                      <div key={i} style={{background:"#060E1A",borderRadius:8,padding:"8px 12px",fontSize:11,color:T.sub,lineHeight:1.5}}>{ins}</div>
                    ))}
                  </div>
                </div>
              );
            })()}

            {/* ── GAUGES ROW ── */}
            <div style={{background:T.card,border:`1px solid ${T.border}`,borderRadius:12,padding:"16px 20px",marginBottom:14}}>
              <SH title="🎯 All Equipment — Availability & OEE Gauges" sub="Green ≥90% | Amber 75–90% | Red <75%  ·  Dashed ring = Target" color={T.green} />
              <div style={{display:"flex",alignItems:"flex-start",justifyContent:"space-around",gap:10}}>

                {/* SMS-2 Gauges */}
                <div>
                  <div style={{textAlign:"center",fontSize:9,fontWeight:800,color:T.purple,letterSpacing:1.5,textTransform:"uppercase",marginBottom:8,padding:"3px 12px",background:`${T.purple}15`,borderRadius:20,display:"inline-block"}}>
                    ⚙️ SMS-2 — NOF · EAF-2 · LRF-1 · LRF-2 · Combi · Billet
                  </div>
                  <div style={{display:"flex",gap:8,justifyContent:"center",flexWrap:"wrap"}}>
                    <Gauge value={stats.avg_nof_avail} max={100} label="NOF Avail%" target={90} size={100} />
                    <Gauge value={stats.avg_eaf2_avail} max={100} label="EAF-2 Avail%" target={90} size={100} />
                    <Gauge value={stats.avg_oee_nof} max={100} label="NOF OEE%" target={75} size={100} />
                    <Gauge value={stats.avg_oee_eaf2} max={100} label="EAF-2 OEE%" target={75} size={100} />
                  </div>
                </div>

                <div style={{width:1,background:T.border,alignSelf:"stretch",margin:"0 4px"}}/>

                {/* SMS-3 Gauges */}
                <div>
                  <div style={{textAlign:"center",fontSize:9,fontWeight:800,color:T.cyan,letterSpacing:1.5,textTransform:"uppercase",marginBottom:8,padding:"3px 12px",background:`${T.cyan}15`,borderRadius:20,display:"inline-block"}}>
                    ⚙️ SMS-3 — EAF-3 · LRF-3 · Combi · Slab Caster
                  </div>
                  <div style={{display:"flex",gap:8,justifyContent:"center",flexWrap:"wrap"}}>
                    <Gauge value={stats.avg_eaf3_avail} max={100} label="EAF-3 Avail%" target={90} size={100} />
                    <Gauge value={stats.avg_oee_eaf3} max={100} label="EAF-3 OEE%" target={75} size={100} />
                    <Gauge value={stats.avg_slab_avail} max={100} label="Slab Avail%" target={85} size={100} />
                    <Gauge value={stats.avg_slab_oee!=null?stats.avg_slab_oee*100:null} max={100} label="Slab OEE%" target={75} size={100} />
                  </div>
                </div>

                <div style={{width:1,background:T.border,alignSelf:"stretch",margin:"0 4px"}}/>

                {/* SMS Total */}
                <div>
                  <div style={{textAlign:"center",fontSize:9,fontWeight:800,color:T.orange,letterSpacing:1.5,textTransform:"uppercase",marginBottom:8,padding:"3px 12px",background:`${T.orange}15`,borderRadius:20,display:"inline-block"}}>
                    🏭 SMS Total
                  </div>
                  <div style={{display:"flex",gap:8,justifyContent:"center",flexWrap:"wrap"}}>
                    <Gauge value={stats.avg_oee_smsc} max={100} label="SMS-TOT OEE%" target={75} size={100} />
                    <Gauge value={stats.avg_ftd} max={100} label="FTD Quality%" target={88} size={100} />
                  </div>
                </div>

              </div>
            </div>

            {/* ── BOTTOM CHARTS ── */}
            <div className="sms-2col" style={{display:"grid",gridTemplateColumns:"2fr 1fr",gap:14}}>
              <div style={{background:T.card,border:`1px solid ${T.border}`,borderRadius:12,padding:16}}>
                <SH title="Monthly Production (MT) vs Target" sub="SMS-2 (NOF+EAF2) + SMS-3 (EAF3) Stacked | Target Line" />
                <ResponsiveContainer width="100%" height={200}>
                  <ComposedChart data={prodChart} margin={{top:5,right:10,bottom:5,left:10}}>
                    <CartesianGrid strokeDasharray="3 3" stroke={T.border} />
                    <XAxis dataKey="month" tick={{fill:T.muted,fontSize:10}} />
                    <YAxis tick={{fill:T.muted,fontSize:9}} tickFormatter={v=>`${(v/1000).toFixed(0)}K`} />
                    <Tooltip content={<Tip />} />
                    <Legend wrapperStyle={{fontSize:10}} />
                    <Bar dataKey="SMS2" fill={T.purple} name="SMS-2 MT" stackId="p" />
                    <Bar dataKey="SMS3" fill={T.cyan} radius={[3,3,0,0]} name="SMS-3 MT" stackId="p" />
                    <Line type="monotone" dataKey="Target" stroke={T.amber} strokeWidth={2} strokeDasharray="5 3" dot={false} name="Target MT" />
                  </ComposedChart>
                </ResponsiveContainer>
              </div>
              <div style={{background:T.card,border:`1px solid ${T.border}`,borderRadius:12,padding:16}}>
                <SH title="Performance % Trend" sub="All sections | 100% = Target" />
                <ResponsiveContainer width="100%" height={200}>
                  <LineChart data={perfChart} margin={{top:5,right:5,bottom:5,left:0}}>
                    <CartesianGrid strokeDasharray="3 3" stroke={T.border} />
                    <XAxis dataKey="month" tick={{fill:T.muted,fontSize:9}} />
                    <YAxis domain={[60,175]} tick={{fill:T.muted,fontSize:9}} tickFormatter={v=>`${v}%`} />
                    <Tooltip content={<Tip />} formatter={v=>`${v?.toFixed(1)}%`} />
                    <Legend wrapperStyle={{fontSize:10}} />
                    <ReferenceLine y={100} stroke={T.green} strokeDasharray="4 2" />
                    <Line type="monotone" dataKey="SMS2" stroke={T.purple} strokeWidth={2} dot={{r:3}} name="SMS-2%" />
                    <Line type="monotone" dataKey="SMS3" stroke={T.cyan} strokeWidth={2} dot={{r:3}} name="SMS-3%" />
                    <Line type="monotone" dataKey="SMSC" stroke={T.orange} strokeWidth={2.5} dot={{r:4}} name="SMS-C%" />
                  </LineChart>
                </ResponsiveContainer>
              </div>
            </div>
          </div>
        )}

        {/* PRODUCTION */}
        {tab==="production" && (
          <div>
            <SH title="📋 Production Analysis" sub="SMS-2: NOF (New Oxygen Furnace) + EAF-II | 3 LRFs | Combi+Billet+Slab Caster   ||   SMS-3: EAF-III | 2 LRFs | Combi+Billet Caster   ||   Total 5 LRFs" />
            <div style={{display:"grid",gridTemplateColumns:"repeat(auto-fit,minmax(220px,1fr))",gap:12,marginBottom:18}}>
              <KPIBlock label="SMS Total YTD" value={fmtL(stats.smsc_total_actual)} color={T.orange} sub={`SMS-2: ${fmtL(stats.sms2_total_actual)} | SMS-3: ${fmtL(stats.sms3_total_actual)}`} icon="🏭" />
              <KPIBlock label="YTD Target" value={fmtL(stats.smsc_total_target)} color={T.muted} icon="🎯" />
              <KPIBlock label="YTD Performance %" value={pct(stats.smsc_total_perf)} color={stats.smsc_total_perf>=100?T.green:stats.smsc_total_perf>=90?T.amber:T.red} grade={gradeOf(stats.smsc_total_perf)} />
              <KPIBlock label="Best Month" value={stats.best_month?.month||"–"} color={T.green} sub={`Perf: ${pct(stats.best_month?.smsc_perf)}`} icon="🏆" />
            </div>
            <div className="sms-2col" style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:14,marginBottom:14}}>
              <div style={{background:T.card,border:`1px solid ${T.border}`,borderRadius:12,padding:18}}>
                <SH title="SMS-2 | SMS-3 | SMS Total Performance %" sub="Monthly — 100% benchmark" />
                <ResponsiveContainer width="100%" height={260}>
                  <LineChart data={perfChart} margin={{top:5,right:20,bottom:5,left:0}}>
                    <CartesianGrid strokeDasharray="3 3" stroke={T.border} />
                    <XAxis dataKey="month" tick={{fill:T.muted,fontSize:10}} />
                    <YAxis domain={[60,175]} tick={{fill:T.muted,fontSize:9}} tickFormatter={v=>`${v}%`} />
                    <Tooltip content={<Tip />} formatter={v=>`${v?.toFixed(2)}%`} />
                    <Legend wrapperStyle={{fontSize:11}} />
                    <ReferenceLine y={100} stroke={T.green} strokeDasharray="4 2" />
                    <Line type="monotone" dataKey="SMS2" stroke={T.purple} strokeWidth={2.5} dot={{r:4}} name="SMS-2%" />
                    <Line type="monotone" dataKey="SMS3" stroke={T.cyan} strokeWidth={2.5} dot={{r:4}} name="SMS-3%" />
                    <Line type="monotone" dataKey="SMSC" stroke={T.orange} strokeWidth={3} dot={{r:5}} name="SMS-C%" />
                  </LineChart>
                </ResponsiveContainer>
              </div>
              <div style={{background:T.card,border:`1px solid ${T.border}`,borderRadius:12,padding:18}}>
                <SH title="Monthly Actual vs Target" sub="Stacked MT | Target Line" />
                <ResponsiveContainer width="100%" height={260}>
                  <ComposedChart data={prodChart} margin={{top:5,right:10,bottom:5,left:10}}>
                    <CartesianGrid strokeDasharray="3 3" stroke={T.border} />
                    <XAxis dataKey="month" tick={{fill:T.muted,fontSize:10}} />
                    <YAxis tick={{fill:T.muted,fontSize:9}} tickFormatter={v=>`${(v/1000).toFixed(0)}K`} />
                    <Tooltip content={<Tip />} />
                    <Legend wrapperStyle={{fontSize:11}} />
                    <Bar dataKey="SMS2" fill={T.purple} name="SMS-2 MT" stackId="p" />
                    <Bar dataKey="SMS3" fill={T.cyan} radius={[3,3,0,0]} name="SMS-3 MT" stackId="p" />
                    <Line type="monotone" dataKey="Target" stroke={T.amber} strokeWidth={2} strokeDasharray="6 3" dot={false} name="Target MT" />
                  </ComposedChart>
                </ResponsiveContainer>
              </div>
            </div>

            <div style={{background:T.card,border:`1px solid ${T.border}`,borderRadius:12,padding:18,overflowX:"auto"}}>
              <SH title="Complete Monthly Production Table" sub="All parameters from Prod-Yr25 sheet" />
              <table style={{width:"100%",borderCollapse:"collapse",fontSize:11}}>
                <thead><tr style={{background:"#060E1A"}}>
                  {["Month","SMS-2 Target","SMS-2 Actual","SMS-2 Heats","Heat Size","SMS-2 Perf%","SMS-3 Target","SMS-3 Actual","SMS-3 Heats","SMS-3 Perf%","SMS Total Target","SMS Total Actual","SMS Total Heats","SMS Total Perf%","RAG"].map((h,i)=>(
                    <th key={i} style={{padding:"9px 8px",color:T.amber,borderBottom:`2px solid ${T.orange}`,textAlign:"center",fontWeight:700,fontSize:9,whiteSpace:"nowrap"}}>{h}</th>
                  ))}
                </tr></thead>
                <tbody>
                  {production.monthly.filter(row=>!search||row.month?.toLowerCase().includes(search.toLowerCase())).map((row,i)=>{
                    const pc=nv(row.smsc_perf),col=pc>=100?T.green:pc>=90?T.amber:pc!=null?T.red:T.muted;
                    return (
                      <tr key={i} style={{background:i%2===0?T.card:T.card2,borderBottom:`1px solid ${T.border}`}}>
                        <td style={{padding:"7px 8px",color:T.amber,fontWeight:700}}>{row.month}</td>
                        <td style={{padding:"7px 8px",textAlign:"right",color:T.muted,fontFamily:"monospace",fontSize:10}}>{fmt(row.sms2_target)}</td>
                        <td style={{padding:"7px 8px",textAlign:"right",color:T.purple,fontFamily:"monospace",fontWeight:700}}>{fmt(row.sms2_actual)}</td>
                        <td style={{padding:"7px 8px",textAlign:"center",color:T.sub,fontFamily:"monospace"}}>{fmt(row.sms2_heats)}</td>
                        <td style={{padding:"7px 8px",textAlign:"center",color:T.sub,fontFamily:"monospace"}}>{row.sms2_heatsize?.toFixed(2)||"–"}</td>
                        <td style={{padding:"7px 8px",textAlign:"center"}}><span style={{background:`${nv(row.sms2_perf)>=100?T.green:nv(row.sms2_perf)>=90?T.amber:T.red}18`,color:nv(row.sms2_perf)>=100?T.green:nv(row.sms2_perf)>=90?T.amber:T.red,padding:"2px 7px",borderRadius:4,fontWeight:700}}>{pct(row.sms2_perf)}</span></td>
                        <td style={{padding:"7px 8px",textAlign:"right",color:T.muted,fontFamily:"monospace",fontSize:10}}>{fmt(row.sms3_target)}</td>
                        <td style={{padding:"7px 8px",textAlign:"right",color:T.cyan,fontFamily:"monospace",fontWeight:700}}>{fmt(row.sms3_actual)}</td>
                        <td style={{padding:"7px 8px",textAlign:"center",color:T.sub,fontFamily:"monospace"}}>{fmt(row.sms3_heats)}</td>
                        <td style={{padding:"7px 8px",textAlign:"center"}}><span style={{background:`${nv(row.sms3_perf)>=100?T.green:nv(row.sms3_perf)>=90?T.amber:T.red}18`,color:nv(row.sms3_perf)>=100?T.green:nv(row.sms3_perf)>=90?T.amber:T.red,padding:"2px 7px",borderRadius:4,fontWeight:700}}>{pct(row.sms3_perf)}</span></td>
                        <td style={{padding:"7px 8px",textAlign:"right",color:T.muted,fontFamily:"monospace",fontSize:10}}>{fmt(row.smsc_target)}</td>
                        <td style={{padding:"7px 8px",textAlign:"right",color:T.orange,fontFamily:"monospace",fontWeight:700}}>{fmt(row.smsc_actual)}</td>
                        <td style={{padding:"7px 8px",textAlign:"center",color:T.sub,fontFamily:"monospace"}}>{fmt(row.smsc_heats)}</td>
                        <td style={{padding:"7px 8px",textAlign:"center"}}><span style={{background:`${col}18`,color:col,padding:"2px 7px",borderRadius:4,fontWeight:700}}>{pct(pc)}</span></td>
                        <td style={{padding:"7px 8px",textAlign:"center"}}><RAG value={pc} targets={[100,90]} /></td>
                      </tr>
                    );
                  })}
                  {production.totals && (()=>{
                    const pc=nv(production.totals.smsc_perf),col=pc>=100?T.green:pc>=90?T.amber:T.red;
                    return (
                      <tr style={{background:"#060E1A",borderTop:`2px solid ${T.orange}`}}>
                        <td style={{padding:"9px 8px",color:T.amber,fontWeight:900}}>TOTAL</td>
                        <td style={{padding:"9px 8px",textAlign:"right",color:T.muted,fontFamily:"monospace",fontWeight:700}}>{fmt(production.totals.sms2_target)}</td>
                        <td style={{padding:"9px 8px",textAlign:"right",color:T.purple,fontFamily:"monospace",fontWeight:800}}>{fmt(production.totals.sms2_actual)}</td>
                        <td style={{padding:"9px 8px",textAlign:"center",color:T.sub,fontFamily:"monospace"}}>{fmt(production.totals.sms2_heats)}</td>
                        <td/>
                        <td style={{padding:"9px 8px",textAlign:"center"}}><span style={{background:`${T.amber}18`,color:T.amber,padding:"2px 7px",borderRadius:4,fontWeight:800}}>{pct(production.totals.sms2_perf)}</span></td>
                        <td/><td style={{padding:"9px 8px",textAlign:"right",color:T.cyan,fontFamily:"monospace",fontWeight:800}}>{fmt(production.totals.sms3_actual)}</td>
                        <td style={{padding:"9px 8px",textAlign:"center",color:T.sub,fontFamily:"monospace"}}>{fmt(production.totals.sms3_heats)}</td>
                        <td style={{padding:"9px 8px",textAlign:"center"}}><span style={{background:`${T.amber}18`,color:T.amber,padding:"2px 7px",borderRadius:4,fontWeight:800}}>{pct(production.totals.sms3_perf)}</span></td>
                        <td style={{padding:"9px 8px",textAlign:"right",color:T.muted,fontFamily:"monospace",fontWeight:700}}>{fmt(production.totals.smsc_target)}</td>
                        <td style={{padding:"9px 8px",textAlign:"right",color:T.orange,fontFamily:"monospace",fontWeight:800}}>{fmt(production.totals.smsc_actual)}</td>
                        <td style={{padding:"9px 8px",textAlign:"center",color:T.sub,fontFamily:"monospace"}}>{fmt(production.totals.smsc_heats)}</td>
                        <td style={{padding:"9px 8px",textAlign:"center"}}><span style={{background:`${col}18`,color:col,padding:"3px 10px",borderRadius:4,fontWeight:800}}>{pct(pc)}</span></td>
                        <td style={{padding:"9px 8px",textAlign:"center"}}><RAG value={pc} targets={[100,90]} /></td>
                      </tr>
                    );
                  })()}
                </tbody>
              </table>
            </div>
          </div>
        )}

        {/* AVAILABILITY */}
        {tab==="availability" && (
          <div>
            <SH title="🔧 Availability + OEE" sub="SMS-2: NOF (New Oxygen Furnace) + EAF-II | 3 LRFs | SMS-3: EAF-III | 2 LRFs | Total 5 LRFs (100T, 18MVA, SMS DEMAG/SARALLE) — AVAIL-Yr25" />
            <div style={{display:"grid",gridTemplateColumns:"repeat(auto-fit,minmax(220px,1fr))",gap:12,marginBottom:14}}>
              <KPIBlock label="NOF Avg Availability" value={pct(stats.avg_nof_avail)} color={stats.avg_nof_avail>=90?T.green:T.amber} sub="≥ 90% Target" grade={gradeOf(stats.avg_nof_avail)} />
              <KPIBlock label="EAF-2 Avg Availability" value={pct(stats.avg_eaf2_avail)} color={stats.avg_eaf2_avail>=90?T.green:T.amber} sub="≥ 90% Target" grade={gradeOf(stats.avg_eaf2_avail)} />
              <KPIBlock label="EAF-3 Avg Availability" value={pct(stats.avg_eaf3_avail)} color={stats.avg_eaf3_avail>=90?T.green:T.amber} sub="≥ 90% Target" grade={gradeOf(stats.avg_eaf3_avail)} />
              <KPIBlock label="Avg FTD Quality %" value={pct(stats.avg_ftd)} color={stats.avg_ftd>=90?T.green:T.amber} sub="First Time Delivery" grade={gradeOf(stats.avg_ftd)} />
            </div>
            <div style={{display:"grid",gridTemplateColumns:"repeat(auto-fit,minmax(220px,1fr))",gap:12,marginBottom:18}}>
              <KPIBlock label="NOF (New Oxygen Furnace) OEE %" value={pct(stats.avg_oee_nof)} color={stats.avg_oee_nof>=75?T.green:T.amber} sub="≥ 75% Target" grade={gradeOf(stats.avg_oee_nof,80,70,60)} />
              <KPIBlock label="EAF-2 OEE %" value={pct(stats.avg_oee_eaf2)} color={stats.avg_oee_eaf2>=75?T.green:T.amber} sub="≥ 75% Target" grade={gradeOf(stats.avg_oee_eaf2,80,70,60)} />
              <KPIBlock label="EAF-3 OEE %" value={pct(stats.avg_oee_eaf3)} color={stats.avg_oee_eaf3>=75?T.green:T.amber} sub="≥ 75% Target" grade={gradeOf(stats.avg_oee_eaf3,80,70,60)} />
              <KPIBlock label="SMS Total OEE %" value={pct(stats.avg_oee_smsc)} color={stats.avg_oee_smsc>=75?T.green:T.amber} sub="SMS Total" grade={gradeOf(stats.avg_oee_smsc,80,70,60)} />
            </div>
            <div className="sms-2col" style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:14,marginBottom:14}}>
              <div style={{background:T.card,border:`1px solid ${T.border}`,borderRadius:12,padding:18}}>
                <SH title="Daily Availability % — All Furnaces" sub="90% Green Line" color={T.green} />
                <ResponsiveContainer width="100%" height={250}>
                  <LineChart data={availChart} margin={{top:5,right:10,bottom:20,left:0}}>
                    <CartesianGrid strokeDasharray="3 3" stroke={T.border} />
                    <XAxis dataKey="day" tick={{fill:T.muted,fontSize:8}} angle={-30} textAnchor="end" height={40} />
                    <YAxis domain={[40,105]} tick={{fill:T.muted,fontSize:9}} tickFormatter={v=>`${v}%`} />
                    <Tooltip content={<Tip />} formatter={v=>`${v?.toFixed(1)}%`} />
                    <Legend wrapperStyle={{fontSize:11}} />
                    <ReferenceLine y={90} stroke={T.green} strokeDasharray="4 2" opacity={0.5} />
                    <Line type="monotone" dataKey="NOF" stroke={T.orange} strokeWidth={2} dot={false} name="NOF Avail%" />
                    <Line type="monotone" dataKey="EAF2" stroke={T.purple} strokeWidth={2} dot={false} name="EAF-2 Avail%" />
                    <Line type="monotone" dataKey="EAF3" stroke={T.cyan} strokeWidth={2} dot={false} name="EAF-3 Avail%" />
                  </LineChart>
                </ResponsiveContainer>
              </div>
              <div style={{background:T.card,border:`1px solid ${T.border}`,borderRadius:12,padding:18}}>
                <SH title="Daily OEE % — All Furnaces" sub="75% Amber Line" color={T.amber} />
                <ResponsiveContainer width="100%" height={250}>
                  <LineChart data={oeeChart} margin={{top:5,right:10,bottom:20,left:0}}>
                    <CartesianGrid strokeDasharray="3 3" stroke={T.border} />
                    <XAxis dataKey="day" tick={{fill:T.muted,fontSize:8}} angle={-30} textAnchor="end" height={40} />
                    <YAxis domain={[20,120]} tick={{fill:T.muted,fontSize:9}} tickFormatter={v=>`${v}%`} />
                    <Tooltip content={<Tip />} formatter={v=>`${v?.toFixed(1)}%`} />
                    <Legend wrapperStyle={{fontSize:11}} />
                    <ReferenceLine y={75} stroke={T.amber} strokeDasharray="4 2" opacity={0.5} />
                    <Line type="monotone" dataKey="NOF" stroke={T.orange} strokeWidth={2} dot={false} />
                    <Line type="monotone" dataKey="EAF2" stroke={T.purple} strokeWidth={2} dot={false} />
                    <Line type="monotone" dataKey="EAF3" stroke={T.cyan} strokeWidth={2} dot={false} />
                    <Line type="monotone" dataKey="SMSC" stroke={T.green} strokeWidth={2.5} dot={false} name="SMS-TOT OEE%" />
                  </LineChart>
                </ResponsiveContainer>
              </div>
            </div>
            <div style={{background:T.card,border:`1px solid ${T.border}`,borderRadius:12,padding:16}}>
              <SH title="Daily Availability Data Table" sub={`${avail.length} daily records — from AVAIL-Yr25 · Click a row for details`} />
              <div style={{overflowX:"auto",overflowY:"auto",maxHeight:480}}>
              <table style={{width:"100%",borderCollapse:"collapse",fontSize:10,minWidth:1100}}>
                <thead><tr style={{background:"#060E1A",position:"sticky",top:0,zIndex:5}}>
                  {["Day","NOF Del","EAF2 Del","EAF3 Del","NOF Av%","EAF2 Av%","EAF3 Av%","Prod NOF","Prod EAF2","Prod EAF3","Prod SMSC","Perf NOF","Perf EAF2","Perf EAF3","OEE NOF","OEE EAF2","OEE EAF3","OEE SMSC","FTR","FTD%"].map((h,i)=>(
                    <th key={i} style={{padding:"6px 6px",color:T.amber,borderBottom:`2px solid ${T.orange}`,textAlign:"center",whiteSpace:"nowrap",fontSize:9}}>{h}</th>
                  ))}
                </tr></thead>
                <tbody>
                  {avail.filter(r=>!search||String(r.day).includes(search)).map((r,i)=>{
                    const ac=(v,g=90,w=75)=>{const x=nv(v);return x>=g?T.green:x>=w?T.amber:T.red;};
                    return (
                      <tr key={i} onClick={()=>setDrillDay(r.day)} style={{background:i%2===0?T.card:T.card2,borderBottom:`1px solid ${T.border}`,cursor:"pointer"}}>
                        <td style={{padding:"5px 6px",textAlign:"center",color:T.amber,fontWeight:700}}>D{r.day}</td>
                        {[r.nof_delay,r.eaf2_delay,r.eaf3_delay].map((v,j)=><td key={j} style={{padding:"5px 6px",textAlign:"center",color:v>300?T.red:v>100?T.amber:T.sub,fontFamily:"monospace"}}>{v?.toFixed(0)||"0"}</td>)}
                        {[r.nof_avail,r.eaf2_avail,r.eaf3_avail].map((v,j)=><td key={j} style={{padding:"5px 6px",textAlign:"center",color:ac(v),fontWeight:700,fontFamily:"monospace"}}>{v?.toFixed(1)||"–"}%</td>)}
                        {[r.prod_nof,r.prod_eaf2,r.prod_eaf3,r.prod_smsc].map((v,j)=><td key={j} style={{padding:"5px 6px",textAlign:"right",color:T.sub,fontFamily:"monospace"}}>{v?.toFixed(0)||"–"}</td>)}
                        {[r.perf_nof,r.perf_eaf2,r.perf_eaf3].map((v,j)=><td key={j} style={{padding:"5px 6px",textAlign:"center",color:nv(v)>=100?T.green:nv(v)>=90?T.amber:T.red,fontFamily:"monospace"}}>{v?.toFixed(1)||"–"}</td>)}
                        {[r.oee_nof,r.oee_eaf2,r.oee_eaf3,r.oee_smsc].map((v,j)=><td key={j} style={{padding:"5px 6px",textAlign:"center",color:ac(v,80,65),fontFamily:"monospace"}}>{v?.toFixed(1)||"–"}</td>)}
                        <td style={{padding:"5px 6px",textAlign:"right",color:T.sub,fontFamily:"monospace"}}>{r.ftr?.toFixed(0)||"–"}</td>
                        <td style={{padding:"5px 6px",textAlign:"center",color:ac(r.ftd),fontFamily:"monospace",fontWeight:700}}>{r.ftd?.toFixed(1)||"–"}%</td>
                      </tr>
                    );
                  })}
                </tbody>
              </table>
              </div>
            </div>
          </div>
        )}

        {/* ENERGY */}
        {tab==="energy" && (
          <div>
            <SH title="⚡ Energy Consumption" sub="SMS-2: EAF-II + NOF (New Oxygen Furnace) | 3 LRFs (100T, 18MVA) | SMS-3: EAF-III | 2 LRFs | Total 5 LRFs — KwH/T" />
            <div style={{display:"grid",gridTemplateColumns:"repeat(auto-fit,minmax(180px,1fr))",gap:12,marginBottom:18}}>
              <KPIBlock label="EAF-II Avg KwH/T" value={stats.avg_eaf2_energy?.toFixed(1)||"–"} color={T.purple} sub="SMS-2 EAF-II" icon="⚡" />
              <KPIBlock label="NOF (N.O.F) Avg KwH/T" value={stats.avg_nof_energy?.toFixed(1)||"–"} color={T.orange} sub="SMS-2 NOF (New Oxygen Furnace) (New Oxygen Furnace)" icon="⚡" />
              <KPIBlock label="EAF-III Avg KwH/T" value={stats.avg_eaf3_energy?.toFixed(1)||"–"} color={T.cyan} sub="SMS-3 EAF-III (2 LRFs)" icon="⚡" />
              <KPIBlock label="SMS Total Avg KwH/T" value={stats.avg_smsc_energy?.toFixed(1)||"–"} color={T.green} sub="SMS Total" icon="⚡" />
              <KPIBlock label="Electrode Avg Kg/T" value={stats.avg_elec_eaf?.toFixed(2)||"–"} color={T.amber} sub="EAF" icon="🔩" />
            </div>
            <div className="sms-2col" style={{display:"grid",gridTemplateColumns:"2fr 1fr",gap:14}}>
              <div style={{background:T.card,border:`1px solid ${T.border}`,borderRadius:12,padding:18}}>
                <SH title="Daily Energy Trend KwH/T" sub="EAF-II (LRF-1,2,3) | NOF - New Oxygen Furnace | EAF-III (LRF-1,2) | SMS Total — lower is better ↓" color={T.amber} />
                <ResponsiveContainer width="100%" height={280}>
                  <LineChart data={energyChart} margin={{top:5,right:20,bottom:20,left:10}}>
                    <CartesianGrid strokeDasharray="3 3" stroke={T.border} />
                    <XAxis dataKey="day" tick={{fill:T.muted,fontSize:8}} angle={-30} textAnchor="end" height={40} />
                    <YAxis tick={{fill:T.muted,fontSize:9}} />
                    <Tooltip content={<Tip />} />
                    <Legend wrapperStyle={{fontSize:11}} />
                    <Line type="monotone" dataKey="EAF-2" stroke={T.purple} strokeWidth={2} dot={false} />
                    <Line type="monotone" dataKey="NOF" stroke={T.orange} strokeWidth={2} dot={false} />
                    <Line type="monotone" dataKey="EAF-3" stroke={T.cyan} strokeWidth={2} dot={false} />
                    <Line type="monotone" dataKey="SMS Total" stroke={T.green} strokeWidth={3} dot={false} />
                  </LineChart>
                </ResponsiveContainer>
              </div>
              <div style={{background:T.card,border:`1px solid ${T.border}`,borderRadius:12,padding:18}}>
                <SH title="Furnace KwH/T Benchmark" sub="Total 5 LRFs: SMS-2 (3 LRFs) + SMS-3 (2 LRFs) | SMS DEMAG & SARALLE make | 100T, 18 MVA each" color={T.amber} />
                <ResponsiveContainer width="100%" height={280}>
                  <BarChart data={[{f:"EAF-2",v:stats.avg_eaf2_energy},{f:"NOF",v:stats.avg_nof_energy},{f:"EAF-3",v:stats.avg_eaf3_energy},{f:"SMS Total",v:stats.avg_smsc_energy}]} margin={{top:5,right:10,bottom:5,left:10}}>
                    <CartesianGrid strokeDasharray="3 3" stroke={T.border} />
                    <XAxis dataKey="f" tick={{fill:T.muted,fontSize:10}} />
                    <YAxis tick={{fill:T.muted,fontSize:9}} />
                    <Tooltip content={<Tip />} />
                    <Bar dataKey="v" radius={[4,4,0,0]} name="Avg KwH/T">
                      {[T.purple,T.orange,T.cyan,T.green].map((c,i)=><Cell key={i} fill={c} />)}
                    </Bar>
                  </BarChart>
                </ResponsiveContainer>
              </div>
            </div>
          </div>
        )}

        {/* CASTER */}
        {tab==="caster" && (
          <div>
            <SH title="🔩 Caster Production Analysis" sub="SMS-2 (3 Casters: Combi + Slab + Billet) | SMS-3 (2 Casters: Combi + Billet) — Caster-Yr25 + Slab-Yr25" />

            {/* ── KPI Cards ── */}
            <div style={{display:"grid",gridTemplateColumns:"repeat(auto-fit,minmax(160px,1fr))",gap:12,marginBottom:18}}>
              <KPIBlock label="SMS-2 Avg Prod/Day" value={stats.avg_prod_sms2?.toFixed(0)||"–"} unit=" MT" color={T.purple} sub="3 Casters combined" icon="🏭" />
              <KPIBlock label="SMS-3 Avg Prod/Day" value={stats.avg_prod_sms3?.toFixed(0)||"–"} unit=" MT" color={T.cyan} sub="2 Casters combined" icon="🏭" />
              <KPIBlock label="Avg Daily TAP" value={stats.avg_tap_sms?.toFixed(0)||"–"} color={T.orange} sub="Total SMS taps/day" icon="🔩" />
              <KPIBlock label="Total EAF-II Heats" value={fmt(stats.total_eaf2_heats)} color={T.purple} sub="SMS-2 EAF-II" icon="⚡" />
              <KPIBlock label="NOF Heats (SMS-2)" value={fmt(stats.total_nof_heats)} color={T.orange} sub="SMS-2 NOF (New Oxygen Furnace)" icon="⚡" />
              <KPIBlock label="Total EAF-III Heats" value={fmt(stats.total_eaf3_heats)} color={T.cyan} sub="SMS-3 EAF-III" icon="⚡" />
            </div>

            {/* ── SMS-2 Section ── */}
            <div style={{background:`${T.purple}08`,border:`1px solid ${T.purple}30`,borderRadius:14,padding:18,marginBottom:16}}>
              <div style={{display:"flex",alignItems:"center",gap:10,marginBottom:14}}>
                <div style={{width:4,height:24,background:`linear-gradient(${T.purple},#8B5CF6)`,borderRadius:2}}/>
                <div>
                  <div style={{fontSize:15,fontWeight:800,color:T.purple}}>SMS-2 — 3 Casters</div>
                  <div style={{fontSize:10,color:T.muted,marginTop:1}}>EAF-II + NOF (New Oxygen Furnace) · LRF-1, LRF-2, LRF-3</div>
                </div>
              </div>
              <div className="sms-3col" style={{display:"grid",gridTemplateColumns:"1fr 1fr 1fr",gap:12,marginBottom:12}}>

                {/* Combi Caster */}
                <div style={{background:T.card,border:`1px solid ${T.border2}`,borderRadius:10,padding:14}}>
                  <div style={{fontSize:11,fontWeight:700,color:"#A78BFA",marginBottom:10,display:"flex",alignItems:"center",gap:6}}>
                    <span style={{background:"#A78BFA20",borderRadius:5,padding:"2px 8px"}}>① Combi Caster</span>
                    <span style={{fontSize:9,color:T.muted}}>BLM · BEAM · RND</span>
                  </div>
                  <ResponsiveContainer width="100%" height={160}>
                    <BarChart data={caster.slice(0,30).map(r=>({day:`D${r.day}`,BLM:r.cc_blm,BEAM:r.cc_beam,RND:r.cc_rnd}))} margin={{top:0,right:5,bottom:20,left:0}}>
                      <CartesianGrid strokeDasharray="3 3" stroke={T.border} />
                      <XAxis dataKey="day" tick={{fill:T.muted,fontSize:7}} angle={-45} textAnchor="end" height={35}/>
                      <YAxis tick={{fill:T.muted,fontSize:8}}/>
                      <Tooltip content={<Tip />}/>
                      <Legend wrapperStyle={{fontSize:9}}/>
                      <Bar dataKey="BLM" fill="#A78BFA" stackId="c" radius={[0,0,0,0]}/>
                      <Bar dataKey="BEAM" fill="#7C3AED" stackId="c" radius={[0,0,0,0]}/>
                      <Bar dataKey="RND" fill="#6D28D9" stackId="c" radius={[2,2,0,0]}/>
                    </BarChart>
                  </ResponsiveContainer>
                </div>

                {/* Slab Caster */}
                <div style={{background:T.card,border:`1px solid ${T.border2}`,borderRadius:10,padding:14}}>
                  <div style={{fontSize:11,fontWeight:700,color:T.blue,marginBottom:10,display:"flex",alignItems:"center",gap:6}}>
                    <span style={{background:`${T.blue}20`,borderRadius:5,padding:"2px 8px"}}>② Slab Caster</span>
                    <span style={{fontSize:9,color:T.muted}}>SLB production</span>
                  </div>
                  <ResponsiveContainer width="100%" height={160}>
                    <AreaChart data={caster.slice(0,30).map(r=>({day:`D${r.day}`,SLB:r.cc_slb}))} margin={{top:0,right:5,bottom:20,left:0}}>
                      <defs>
                        <linearGradient id="gSlab" x1="0" y1="0" x2="0" y2="1">
                          <stop offset="5%" stopColor={T.blue} stopOpacity={0.4}/>
                          <stop offset="95%" stopColor={T.blue} stopOpacity={0}/>
                        </linearGradient>
                      </defs>
                      <CartesianGrid strokeDasharray="3 3" stroke={T.border}/>
                      <XAxis dataKey="day" tick={{fill:T.muted,fontSize:7}} angle={-45} textAnchor="end" height={35}/>
                      <YAxis tick={{fill:T.muted,fontSize:8}}/>
                      <Tooltip content={<Tip />}/>
                      <Area type="monotone" dataKey="SLB" stroke={T.blue} fill="url(#gSlab)" strokeWidth={2} name="Slab MT"/>
                    </AreaChart>
                  </ResponsiveContainer>
                </div>

                {/* Billet Caster */}
                <div style={{background:T.card,border:`1px solid ${T.border2}`,borderRadius:10,padding:14}}>
                  <div style={{fontSize:11,fontWeight:700,color:T.orange,marginBottom:10,display:"flex",alignItems:"center",gap:6}}>
                    <span style={{background:`${T.orange}20`,borderRadius:5,padding:"2px 8px"}}>③ Billet Caster</span>
                    <span style={{fontSize:9,color:T.muted}}>RND · BLM · BLT</span>
                  </div>
                  <ResponsiveContainer width="100%" height={160}>
                    <BarChart data={caster.slice(0,30).map(r=>({day:`D${r.day}`,RND:r.bc_rnd,BLM:r.bc_blm,BLT:r.bc_blt}))} margin={{top:0,right:5,bottom:20,left:0}}>
                      <CartesianGrid strokeDasharray="3 3" stroke={T.border}/>
                      <XAxis dataKey="day" tick={{fill:T.muted,fontSize:7}} angle={-45} textAnchor="end" height={35}/>
                      <YAxis tick={{fill:T.muted,fontSize:8}}/>
                      <Tooltip content={<Tip />}/>
                      <Legend wrapperStyle={{fontSize:9}}/>
                      <Bar dataKey="RND" fill={T.orange} stackId="b" radius={[0,0,0,0]}/>
                      <Bar dataKey="BLM" fill="#EA580C" stackId="b" radius={[0,0,0,0]}/>
                      <Bar dataKey="BLT" fill="#C2410C" stackId="b" radius={[2,2,0,0]}/>
                    </BarChart>
                  </ResponsiveContainer>
                </div>

              </div>

              {/* SMS-2 Combined Trend */}
              <div style={{background:T.card,border:`1px solid ${T.border}`,borderRadius:10,padding:14}}>
                <div style={{fontSize:11,fontWeight:700,color:T.purple,marginBottom:8}}>SMS-2 Total Daily Production (MT) — All 3 Casters</div>
                <ResponsiveContainer width="100%" height={130}>
                  <ComposedChart data={caster.slice(0,30).map(r=>({day:`D${r.day}`,Total:r.prod_sms2,EAF2:r.eaf2_heats,NOF:r.neof_heats}))} margin={{top:0,right:20,bottom:20,left:10}}>
                    <CartesianGrid strokeDasharray="3 3" stroke={T.border}/>
                    <XAxis dataKey="day" tick={{fill:T.muted,fontSize:7}} angle={-45} textAnchor="end" height={35}/>
                    <YAxis yAxisId="l" tick={{fill:T.muted,fontSize:8}}/>
                    <YAxis yAxisId="r" orientation="right" tick={{fill:T.muted,fontSize:8}}/>
                    <Tooltip content={<Tip />}/>
                    <Legend wrapperStyle={{fontSize:9}}/>
                    <Area yAxisId="l" type="monotone" dataKey="Total" stroke={T.purple} fill={`${T.purple}20`} strokeWidth={2.5} name="SMS-2 Total MT"/>
                    <Line yAxisId="r" type="monotone" dataKey="EAF2" stroke={T.amber} strokeWidth={1.5} dot={false} name="EAF-II Heats"/>
                    <Line yAxisId="r" type="monotone" dataKey="NOF" stroke={T.orange} strokeWidth={1.5} dot={false} name="NOF (New Oxygen Furnace) Heats"/>
                  </ComposedChart>
                </ResponsiveContainer>
              </div>
            </div>

            {/* ── SMS-3 Section ── */}
            <div style={{background:`${T.cyan}08`,border:`1px solid ${T.cyan}30`,borderRadius:14,padding:18}}>
              <div style={{display:"flex",alignItems:"center",gap:10,marginBottom:14}}>
                <div style={{width:4,height:24,background:`linear-gradient(${T.cyan},#0891B2)`,borderRadius:2}}/>
                <div>
                  <div style={{fontSize:15,fontWeight:800,color:T.cyan}}>SMS-3 — 2 Casters</div>
                  <div style={{fontSize:10,color:T.muted,marginTop:1}}>EAF-III (Electric Arc Furnace) · LRF-1, LRF-2 (100T, 18MVA each) · Vacuum Degassing</div>
                </div>
              </div>
              <div className="sms-3col" style={{display:"grid",gridTemplateColumns:"1fr 1fr 1fr",gap:12}}>

                {/* SMS-3 Combi Caster */}
                <div style={{background:T.card,border:`1px solid ${T.border2}`,borderRadius:10,padding:14}}>
                  <div style={{fontSize:11,fontWeight:700,color:T.cyan,marginBottom:10,display:"flex",alignItems:"center",gap:6}}>
                    <span style={{background:`${T.cyan}20`,borderRadius:5,padding:"2px 8px"}}>① Combi Caster</span>
                    <span style={{fontSize:9,color:T.muted}}>BLM · BEAM · RND</span>
                  </div>
                  <ResponsiveContainer width="100%" height={160}>
                    <BarChart data={caster.slice(0,30).map(r=>({day:`D${r.day}`,BLM:r.sms3_cc_blm,BEAM:r.sms3_cc_beam,RND:r.sms3_cc_rnd}))} margin={{top:0,right:5,bottom:20,left:0}}>
                      <CartesianGrid strokeDasharray="3 3" stroke={T.border}/>
                      <XAxis dataKey="day" tick={{fill:T.muted,fontSize:7}} angle={-45} textAnchor="end" height={35}/>
                      <YAxis tick={{fill:T.muted,fontSize:8}}/>
                      <Tooltip content={<Tip />}/>
                      <Legend wrapperStyle={{fontSize:9}}/>
                      <Bar dataKey="BLM" fill={T.cyan} stackId="c3" radius={[0,0,0,0]}/>
                      <Bar dataKey="BEAM" fill="#0891B2" stackId="c3" radius={[0,0,0,0]}/>
                      <Bar dataKey="RND" fill="#0E7490" stackId="c3" radius={[2,2,0,0]}/>
                    </BarChart>
                  </ResponsiveContainer>
                </div>

                {/* SMS-3 Billet Caster */}
                <div style={{background:T.card,border:`1px solid ${T.border2}`,borderRadius:10,padding:14}}>
                  <div style={{fontSize:11,fontWeight:700,color:T.teal,marginBottom:10,display:"flex",alignItems:"center",gap:6}}>
                    <span style={{background:`${T.teal}20`,borderRadius:5,padding:"2px 8px"}}>② Billet Caster</span>
                    <span style={{fontSize:9,color:T.muted}}>BLT production</span>
                  </div>
                  <ResponsiveContainer width="100%" height={160}>
                    <AreaChart data={caster.slice(0,30).map(r=>({day:`D${r.day}`,BLT:r.sms3_bc_blt}))} margin={{top:0,right:5,bottom:20,left:0}}>
                      <defs>
                        <linearGradient id="gBlt" x1="0" y1="0" x2="0" y2="1">
                          <stop offset="5%" stopColor={T.teal} stopOpacity={0.4}/>
                          <stop offset="95%" stopColor={T.teal} stopOpacity={0}/>
                        </linearGradient>
                      </defs>
                      <CartesianGrid strokeDasharray="3 3" stroke={T.border}/>
                      <XAxis dataKey="day" tick={{fill:T.muted,fontSize:7}} angle={-45} textAnchor="end" height={35}/>
                      <YAxis tick={{fill:T.muted,fontSize:8}}/>
                      <Tooltip content={<Tip />}/>
                      <Area type="monotone" dataKey="BLT" stroke={T.teal} fill="url(#gBlt)" strokeWidth={2} name="BLT MT"/>
                    </AreaChart>
                  </ResponsiveContainer>
                </div>

                {/* SMS-3 Combined Trend */}
                <div style={{background:T.card,border:`1px solid ${T.border}`,borderRadius:10,padding:14}}>
                  <div style={{fontSize:11,fontWeight:700,color:T.cyan,marginBottom:8}}>SMS-3 Total Daily (MT)</div>
                  <ResponsiveContainer width="100%" height={160}>
                    <AreaChart data={caster.slice(0,30).map(r=>({day:`D${r.day}`,Total:r.prod_sms3,Heats:r.eaf3_heats}))} margin={{top:0,right:5,bottom:20,left:0}}>
                      <defs>
                        <linearGradient id="gSMS3" x1="0" y1="0" x2="0" y2="1">
                          <stop offset="5%" stopColor={T.cyan} stopOpacity={0.3}/>
                          <stop offset="95%" stopColor={T.cyan} stopOpacity={0}/>
                        </linearGradient>
                      </defs>
                      <CartesianGrid strokeDasharray="3 3" stroke={T.border}/>
                      <XAxis dataKey="day" tick={{fill:T.muted,fontSize:7}} angle={-45} textAnchor="end" height={35}/>
                      <YAxis tick={{fill:T.muted,fontSize:8}}/>
                      <Tooltip content={<Tip />}/>
                      <Area type="monotone" dataKey="Total" stroke={T.cyan} fill="url(#gSMS3)" strokeWidth={2.5} name="SMS-3 Total MT"/>
                    </AreaChart>
                  </ResponsiveContainer>
                </div>

              </div>
            </div>
          </div>
        )}

        {tab==="slab" && (
          <div>
            <SH title="🧱 Slab Caster — SMS-2" sub="SMS-2 Slab Caster — Production | Availability | Performance | FTR | OEE — Slab-Yr25" />
            <div style={{display:"grid",gridTemplateColumns:"repeat(auto-fit,minmax(220px,1fr))",gap:12,marginBottom:18}}>
              <KPIBlock label="Total Slab Production" value={fmt(stats.total_slab_prod)} unit=" MT" color={T.blue} sub={`${slab.length} days`} icon="🧱" />
              <KPIBlock label="Avg Daily Prod" value={(stats.total_slab_prod/Math.max(slab.length,1)).toFixed(0)} unit=" MT/Day" color={T.orange} />
              <KPIBlock label="Avg Availability" value={pct(stats.avg_slab_avail)} color={stats.avg_slab_avail>=90?T.green:T.amber} grade={gradeOf(stats.avg_slab_avail)} />
              <KPIBlock label="Avg OEE" value={stats.avg_slab_oee?.toFixed(3)||"–"} color={T.cyan} />
            </div>
            <div className="sms-2col" style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:14}}>
              <div style={{background:T.card,border:`1px solid ${T.border}`,borderRadius:12,padding:18}}>
                <SH title="SMS-2 Slab Caster — Daily Trend" sub="Production MT + Availability %" color={T.blue} />
                <ResponsiveContainer width="100%" height={250}>
                  <ComposedChart data={slabChart} margin={{top:5,right:10,bottom:20,left:10}}>
                    <CartesianGrid strokeDasharray="3 3" stroke={T.border} />
                    <XAxis dataKey="date" tick={{fill:T.muted,fontSize:8}} angle={-30} textAnchor="end" height={40} />
                    <YAxis yAxisId="l" tick={{fill:T.muted,fontSize:9}} />
                    <YAxis yAxisId="r" orientation="right" domain={[0,110]} tick={{fill:T.muted,fontSize:9}} tickFormatter={v=>`${v}%`} />
                    <Tooltip content={<Tip />} />
                    <Legend wrapperStyle={{fontSize:11}} />
                    <Bar yAxisId="l" dataKey="Prod" fill={T.blue} radius={[2,2,0,0]} name="Slab Prod MT" />
                    <Line yAxisId="r" type="monotone" dataKey="Avail" stroke={T.green} strokeWidth={2} dot={false} name="Avail%" />
                  </ComposedChart>
                </ResponsiveContainer>
              </div>
              <div style={{background:T.card,border:`1px solid ${T.border}`,borderRadius:12,padding:16,overflowY:"auto",maxHeight:340}}>
                <SH title="Slab Daily Records" sub={`${slab.length} entries`} color={T.blue} />
                <table style={{width:"100%",borderCollapse:"collapse",fontSize:10}}>
                  <thead><tr style={{background:"#060E1A"}}>
                    {["Date","Prod MT","Avail%","Perf","FTR%","OEE","Remarks"].map((h,i)=>(
                      <th key={i} style={{padding:"6px 7px",color:T.amber,borderBottom:`1px solid ${T.orange}`,textAlign:"center",fontSize:9}}>{h}</th>
                    ))}
                  </tr></thead>
                  <tbody>
                    {slab.filter(r=>!search||r.date?.includes(search)||r.remarks?.toLowerCase().includes(search.toLowerCase())).map((r,i)=>(
                      <tr key={i} style={{background:i%2===0?T.card:T.card2,borderBottom:`1px solid ${T.border}`}}>
                        <td style={{padding:"5px 7px",color:T.amber,fontWeight:700,whiteSpace:"nowrap"}}>{r.date?.substr(5)}</td>
                        <td style={{padding:"5px 7px",textAlign:"right",color:T.blue,fontFamily:"monospace"}}>{r.production?.toFixed(0)||"–"}</td>
                        <td style={{padding:"5px 7px",textAlign:"center",color:nv(r.availability)>=90?T.green:T.amber,fontWeight:700}}>{r.availability?.toFixed(1)||"–"}%</td>
                        <td style={{padding:"5px 7px",textAlign:"center",color:T.sub,fontFamily:"monospace"}}>{r.performance?.toFixed(2)||"–"}</td>
                        <td style={{padding:"5px 7px",textAlign:"center",color:nv(r.ftr_day)>=90?T.green:T.amber,fontFamily:"monospace"}}>{r.ftr_day?.toFixed(1)||"–"}%</td>
                        <td style={{padding:"5px 7px",textAlign:"center",color:T.cyan,fontFamily:"monospace"}}>{r.oee?.toFixed(3)||"–"}</td>
                        <td style={{padding:"5px 7px",color:T.muted,maxWidth:120,overflow:"hidden",textOverflow:"ellipsis",whiteSpace:"nowrap",fontSize:9}} title={r.remarks}>{r.remarks||"–"}</td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </div>
          </div>
        )}

        {/* CHARGE MIX */}
        {tab==="charge" && (
          <div>
            <SH title="⚗️ Charge Mix Analysis" sub="SMS-2: NOF (New Oxygen Furnace) + EAF-II | SMS-3: EAF-III — HM% | DRI% | Scrap% | Yield% | Flux Kg/T — Charge Mix-Yr25" />
            <div style={{display:"grid",gridTemplateColumns:"repeat(auto-fit,minmax(220px,1fr))",gap:12,marginBottom:14}}>
              <KPIBlock label="NOF Avg HM %" value={pct(stats.avg_nof_hm)} color={T.orange} sub={`DRI: ${(stats.avg_nof_dri||0).toFixed(1)}%`} icon="🔥" />
              <KPIBlock label="EAF-2 Avg HM %" value={pct(stats.avg_eaf2_hm)} color={T.purple} sub="Hot Metal" icon="🔥" />
              <KPIBlock label="EAF-3 Avg HM %" value={pct(stats.avg_eaf3_hm)} color={T.cyan} sub="Hot Metal" icon="🔥" />
              <KPIBlock label="EAF-3 Avg Flux" value={stats.avg_flux?.toFixed(1)||"–"} unit=" Kg/T" color={T.pink} sub="Flux/Tonne" icon="⚗️" />
            </div>
            <div style={{display:"grid",gridTemplateColumns:"repeat(auto-fit,minmax(220px,1fr))",gap:12,marginBottom:18}}>
              <KPIBlock label="NOF Yield %" value={pct(stats.avg_yield_nof)} color={stats.avg_yield_nof>=85?T.green:T.amber} sub="CHG/PRD" grade={gradeOf(stats.avg_yield_nof,88,85,80)} />
              <KPIBlock label="EAF-2 Yield %" value={pct(stats.avg_yield_eaf2)} color={stats.avg_yield_eaf2>=85?T.green:T.amber} sub="CHG/PRD" grade={gradeOf(stats.avg_yield_eaf2,88,85,80)} />
              <KPIBlock label="EAF-3 Yield %" value={pct(stats.avg_yield_eaf3)} color={stats.avg_yield_eaf3>=85?T.green:T.amber} sub="CHG/PRD" grade={gradeOf(stats.avg_yield_eaf3,88,85,80)} />
              <KPIBlock label="SMS Total Yield %" value={pct(stats.avg_yield_smsc)} color={stats.avg_yield_smsc>=85?T.green:T.amber} sub="SMS Total" grade={gradeOf(stats.avg_yield_smsc,88,85,80)} />
            </div>
            <div className="sms-2col" style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:14}}>
              <div style={{background:T.card,border:`1px solid ${T.border}`,borderRadius:12,padding:18}}>
                <SH title="Daily HM % Trend" sub="NOF | EAF-2 | EAF-3" color={T.orange} />
                <ResponsiveContainer width="100%" height={250}>
                  <LineChart data={chargeChart} margin={{top:5,right:10,bottom:20,left:0}}>
                    <CartesianGrid strokeDasharray="3 3" stroke={T.border} />
                    <XAxis dataKey="day" tick={{fill:T.muted,fontSize:8}} angle={-30} textAnchor="end" height={40} />
                    <YAxis tick={{fill:T.muted,fontSize:9}} tickFormatter={v=>`${v}%`} />
                    <Tooltip content={<Tip />} formatter={v=>`${v?.toFixed(1)}%`} />
                    <Legend wrapperStyle={{fontSize:11}} />
                    <Line type="monotone" dataKey="NOF HM%" stroke={T.orange} strokeWidth={2.5} dot={{r:3}} />
                    <Line type="monotone" dataKey="EAF2 HM%" stroke={T.purple} strokeWidth={2} dot={{r:2}} />
                    <Line type="monotone" dataKey="EAF3 HM%" stroke={T.cyan} strokeWidth={2} dot={{r:2}} />
                  </LineChart>
                </ResponsiveContainer>
              </div>
              <div style={{background:T.card,border:`1px solid ${T.border}`,borderRadius:12,padding:18}}>
                <SH title="Daily Yield % Trend" sub="Higher is better ↑" color={T.green} />
                <ResponsiveContainer width="100%" height={250}>
                  <LineChart data={yieldChart} margin={{top:5,right:10,bottom:20,left:0}}>
                    <CartesianGrid strokeDasharray="3 3" stroke={T.border} />
                    <XAxis dataKey="day" tick={{fill:T.muted,fontSize:8}} angle={-30} textAnchor="end" height={40} />
                    <YAxis domain={[70,100]} tick={{fill:T.muted,fontSize:9}} tickFormatter={v=>`${v}%`} />
                    <Tooltip content={<Tip />} formatter={v=>`${v?.toFixed(2)}%`} />
                    <Legend wrapperStyle={{fontSize:11}} />
                    <Line type="monotone" dataKey="NOF" stroke={T.orange} strokeWidth={2} dot={{r:2}} name="NOF Yield%" />
                    <Line type="monotone" dataKey="EAF2" stroke={T.purple} strokeWidth={2} dot={{r:2}} name="EAF2 Yield%" />
                    <Line type="monotone" dataKey="EAF3" stroke={T.cyan} strokeWidth={2} dot={{r:2}} name="EAF3 Yield%" />
                  </LineChart>
                </ResponsiveContainer>
              </div>
            </div>
          </div>
        )}

        {/* PROCESS FLOW */}
        {tab==="processflow" && (
          <div>
            <SH title="🔄 SMS Process Flow Diagram — Raigarh" sub="Blast Furnace → EAF/NOF → LRF → RH/VD → Casters | As per JSPL Plant Layout" color={T.teal} />

            {/* Plant Info Cards */}
            <div style={{display:"grid",gridTemplateColumns:"repeat(auto-fit,minmax(160px,1fr))",gap:12,marginBottom:20}}>
              {[
                {icon:"🏭",title:"SMS-2 Furnaces",val:"EAF-II + NOF",sub:"2 Furnaces (100MT each)",c:T.purple},
                {icon:"🏭",title:"SMS-3 Furnace",val:"EAF-III",sub:"1 Furnace (100MT)",c:T.cyan},
                {icon:"🔥",title:"Total LRF",val:"5 Nos",sub:"SMS-2: 3 | SMS-3: 2",c:T.orange},
                {icon:"⚡",title:"LRF Specs",val:"18 MVA each",sub:"SMS DEMAG & SARALLE | 100T",c:T.amber},
                {icon:"🧱",title:"Total Casters",val:"5 Nos",sub:"SMS-2: 3 (Combi+Billet+Slab) | SMS-3: 2 (Combi+Billet)",c:T.green},
              ].map((c,i)=>(
                <div key={i} style={{background:T.card,border:`1px solid ${c.c}30`,borderRadius:12,padding:"14px 16px",textAlign:"center"}}>
                  <div style={{fontSize:28,marginBottom:6}}>{c.icon}</div>
                  <div style={{fontSize:9,color:T.muted,textTransform:"uppercase",letterSpacing:1,marginBottom:4}}>{c.title}</div>
                  <div style={{fontSize:18,fontWeight:900,color:c.c,fontFamily:"monospace"}}>{c.val}</div>
                  <div style={{fontSize:10,color:T.sub,marginTop:4}}>{c.sub}</div>
                </div>
              ))}
            </div>

            {/* Main Flow Diagram */}
            <div className="sms-2col" style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:16,marginBottom:16}}>

              {/* SMS-2 Flow */}
              <div style={{background:`${T.purple}08`,border:`1px solid ${T.purple}30`,borderRadius:14,padding:20}}>
                <div style={{fontSize:14,fontWeight:800,color:T.purple,marginBottom:16,display:"flex",alignItems:"center",gap:8}}>
                  <span style={{background:`${T.purple}20`,borderRadius:6,padding:"3px 10px"}}>SMS-2</span>
                  <span style={{fontSize:10,color:T.muted}}>NOF (New Oxygen Furnace) + EAF-II</span>
                </div>

                {/* Flow Steps SMS-2 */}
                {[
                  {step:"RAW MATERIALS",detail:"DRI + Hot Metal (from BF) + Scrap + Bucket Charging",c:T.muted,w:"⛏️"},
                  {step:"NOF — New Oxygen Furnace",detail:"Hot Metal + DRI + Scrap → Steel (100MT) | O₂ Blowing",c:T.orange,w:"🔥"},
                  {step:"EAF-II — Electric Arc Furnace",detail:"Scrap + DRI + Hot Metal → Steel (100MT) | Arc Heating",c:T.purple,w:"⚡"},
                  {step:"LRF-1 / LRF-2 / LRF-3",detail:"Ladle Refining Furnace | 3 Nos | 100T, 18 MVA each | SMS DEMAG & SARALLE",c:T.amber,w:"🏺"},
                  {step:"RH Degasser / Vacuum Degassing",detail:"Secondary Metallurgy | Steel Quality Improvement",c:T.blue,w:"🌀"},
                  {step:"① COMBI CASTER (4 Strand)",detail:"Output: Beam Blank + Bloom + Round → RUBM/Mills",c:"#A78BFA",w:"🔩"},
                  {step:"② SLAB CASTER (Single Strand)",detail:"Output: Slab → Plate Mill 2 HI / Plate Mill 4 HI",c:T.blue,w:"🧱"},
                  {step:"③ BILLET CASTER (6 Strand)",detail:"Output: Billet + Round → Rolling Mills",c:T.orange,w:"📦"},
                ].map((s,i)=>(
                  <div key={i} style={{display:"flex",alignItems:"flex-start",gap:10,marginBottom:10}}>
                    {i<7 && <div style={{display:"flex",flexDirection:"column",alignItems:"center"}}>
                      <div style={{width:28,height:28,borderRadius:"50%",background:`${s.c}20`,border:`2px solid ${s.c}`,display:"flex",alignItems:"center",justifyContent:"center",fontSize:13,flexShrink:0}}>{s.w}</div>
                      {i<7 && <div style={{width:2,height:12,background:`${s.c}40`,marginTop:2}}/>}
                    </div>}
                    <div style={{flex:1,background:`${s.c}08`,border:`1px solid ${s.c}20`,borderRadius:8,padding:"8px 12px"}}>
                      <div style={{fontSize:11,fontWeight:700,color:s.c}}>{s.step}</div>
                      <div style={{fontSize:9,color:T.muted,marginTop:2}}>{s.detail}</div>
                    </div>
                  </div>
                ))}
              </div>

              {/* SMS-3 Flow */}
              <div style={{background:`${T.cyan}08`,border:`1px solid ${T.cyan}30`,borderRadius:14,padding:20}}>
                <div style={{fontSize:14,fontWeight:800,color:T.cyan,marginBottom:16,display:"flex",alignItems:"center",gap:8}}>
                  <span style={{background:`${T.cyan}20`,borderRadius:6,padding:"3px 10px"}}>SMS-3</span>
                  <span style={{fontSize:10,color:T.muted}}>EAF-III (Electric Arc Furnace)</span>
                </div>

                {[
                  {step:"RAW MATERIALS",detail:"Hot Metal (from BF-2) + DRI + Scrap + O₂",c:T.muted,w:"⛏️"},
                  {step:"EAF-III — Electric Arc Furnace",detail:"1 No. | 100MT capacity | Hot Metal + DRI + Scrap",c:T.cyan,w:"⚡"},
                  {step:"LRF-1 / LRF-2",detail:"Ladle Refining Furnace | 2 Nos | 100T, 18 MVA each | SMS DEMAG & SARALLE",c:T.amber,w:"🏺"},
                  {step:"Vacuum Degassing",detail:"Secondary Metallurgy | Grade Improvement | VD unit",c:T.blue,w:"🌀"},
                  {step:"① COMBI CASTER (4 Strand)",detail:"Output: Beam Blank + Bloom + Round → MLSM / RUBM",c:T.cyan,w:"🔩"},
                  {step:"② BILLET CASTER",detail:"Output: Billet + Round → Rolling Mills / Market",c:T.teal,w:"📦"},
                ].map((s,i)=>(
                  <div key={i} style={{display:"flex",alignItems:"flex-start",gap:10,marginBottom:10}}>
                    <div style={{display:"flex",flexDirection:"column",alignItems:"center"}}>
                      <div style={{width:28,height:28,borderRadius:"50%",background:`${s.c}20`,border:`2px solid ${s.c}`,display:"flex",alignItems:"center",justifyContent:"center",fontSize:13,flexShrink:0}}>{s.w}</div>
                      {i<5 && <div style={{width:2,height:12,background:`${s.c}40`,marginTop:2}}/>}
                    </div>
                    <div style={{flex:1,background:`${s.c}08`,border:`1px solid ${s.c}20`,borderRadius:8,padding:"8px 12px"}}>
                      <div style={{fontSize:11,fontWeight:700,color:s.c}}>{s.step}</div>
                      <div style={{fontSize:9,color:T.muted,marginTop:2}}>{s.detail}</div>
                    </div>
                  </div>
                ))}

                {/* LRF Spec Box */}
                <div style={{marginTop:20,background:"#0A1220",border:`1px solid ${T.amber}30`,borderRadius:10,padding:14}}>
                  <div style={{fontSize:11,fontWeight:700,color:T.amber,marginBottom:10}}>🔥 LRF Specifications (All 5 Units)</div>
                  {[
                    ["Total No. of LRF","5 (SMS-2: 3 + SMS-3: 2)"],
                    ["Make","SMS DEMAG and SARALLE"],
                    ["Capacity","100T each"],
                    ["Transformer Rating","18 MVA each"],
                    ["Purpose","Ladle Refining — Temperature + Chemistry Control"],
                  ].map(([k,v],i)=>(
                    <div key={i} style={{display:"flex",justifyContent:"space-between",padding:"5px 0",borderBottom:i<4?`1px solid ${T.border}`:"none"}}>
                      <span style={{fontSize:10,color:T.muted}}>{k}</span>
                      <span style={{fontSize:10,color:T.text,fontWeight:600}}>{v}</span>
                    </div>
                  ))}
                </div>

                {/* Input Materials Box */}
                <div style={{marginTop:12,background:"#0A1220",border:`1px solid ${T.green}30`,borderRadius:10,padding:14}}>
                  <div style={{fontSize:11,fontWeight:700,color:T.green,marginBottom:10}}>⚗️ Charge Mix (EAF/NOF Input)</div>
                  {[
                    ["Hot Metal (HM)","From Blast Furnace via Torpedo Car"],
                    ["DRI","From DRI Plant (Kiln 1-6, 7-10)"],
                    ["Scrap","Purchased + Generated internally"],
                    ["O₂","Oxygen Plant 2×380 TPD"],
                    ["Flux / Lime","From Lime Dolo Plant"],
                  ].map(([k,v],i)=>(
                    <div key={i} style={{display:"flex",justifyContent:"space-between",padding:"5px 0",borderBottom:i<4?`1px solid ${T.border}`:"none"}}>
                      <span style={{fontSize:10,color:T.muted}}>{k}</span>
                      <span style={{fontSize:10,color:T.sub}}>{v}</span>
                    </div>
                  ))}
                </div>
              </div>
            </div>

            {/* Bottom - Caster Output Summary */}
            <div style={{background:T.card,border:`1px solid ${T.border}`,borderRadius:12,padding:18}}>
              <div style={{fontSize:13,fontWeight:800,color:T.text,marginBottom:14}}>📦 Caster Output Products → Downstream Mills</div>
              <div style={{display:"grid",gridTemplateColumns:"repeat(auto-fit,minmax(180px,1fr))",gap:10}}>
                {[
                  {caster:"SMS-2 Combi Caster",products:"Beam Blank, Bloom, Round",mill:"RUBM (Rail & Universal Beam Mill)",c:T.purple},
                  {caster:"SMS-2 Slab Caster",products:"Slab",mill:"Plate Mill 2HI / Plate Mill 4HI → Plates, Coils, End Cut",c:T.blue},
                  {caster:"SMS-2 Billet Caster",products:"Billet, Round, Bloom",mill:"Rolling Mills → Bars, Rods",c:T.orange},
                  {caster:"SMS-3 Combi Caster",products:"Beam Blank, Bloom, Round",mill:"MLSM (Medium & Light Struct. Mill) / RUBM",c:T.cyan},
                  {caster:"SMS-3 Billet Caster",products:"Billet, Round",mill:"Rolling Mills / Market",c:T.teal},
                ].map((c,i)=>(
                  <div key={i} style={{background:`${c.c}08`,border:`1px solid ${c.c}25`,borderRadius:10,padding:"12px 14px"}}>
                    <div style={{fontSize:10,fontWeight:700,color:c.c,marginBottom:6}}>{c.caster}</div>
                    <div style={{fontSize:9,color:T.text,marginBottom:4}}><b>Products:</b> {c.products}</div>
                    <div style={{fontSize:9,color:T.muted}}><b>→</b> {c.mill}</div>
                  </div>
                ))}
              </div>
            </div>
          </div>
        )}

        {/* KPI SUMMARY TABLE */}
        {tab==="kpitable" && (
          <div>
            <SH title="📊 Complete KPI Summary — All Parameters" sub="Source Sheet | Actual | Benchmark | Grade A-D | RAG Status" color={T.cyan} />
            <div style={{background:T.card,border:`1px solid ${T.border}`,borderRadius:12,padding:20,overflowX:"auto"}}>
              <table style={{width:"100%",borderCollapse:"collapse",fontSize:12}}>
                <thead><tr style={{background:"#060E1A"}}>
                  {["#","KPI Parameter","Sheet Source","Actual Value","Benchmark","Grade","RAG Status","Notes"].map((h,i)=>(
                    <th key={i} style={{padding:"11px 12px",color:T.amber,borderBottom:`2px solid ${T.orange}`,textAlign:i<=1?"left":"center",fontWeight:700,fontSize:10,textTransform:"uppercase",letterSpacing:0.5,whiteSpace:"nowrap"}}>{h}</th>
                  ))}
                </tr></thead>
                <tbody>
                  {[
                    {p:"SMS Total Production (MT)",s:"Prod-Yr25",v:fmtL(stats.smsc_total_actual),b:"Target "+fmtL(stats.smsc_total_target),g:gradeOf(stats.smsc_total_perf),rv:stats.smsc_total_perf,rt:[100,90],n:"YTD vs Annual Target"},
                    {p:"SMS Total Performance %",s:"Prod-Yr25",v:pct(stats.smsc_total_perf),b:"100%",g:gradeOf(stats.smsc_total_perf),rv:stats.smsc_total_perf,rt:[100,90],n:"Actual/Target achievement"},
                    {p:"SMS-2 Performance % (NOF+EAF2)",s:"Prod-Yr25",v:pct(stats.sms2_total_perf),b:"100%",g:gradeOf(stats.sms2_total_perf),rv:stats.sms2_total_perf,rt:[100,90],n:"NOF+EAF-II | 3 LRFs | Combi+Billet+Slab"},
                    {p:"SMS-3 Performance % (EAF3)",s:"Prod-Yr25",v:pct(stats.sms3_total_perf),b:"100%",g:gradeOf(stats.sms3_total_perf),rv:stats.sms3_total_perf,rt:[100,90],n:"EAF-III | 2 LRFs | Combi+Billet"},
                    {p:"NOF (New Oxygen Furnace) Avg Availability %",s:"AVAIL-Yr25",v:pct(stats.avg_nof_avail),b:"≥ 90%",g:gradeOf(stats.avg_nof_avail),rv:stats.avg_nof_avail,rt:[90,75],n:"NOF furnace uptime"},
                    {p:"EAF-2 Average Availability %",s:"AVAIL-Yr25",v:pct(stats.avg_eaf2_avail),b:"≥ 90%",g:gradeOf(stats.avg_eaf2_avail),rv:stats.avg_eaf2_avail,rt:[90,75],n:"EAF-II uptime"},
                    {p:"EAF-3 Average Availability %",s:"AVAIL-Yr25",v:pct(stats.avg_eaf3_avail),b:"≥ 90%",g:gradeOf(stats.avg_eaf3_avail),rv:stats.avg_eaf3_avail,rt:[90,75],n:"EAF-III uptime"},
                    {p:"NOF (New Oxygen Furnace) OEE %",s:"AVAIL-Yr25",v:pct(stats.avg_oee_nof),b:"≥ 75%",g:gradeOf(stats.avg_oee_nof,80,70,60),rv:stats.avg_oee_nof,rt:[80,70],n:"Overall Equipment Effectiveness"},
                    {p:"EAF-2 OEE %",s:"AVAIL-Yr25",v:pct(stats.avg_oee_eaf2),b:"≥ 75%",g:gradeOf(stats.avg_oee_eaf2,80,70,60),rv:stats.avg_oee_eaf2,rt:[80,70],n:""},
                    {p:"EAF-3 OEE %",s:"AVAIL-Yr25",v:pct(stats.avg_oee_eaf3),b:"≥ 75%",g:gradeOf(stats.avg_oee_eaf3,80,70,60),rv:stats.avg_oee_eaf3,rt:[80,70],n:""},
                    {p:"SMS Total OEE %",s:"AVAIL-Yr25",v:pct(stats.avg_oee_smsc),b:"≥ 75%",g:gradeOf(stats.avg_oee_smsc,80,70,60),rv:stats.avg_oee_smsc,rt:[80,70],n:"SMS Total OEE"},
                    {p:"Average FTD Quality %",s:"AVAIL-Yr25",v:pct(stats.avg_ftd),b:"≥ 90%",g:gradeOf(stats.avg_ftd),rv:stats.avg_ftd,rt:[90,80],n:"First Time Delivery quality"},
                    {p:"EAF-2 Avg Energy KwH/T",s:"Energy-Yr25",v:`${stats.avg_eaf2_energy?.toFixed(1)||"–"} KwH/T`,b:"< 500",g:stats.avg_eaf2_energy?stats.avg_eaf2_energy<500?"A":stats.avg_eaf2_energy<520?"B":"C":"–",rv:stats.avg_eaf2_energy?600-stats.avg_eaf2_energy:null,rt:[100,80],n:"Lower = better efficiency"},
                    {p:"EAF-3 Avg Energy KwH/T",s:"Energy-Yr25",v:`${stats.avg_eaf3_energy?.toFixed(1)||"–"} KwH/T`,b:"< 520",g:stats.avg_eaf3_energy?stats.avg_eaf3_energy<520?"A":stats.avg_eaf3_energy<540?"B":"C":"–",rv:stats.avg_eaf3_energy?640-stats.avg_eaf3_energy:null,rt:[100,80],n:""},
                    {p:"SMS Total Avg Energy KwH/T",s:"Energy-Yr25",v:`${stats.avg_smsc_energy?.toFixed(1)||"–"} KwH/T`,b:"< 430",g:stats.avg_smsc_energy?stats.avg_smsc_energy<430?"A":stats.avg_smsc_energy<450?"B":"C":"–",rv:stats.avg_smsc_energy?530-stats.avg_smsc_energy:null,rt:[100,80],n:"SMS Total SMS Total energy"},
                    {p:"Electrode Consumption Kg/T",s:"Energy-Yr25",v:`${stats.avg_elec_eaf?.toFixed(2)||"–"} Kg/T`,b:"< 1.2 Kg/T",g:stats.avg_elec_eaf?stats.avg_elec_eaf<1.2?"A":stats.avg_elec_eaf<1.4?"B":"C":"–",rv:stats.avg_elec_eaf?2-stats.avg_elec_eaf:null,rt:[0.8,0.6],n:"EAF electrode"},
                    {p:"Slab Caster Avg Availability",s:"Slab-Yr25",v:pct(stats.avg_slab_avail),b:"≥ 85%",g:gradeOf(stats.avg_slab_avail,90,85,75),rv:stats.avg_slab_avail,rt:[90,80],n:"Slab caster uptime"},
                    {p:"Total Slab Production MT",s:"Slab-Yr25",v:fmt(stats.total_slab_prod),b:"–",g:"–",rv:null,rt:[100,90],n:`${slab.length} days total`},
                    {p:"NOF (New Oxygen Furnace) Yield %",s:"Charge Mix-Yr25",v:pct(stats.avg_yield_nof),b:"≥ 85%",g:gradeOf(stats.avg_yield_nof,88,85,80),rv:stats.avg_yield_nof,rt:[88,85],n:"Metallurgical yield"},
                    {p:"EAF-2 Yield % (CHG/PRD)",s:"Charge Mix-Yr25",v:pct(stats.avg_yield_eaf2),b:"≥ 85%",g:gradeOf(stats.avg_yield_eaf2,88,85,80),rv:stats.avg_yield_eaf2,rt:[88,85],n:""},
                    {p:"EAF-3 Yield % (CHG/PRD)",s:"Charge Mix-Yr25",v:pct(stats.avg_yield_eaf3),b:"≥ 85%",g:gradeOf(stats.avg_yield_eaf3,88,85,80),rv:stats.avg_yield_eaf3,rt:[88,85],n:""},
                    {p:"SMS Total Yield %",s:"Charge Mix-Yr25",v:pct(stats.avg_yield_smsc),b:"≥ 85%",g:gradeOf(stats.avg_yield_smsc,88,85,80),rv:stats.avg_yield_smsc,rt:[88,85],n:""},
                    {p:"NOF (New Oxygen Furnace) HM % in Charge",s:"Charge Mix-Yr25",v:pct(stats.avg_nof_hm,1),b:"~80–85%",g:"–",rv:stats.avg_nof_hm,rt:[82,75],n:"Hot Metal proportion"},
                    {p:"EAF-3 HM % in Charge",s:"Charge Mix-Yr25",v:pct(stats.avg_eaf3_hm,1),b:"~50–60%",g:"–",rv:stats.avg_eaf3_hm,rt:[60,50],n:""},
                  ].filter(row=>!search||row.p.toLowerCase().includes(search.toLowerCase())).map((row,i)=>{
                    const gc=row.g==="A"?T.green:row.g==="B"?T.amber:row.g==="C"?T.orange:row.g==="D"?T.red:T.muted;
                    const rc=row.rv!=null?(row.rv>=row.rt[0]?T.green:row.rv>=row.rt[1]?T.amber:T.red):null;
                    return (
                      <tr key={i} style={{background:i%2===0?T.card:T.card2,borderBottom:`1px solid ${T.border}`}}>
                        <td style={{padding:"9px 12px",color:T.muted,fontFamily:"monospace",textAlign:"center"}}>{i+1}</td>
                        <td style={{padding:"9px 12px",color:T.text,fontWeight:600}}>{row.p}</td>
                        <td style={{padding:"9px 12px",textAlign:"center"}}><span style={{background:`${T.blue}15`,color:T.blue,borderRadius:4,padding:"2px 8px",fontSize:10}}>{row.s}</span></td>
                        <td style={{padding:"9px 12px",textAlign:"center",color:T.orange,fontFamily:"monospace",fontWeight:700,fontSize:13}}>{row.v}</td>
                        <td style={{padding:"9px 12px",textAlign:"center",color:T.muted,fontSize:11}}>{row.b}</td>
                        <td style={{padding:"9px 12px",textAlign:"center"}}><span style={{background:`${gc}20`,color:gc,borderRadius:20,padding:"3px 12px",fontWeight:800,fontSize:12}}>{row.g}</span></td>
                        <td style={{padding:"9px 12px",textAlign:"center"}}>
                          {rc ? <span style={{background:`${rc}20`,color:rc,borderRadius:5,padding:"3px 12px",fontWeight:800,fontSize:11}}>{rc===T.green?"🟢 GREEN":rc===T.amber?"🟡 AMBER":"🔴 RED"}</span> : <span style={{color:T.muted}}>–</span>}
                        </td>
                        <td style={{padding:"9px 12px",color:T.sub,fontSize:11}}>{row.n}</td>
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>
          </div>
        )}

      </div>

      {/* DRILL-DOWN MODAL */}
      {drillDay!=null && (()=>{
        const a = avail.find(r=>r.day===drillDay);
        const e = energy.find(r=>r.day===drillDay);
        const c = caster.find(r=>r.day===drillDay);
        const ch = charge.find(r=>r.day===drillDay);
        if(!a) return null;
        const ac=(v,g=90,w=75)=>{const x=nv(v);return x>=g?T.green:x>=w?T.amber:T.red;};
        const Row=({l,v,c1})=>(
          <div style={{display:"flex",justifyContent:"space-between",padding:"5px 0",borderBottom:`1px solid ${T.border}`}}>
            <span style={{fontSize:11,color:T.muted}}>{l}</span>
            <span style={{fontSize:12,fontWeight:700,color:c1||T.text,fontFamily:"monospace"}}>{v}</span>
          </div>
        );
        return (
          <div onClick={()=>setDrillDay(null)} style={{position:"fixed",inset:0,background:"rgba(0,0,0,0.6)",display:"flex",alignItems:"center",justifyContent:"center",zIndex:200}}>
            <div onClick={e2=>e2.stopPropagation()} style={{background:T.card,border:`1px solid ${T.border2}`,borderRadius:14,padding:24,width:560,maxHeight:"85vh",overflowY:"auto",boxShadow:"0 20px 60px rgba(0,0,0,0.6)"}}>
              <div style={{display:"flex",justifyContent:"space-between",alignItems:"center",marginBottom:14}}>
                <div style={{fontSize:16,fontWeight:900,color:T.orange}}>📅 Day {drillDay} — Detailed Snapshot</div>
                <button onClick={()=>setDrillDay(null)} style={{background:T.border,border:"none",borderRadius:6,color:T.sub,cursor:"pointer",padding:"4px 10px",fontSize:13}}>✕</button>
              </div>
              <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:18}}>
                <div>
                  <div style={{fontSize:11,fontWeight:800,color:T.green,marginBottom:6}}>🔧 Availability & OEE</div>
                  <Row l="NOF Availability" v={pct(a.nof_avail)} c1={ac(a.nof_avail)} />
                  <Row l="EAF-2 Availability" v={pct(a.eaf2_avail)} c1={ac(a.eaf2_avail)} />
                  <Row l="EAF-3 Availability" v={pct(a.eaf3_avail)} c1={ac(a.eaf3_avail)} />
                  <Row l="NOF OEE" v={pct(a.oee_nof)} />
                  <Row l="EAF-2 OEE" v={pct(a.oee_eaf2)} />
                  <Row l="EAF-3 OEE" v={pct(a.oee_eaf3)} />
                  <Row l="SMS Total OEE" v={pct(a.oee_smsc)} c1={T.orange} />
                  <Row l="FTD Quality" v={pct(a.ftd)} c1={ac(a.ftd)} />
                  <Row l="FTR" v={fmt(a.ftr)} />
                </div>
                <div>
                  <div style={{fontSize:11,fontWeight:800,color:T.amber,marginBottom:6}}>⚡ Energy & Charge</div>
                  <Row l="EAF-2 Energy KwH/T" v={e?.eaf2_tot?.toFixed(1)||"–"} />
                  <Row l="NOF Energy KwH/T" v={e?.nof_tot?.toFixed(1)||"–"} />
                  <Row l="EAF-3 Energy KwH/T" v={e?.eaf3_tot?.toFixed(1)||"–"} />
                  <Row l="SMS Total Energy KwH/T" v={e?.smsc_tot?.toFixed(1)||"–"} c1={T.green} />
                  <Row l="Electrode Kg/T" v={e?.elec_eaf?.toFixed(2)||"–"} />
                  <Row l="NOF HM%" v={pct(ch?.nof_hm)} />
                  <Row l="EAF-2 HM%" v={pct(ch?.eaf2_hm)} />
                  <Row l="EAF-3 HM%" v={pct(ch?.eaf3_hm)} />
                  <Row l="SMS Total Yield%" v={pct(ch?.yield_smsc)} c1={T.green} />
                </div>
              </div>
              {c && (
                <div style={{marginTop:14}}>
                  <div style={{fontSize:11,fontWeight:800,color:T.purple,marginBottom:6}}>🔩 Caster Production (MT)</div>
                  <div style={{display:"grid",gridTemplateColumns:"repeat(4,1fr)",gap:8}}>
                    {[["SMS-2 Total",c.prod_sms2],["SMS-3 Total",c.prod_sms3],["Combi BLM",c.cc_blm],["Slab",c.cc_slb],["Billet RND",c.bc_rnd],["SMS-3 BLT",c.sms3_bc_blt]].map(([l,v],i)=>(
                      <div key={i} style={{background:"#060E1A",borderRadius:6,padding:"6px 8px",textAlign:"center"}}>
                        <div style={{fontSize:8,color:T.muted,textTransform:"uppercase"}}>{l}</div>
                        <div style={{fontSize:13,fontWeight:800,color:T.text,fontFamily:"monospace"}}>{v!=null?fmt(v):"–"}</div>
                      </div>
                    ))}
                  </div>
                </div>
              )}
            </div>
          </div>
        );
      })()}

      {/* FOOTER */}
      <div className="no-print" style={{padding:"16px 24px",borderTop:`1px solid ${T.border}`,marginTop:20,display:"flex",justifyContent:"space-between",alignItems:"center",flexWrap:"wrap",gap:8}}>
        <div style={{fontSize:10,color:T.muted}}>
          SMS PRODUCTION (Raigarh) MIS · Jindal Steel & Power Ltd. · FY 2025-26 · Generated {nowStr()}
        </div>
        <div style={{fontSize:10,color:T.muted}}>
          Source: {fileName} · {alerts.length>0 ? <span style={{color:T.red,fontWeight:700}}>{alerts.length} alert(s) flagged — review before sharing</span> : <span style={{color:T.green,fontWeight:700}}>No threshold breaches detected</span>}
        </div>
      </div>
    </div>
  );
}

export default function App() {
  const [data,setData]=useState(null);
  const [fileName,setFileName]=useState("");
  const handleLoad=useCallback((parsed,name)=>{setData(parsed);setFileName(name);},[]);
  if(!data) return <UploadScreen onLoad={handleLoad} />;
  return <DashboardMain data={data} fileName={fileName} onReset={()=>setData(null)} />;
}
