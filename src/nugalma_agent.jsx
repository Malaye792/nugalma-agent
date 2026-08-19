import { useState, useRef, useEffect, useCallback } from "react";
import * as XLSX from "xlsx";

// ─── DONNÉES DE BASE ──────────────────────────────────────────────────────────
const BASE = {
  solde_base: 328620, enc_base: 430420, dec_base: 101800, credit_diallo: 114160,
  cotisations: {
    novembre: { label:"Novembre 2025", total:200000, membres:[
      {nom:"MR ALHASSINE SALL",m:20000},{nom:"MME DIAGUA SAMBE",m:25000},{nom:"MR SALIOU THIAM",m:25000},
      {nom:"MR AZIZ DIALLO",m:25000},{nom:"MME FATOU BINTOU DIAKHATE",m:25000},{nom:"MR MAMADOU LAYE MBAYE",m:25000},
      {nom:"MME ADAMA SOW",m:25000},{nom:"MME NDEYE FATY GUEYE",m:15000},{nom:"MME MARIAMA DIALLO (YAMA)",m:15000}]},
    decembre: { label:"Décembre 2025", total:200000, membres:[
      {nom:"MR ALHASSINE SALL",m:20000},{nom:"MME DIAGUA SAMBE",m:25000},{nom:"MR SALIOU THIAM",m:25000},
      {nom:"MR MAMADOU LAYE MBAYE",m:25000},{nom:"MME ADAMA SOW",m:25000},{nom:"MME FATOU BINTOU DIAKHATE",m:25000},
      {nom:"MME MARIAMA DIALLO (YAMA)",m:15000},{nom:"MME NDEYE FATY GUEYE",m:15000},{nom:"MR AZIZ DIALLO",m:25000}]},
    avril: { label:"Avril 2026", total:40000, membres:[
      {nom:"ADAMA SOW",m:5000},{nom:"DIAGUA SAMBE",m:5000},{nom:"MR SALIOU THIAM",m:5000},
      {nom:"MME MAME FATY GUEYE",m:5000},{nom:"MR SALL ALHASSINE",m:5000},{nom:"MR MAMADOU LAYE MBAYE",m:5000},
      {nom:"MR AZIZ DIALLO",m:5000},{nom:"MME FATOU BINTOU DIAKHATE",m:5000}]},
  },
  ventes: [
    {id:1,date:"11/04/2026",client:"MR SY",operation:"OM Mr Mbaye",montant:10130,source:"base"},
    {id:2,date:"13/04/2026",client:"MR SY",operation:"WAVE",montant:10290,source:"base"},
  ],
  depenses: [
    {id:1,date:"18/02/2026",designation:"Wave-Keyzen Mr Thiam",operation:"Campagne Pub",montant:25500,categorie:"Marketing",source:"base"},
    {id:2,date:"05/03/2026",designation:"Wave-Keyzen Mr Thiam",operation:"Campagne Pub",montant:25000,categorie:"Marketing",source:"base"},
    {id:3,date:"09/03/2026",designation:"Wave Mme Diakhate",operation:"Achat légumes",montant:7800,categorie:"Achats",source:"base"},
    {id:4,date:"11/03/2026",designation:"Wave Mme Mame Faty Gueye",operation:"Emballage",montant:15000,categorie:"Emballage",source:"base"},
    {id:5,date:"11/03/2026",designation:"Wave Mr Laye Mbaye",operation:"Logistique",montant:1500,categorie:"Logistique",source:"base"},
    {id:6,date:"12/03/2026",designation:"Wave-Keyzen Mr Thiam",operation:"Campagne Pub",montant:25000,categorie:"Marketing",source:"base"},
    {id:7,date:"13/03/2026",designation:"Wave Mr Laye Mbaye",operation:"Logistique",montant:1000,categorie:"Logistique",source:"base"},
    {id:8,date:"14/03/2026",designation:"Wave Mariama",operation:"SIM commercial",montant:1000,categorie:"Autres",source:"base"},
  ],
  depenses_app: [
    {poste:"Publication Apple Store",montant:76300,detail:"109 CHF/an"},
    {poste:"Publication Google Play Store",montant:14000,detail:"25 USD/an"},
    {poste:"Nom de domaine",montant:6260,detail:"11,18 USD/an"},
    {poste:"Site web",montant:14000,detail:"25 USD unique puis 5 USD/mois"},
    {poste:"Base de données",montant:0,detail:"Gratuit (25 USD/mois plus tard)"},
    {poste:"Outils création app",montant:33600,detail:"20 USD/mois (oct-déc)"},
  ],
};

// ─── CONSTANTES CALCULÉES ────────────────────────────────────────────────────
const BASE_VENTES_TOTAL = BASE.ventes.reduce((s,v)=>s+v.montant,0);  // 20 420
const BASE_DEP_TOTAL    = BASE.depenses.reduce((s,d)=>s+d.montant,0); // 101 800
const ENC_EXTRA         = BASE.enc_base - BASE_VENTES_TOTAL;          // 410 000 (cotisations + solde initial hors ventes)

const CATEGORIES = ["Marketing","Achats","Emballage","Logistique","Salaires","Loyer","Transport","Application","Cotisation","Autres"];
const BUDGETS    = {Marketing:80000,Achats:30000,Emballage:20000,Logistique:5000};
const CAT_ICONS  = {Marketing:"📣",Achats:"🛒",Emballage:"📦",Logistique:"🚚",Salaires:"👤",Loyer:"🏠",Transport:"🚗",Application:"📱",Cotisation:"👥",Autres:"📌"};
const CAT_COLORS = {Marketing:"#f59e0b",Achats:"#3b82f6",Emballage:"#8b5cf6",Logistique:"#10b981",Salaires:"#ef4444",Loyer:"#6366f1",Transport:"#0ea5e9",Application:"#ec4899",Cotisation:"#14b8a6",Autres:"#6b7280"};

const TEMPLATES_DEP = [
  {label:"Campagne Pub",designation:"Wave-Keyzen Mr Thiam",operation:"Campagne Pub",categorie:"Marketing"},
  {label:"Achat légumes",designation:"Wave Mme Diakhate",operation:"Achat légumes",categorie:"Achats"},
  {label:"Emballage",designation:"Wave Mme Mame Faty Gueye",operation:"Emballage",categorie:"Emballage"},
  {label:"Logistique",designation:"Wave Mr Laye Mbaye",operation:"Logistique",categorie:"Logistique"},
];

const LS_KEY = "nugalma_bio_v2";

// ─── PERSISTANCE ─────────────────────────────────────────────────────────────
function loadFromLS() {
  try {
    const raw = localStorage.getItem(LS_KEY);
    if (!raw) return null;
    return JSON.parse(raw);
  } catch { return null; }
}
function saveToLS(data) {
  try { localStorage.setItem(LS_KEY, JSON.stringify({...data, savedAt: new Date().toISOString()})); } catch {}
}

// ─── HELPERS ─────────────────────────────────────────────────────────────────
const fmt    = n => new Intl.NumberFormat("fr-FR").format(Math.round(n||0))+" FCFA";
const fmtN   = n => new Intl.NumberFormat("fr-FR").format(Math.round(n||0));
const today  = () => new Date().toLocaleDateString("fr-FR");
const now    = () => new Date().toLocaleString("fr-FR");
const uid    = () => Date.now()+Math.floor(Math.random()*9999);
const parseDate = s => { if(!s) return null; const p=s.split("/"); return p.length===3?new Date(p[2],p[1]-1,p[0]):null; };

// ─── MOTEUR D'IMPORT EXCEL ────────────────────────────────────────────────────
function parseExcelFile(file) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        const wb = XLSX.read(e.target.result, { type: "binary", cellDates: true });
        const result = { depenses: [], ventes: [], cotisations: [], solde: null, periode: "", sheets: [] };
        wb.SheetNames.forEach(sheetName => {
          const ws = wb.Sheets[sheetName];
          const rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: "" });
          result.sheets.push(sheetName);
          if (rows.length < 2) return;
          let headerRow = -1, headers = [];
          for (let i = 0; i < Math.min(10, rows.length); i++) {
            const row = rows[i].map(c => String(c||"").toLowerCase().trim());
            const score = row.filter(c =>
              c.includes("date")||c.includes("mont")||c.includes("client")||
              c.includes("désign")||c.includes("design")||c.includes("opérat")||
              c.includes("operat")||c.includes("membre")||c.includes("cotis")||
              c.includes("encaiss")||c.includes("décaiss")||c.includes("solde")
            ).length;
            if (score >= 2) { headerRow = i; headers = row; break; }
          }
          const col = (keywords) => { for (const kw of keywords) { const idx = headers.findIndex(h => h.includes(kw)); if (idx !== -1) return idx; } return -1; };
          const iDate=col(["date"]),iMontant=col(["mont"]),iClient=col(["client","bénéf","benefic","membre","nom"]),
                iOp=col(["opérat","operat","natur","libel","désign","design"]),iDesig=col(["désign","design","bénéfic","benefic","wave","via"]),
                iEnc=col(["encaiss"]),iDec=col(["décaiss","decaiss"]),iSolde=col(["solde"]),iCat=col(["catégor","categor","type"]);
          const nameL = sheetName.toLowerCase();
          const isDepSheet=nameL.includes("dép")||nameL.includes("dep")||nameL.includes("décaiss")||nameL.includes("charge");
          const isVenteSheet=nameL.includes("vente")||nameL.includes("encaiss")||nameL.includes("recette");
          const isCotSheet=nameL.includes("cotis")||nameL.includes("membre");
          const isTresoSheet=nameL.includes("tréso")||nameL.includes("treso")||nameL.includes("synthèse")||nameL.includes("synthes")||nameL.includes("journal");
          if (headerRow === -1) return;
          for (let i = headerRow + 1; i < rows.length; i++) {
            const row = rows[i];
            if (row.every(c => !c)) continue;
            let dateVal = iDate >= 0 ? row[iDate] : "";
            if (dateVal instanceof Date) dateVal = dateVal.toLocaleDateString("fr-FR");
            else if (dateVal) dateVal = String(dateVal).trim();
            const getMt = idx => { if(idx<0)return 0;const v=row[idx];if(!v)return 0;const n=parseFloat(String(v).replace(/[\s,]/g,"").replace(",","."));return isNaN(n)?0:Math.abs(n); };
            const montant=getMt(iMontant),enc=getMt(iEnc),dec=getMt(iDec),solde=getMt(iSolde);
            const clientVal=iClient>=0?String(row[iClient]||"").trim():"";
            const opVal=iOp>=0?String(row[iOp]||"").trim():"";
            const desigVal=iDesig>=0?String(row[iDesig]||"").trim():opVal;
            const catVal=iCat>=0?String(row[iCat]||"").trim():"";
            if (!dateVal && !montant && !enc && !dec) continue;
            if (isTresoSheet||(!isDepSheet&&!isVenteSheet&&!isCotSheet)) {
              if (enc>0) result.ventes.push({id:uid(),date:dateVal||today(),client:clientVal||desigVal||"—",operation:opVal||"Encaissement",montant:enc,source:sheetName});
              if (dec>0) result.depenses.push({id:uid(),date:dateVal||today(),designation:desigVal||clientVal||"—",operation:opVal||"Dépense",montant:dec,categorie:catVal||detectCat(opVal+" "+desigVal),source:sheetName});
              if (solde>0) result.solde = solde;
            } else if (isDepSheet) {
              const mt=montant||dec;
              if(mt>0) result.depenses.push({id:uid(),date:dateVal||today(),designation:desigVal||clientVal||"—",operation:opVal||"Dépense",montant:mt,categorie:catVal||detectCat(opVal+" "+desigVal),source:sheetName});
            } else if (isVenteSheet) {
              const mt=montant||enc;
              if(mt>0) result.ventes.push({id:uid(),date:dateVal||today(),client:clientVal||desigVal||"—",operation:opVal||"Vente",montant:mt,source:sheetName});
            } else if (isCotSheet) {
              const mt=montant||enc;
              if(clientVal&&mt>0) result.cotisations.push({nom:clientVal,montant:mt,date:dateVal,source:sheetName});
            }
          }
        });
        const fp = r => `${r.date}|${r.montant}|${(r.designation||r.client||"").slice(0,15)}`;
        result.depenses = dedup(result.depenses, fp);
        result.ventes   = dedup(result.ventes,   fp);
        resolve(result);
      } catch(err) { reject(err); }
    };
    reader.onerror = () => reject(new Error("Lecture du fichier impossible"));
    reader.readAsBinaryString(file);
  });
}

function dedup(arr, fp) {
  const seen = new Set();
  return arr.filter(r => { const k = fp(r); if (seen.has(k)) return false; seen.add(k); return true; });
}

function detectCat(text) {
  const t = (text||"").toLowerCase();
  if (t.includes("pub")||t.includes("market")||t.includes("keyzen")||t.includes("campagne")) return "Marketing";
  if (t.includes("emball")||t.includes("sachet")||t.includes("boite"))                       return "Emballage";
  if (t.includes("légume")||t.includes("legume")||t.includes("achat")||t.includes("stock"))  return "Achats";
  if (t.includes("logist")||t.includes("livrai")||t.includes("transport"))                    return "Logistique";
  if (t.includes("salaire")||t.includes("paiement")||t.includes("emploi"))                    return "Salaires";
  if (t.includes("loyer")||t.includes("bail")||t.includes("local"))                           return "Loyer";
  if (t.includes("sim")||t.includes("appli")||t.includes("domain")||t.includes("héberg"))     return "Application";
  if (t.includes("cotis")||t.includes("membre"))                                               return "Cotisation";
  return "Autres";
}

// ─── EXPORT EXCEL ─────────────────────────────────────────────────────────────
function exportExcel({ventes,depenses,solde,encaissements,decaissements,periode,cotisations}){
  const wb = XLSX.utils.book_new();
  const mk = (rows,cols) => { const ws=XLSX.utils.aoa_to_sheet(rows); if(cols) ws["!cols"]=cols; return ws; };
  const tv=ventes.reduce((s,v)=>s+v.montant,0);
  const td=depenses.reduce((s,d)=>s+d.montant,0);
  const tc=Object.values(cotisations).reduce((s,c)=>s+c.total,0);
  XLSX.utils.book_append_sheet(wb,mk([
    ["NUGALMA BIO — SYNTHÈSE"],[" Période :",periode||"Cumulé"],["Généré le :",now()],[""],
    ["Indicateur","Montant FCFA"],
    ["Solde actuel",solde],["Encaissements",encaissements],["Décaissements",td],
    ["Ventes",tv],["Cotisations",tc],["Crédit App",BASE.credit_diallo],
  ],[{wch:28},{wch:20}]),"Synthèse");
  XLSX.utils.book_append_sheet(wb,mk([
    ["Date","Désignation","Opération","Catégorie","Montant FCFA","Source"],
    ...depenses.map(d=>[d.date,d.designation,d.operation,d.categorie||"—",d.montant,d.source||"manuel"]),
    ["","","","TOTAL",td,""],
  ],[{wch:13},{wch:28},{wch:22},{wch:14},{wch:15},{wch:12}]),"Dépenses");
  XLSX.utils.book_append_sheet(wb,mk([
    ["Date","Client","Opération","Montant FCFA","Source"],
    ...ventes.map(v=>[v.date,v.client,v.operation,v.montant,v.source||"manuel"]),
    ["","","TOTAL",tv,""],
  ],[{wch:13},{wch:24},{wch:22},{wch:15},{wch:12}]),"Ventes");
  const cotRows=[["Période","Membre","Montant FCFA"]];
  Object.values(cotisations).forEach(c=>{
    c.membres.forEach(m=>cotRows.push([c.label,m.nom,m.m]));
    cotRows.push(["",`SOUS-TOTAL ${c.label}`,c.total],[""]);
  });
  cotRows.push(["","TOTAL",tc]);
  XLSX.utils.book_append_sheet(wb,mk(cotRows,[{wch:18},{wch:34},{wch:15}]),"Cotisations");
  XLSX.utils.book_append_sheet(wb,mk([
    ["Poste","Montant FCFA","Détail"],
    ...BASE.depenses_app.map(d=>[d.poste,d.montant,d.detail]),
    ["TOTAL APP",BASE.credit_diallo,""],
  ],[{wch:30},{wch:16},{wch:36}]),"App Mobile");
  const byCat={};depenses.forEach(d=>{const c=d.categorie||"Autres";byCat[c]=(byCat[c]||0)+d.montant;});
  XLSX.utils.book_append_sheet(wb,mk([
    ["Catégorie","Total FCFA","Budget FCFA","Statut"],
    ...Object.entries(byCat).map(([c,v])=>[c,v,BUDGETS[c]||"—",BUDGETS[c]?v>BUDGETS[c]?"⚠️ Dépassé":"✅ OK":"—"]),
  ],[{wch:18},{wch:14},{wch:14},{wch:12}]),"Par Catégorie");
  XLSX.writeFile(wb,`NugalmaBio_${(periode||"rapport").replace(/\s/g,"_")}_${new Date().toISOString().slice(0,10)}.xlsx`);
}

// ─── EXPORT PDF ───────────────────────────────────────────────────────────────
function exportPDF({ventes,depenses,solde,encaissements,decaissements,periode,cotisations}){
  const tv=ventes.reduce((s,v)=>s+v.montant,0);
  const td=depenses.reduce((s,d)=>s+d.montant,0);
  const tc=Object.values(cotisations).reduce((s,c)=>s+c.total,0);
  const byCat={};depenses.forEach(d=>{const c=d.categorie||"Autres";byCat[c]=(byCat[c]||0)+d.montant;});
  const alertes=Object.entries(byCat).filter(([c])=>BUDGETS[c]&&byCat[c]>BUDGETS[c]);
  const html=`<!DOCTYPE html><html lang="fr"><head><meta charset="UTF-8">
<title>Nugalma Bio — Rapport</title>
<style>
*{box-sizing:border-box}body{font-family:Arial,sans-serif;margin:0;padding:20px;color:#111;font-size:12px}
.hd{background:linear-gradient(135deg,#14532d,#15803d);color:white;padding:16px 20px;border-radius:8px;margin-bottom:16px;display:flex;justify-content:space-between;align-items:flex-end}
.hd h1{margin:0 0 2px;font-size:20px}.hd .sub{opacity:.8;font-size:11px}.meta{text-align:right;font-size:10px;opacity:.85;line-height:1.7}
.kgrid{display:grid;grid-template-columns:repeat(3,1fr);gap:10px;margin-bottom:16px}
.kpi{border-radius:8px;padding:10px 12px;border:1px solid #e5e7eb}
.kpi-l{font-size:9px;font-weight:700;text-transform:uppercase;letter-spacing:.05em;margin-bottom:3px}
.kpi-v{font-size:14px;font-weight:700}
.g{background:#f0fdf4}.g .kpi-l{color:#16a34a}.g .kpi-v{color:#14532d}
.b{background:#eff6ff}.b .kpi-l{color:#1d4ed8}.b .kpi-v{color:#1e40af}
.r{background:#fef2f2}.r .kpi-l{color:#dc2626}.r .kpi-v{color:#991b1b}
.p{background:#f5f3ff}.p .kpi-l{color:#7c3aed}.p .kpi-v{color:#5b21b6}
.a{background:#fffbeb}.a .kpi-l{color:#d97706}.a .kpi-v{color:#92400e}
.s{background:#f8fafc}.s .kpi-l{color:#475569}.s .kpi-v{color:#1e293b}
h2{font-size:11px;color:#166534;text-transform:uppercase;letter-spacing:.06em;border-left:4px solid #166534;padding-left:8px;margin:16px 0 8px}
table{width:100%;border-collapse:collapse;margin-bottom:14px;font-size:11px}
th{background:#166534;color:white;padding:5px 8px;text-align:left;font-size:10px;text-transform:uppercase;letter-spacing:.04em}
td{padding:4px 8px;border-bottom:1px solid #f3f4f6}tr:nth-child(even){background:#f9fafb}
.tt{font-weight:700;background:#f0fdf4!important}.al{background:#fffbeb;border:1px solid #fde68a;border-radius:6px;padding:7px 12px;margin-bottom:10px;font-size:11px;color:#92400e}
.ft{margin-top:20px;padding-top:8px;border-top:1px solid #e5e7eb;text-align:center;font-size:9px;color:#9ca3af}
@media print{body{padding:8px}}
</style></head><body>
<div class="hd"><div><div style="font-size:22px;margin-bottom:3px">🌿</div><h1>NUGALMA BIO</h1><div class="sub">Rapport de Trésorerie${periode?" — "+periode:""}</div></div>
<div class="meta">Généré le ${now()}<br>Période : ${periode||"Cumulé"}</div></div>
<div class="kgrid">
<div class="kpi g"><div class="kpi-l">Solde actuel</div><div class="kpi-v">${fmtN(solde)} FCFA</div></div>
<div class="kpi b"><div class="kpi-l">Encaissements</div><div class="kpi-v">${fmtN(encaissements)} FCFA</div></div>
<div class="kpi r"><div class="kpi-l">Décaissements</div><div class="kpi-v">${fmtN(td)} FCFA</div></div>
<div class="kpi a"><div class="kpi-l">Ventes</div><div class="kpi-v">${fmtN(tv)} FCFA</div></div>
<div class="kpi s"><div class="kpi-l">Cotisations</div><div class="kpi-v">${fmtN(tc)} FCFA</div></div>
<div class="kpi p"><div class="kpi-l">Crédit App</div><div class="kpi-v">${fmtN(BASE.credit_diallo)} FCFA</div></div>
</div>
${alertes.length>0?`<div class="al">⚠️ <strong>Alertes budget :</strong> ${alertes.map(([c,v])=>`${c} (${fmtN(v)} / ${fmtN(BUDGETS[c])} FCFA)`).join(" · ")}</div>`:""}
<h2>Ventes (${ventes.length})</h2>
<table><tr><th>Date</th><th>Client</th><th>Opération</th><th style="text-align:right">Montant</th><th>Source</th></tr>
${ventes.map(v=>`<tr><td>${v.date}</td><td>${v.client}</td><td>${v.operation}</td><td style="text-align:right;font-weight:600;color:#166534">+${fmtN(v.montant)}</td><td><span style="font-size:9px;color:#9ca3af">${v.source||"manuel"}</span></td></tr>`).join("")}
<tr class="tt"><td colspan="3">TOTAL VENTES</td><td style="text-align:right;color:#166534">${fmtN(tv)} FCFA</td><td></td></tr></table>
<h2>Dépenses (${depenses.length})</h2>
<table><tr><th>Date</th><th>Désignation</th><th>Catégorie</th><th>Opération</th><th style="text-align:right">Montant</th><th>Source</th></tr>
${depenses.map(d=>`<tr><td>${d.date}</td><td>${d.designation}</td><td>${d.categorie||"—"}</td><td>${d.operation}</td><td style="text-align:right;font-weight:600;color:#dc2626">-${fmtN(d.montant)}</td><td><span style="font-size:9px;color:#9ca3af">${d.source||"manuel"}</span></td></tr>`).join("")}
<tr class="tt"><td colspan="4">TOTAL DÉPENSES</td><td style="text-align:right;color:#dc2626">${fmtN(td)} FCFA</td><td></td></tr></table>
<h2>Répartition par catégorie</h2>
<table><tr><th>Catégorie</th><th style="text-align:right">Montant</th><th>Part</th><th>Budget</th><th>Statut</th></tr>
${Object.entries(byCat).sort((a,b)=>b[1]-a[1]).map(([c,v])=>{const b=BUDGETS[c];const p=td?Math.round(v/td*100):0;return`<tr><td>${c}</td><td style="text-align:right;font-weight:600">${fmtN(v)}</td><td>${p}%</td><td>${b?fmtN(b)+" FCFA":"—"}</td><td>${b?(v>b?'<span style="color:#dc2626;font-weight:700">⚠️ Dépassé</span>':'<span style="color:#166534">✅ OK</span>'):"—"}</td></tr>`;}).join("")}</table>
<h2>Cotisations membres</h2>
<table><tr><th>Période</th><th>Membre</th><th style="text-align:right">Montant</th></tr>
${Object.values(cotisations).flatMap(c=>[...c.membres.map(m=>`<tr><td>${c.label}</td><td>${m.nom}</td><td style="text-align:right">${fmtN(m.m)}</td></tr>`),`<tr class="tt"><td colspan="2">Sous-total ${c.label}</td><td style="text-align:right;color:#166534">${fmtN(c.total)} FCFA</td></tr>`]).join("")}
<tr style="background:#166534;color:white;font-weight:700"><td colspan="2">TOTAL COTISATIONS</td><td style="text-align:right">${fmtN(tc)} FCFA</td></tr></table>
<div class="ft">Document officiel Nugalma Bio · Généré le ${now()} · Confidentiel</div>
</body></html>`;
  const win=window.open("","_blank");
  if(!win){alert("Autorisez les popups pour générer le PDF.");return;}
  win.document.write(html);win.document.close();win.focus();setTimeout(()=>win.print(),700);
}

// ─── PARSE MARKDOWN ───────────────────────────────────────────────────────────
function md(text){
  return text
    .replace(/&/g,"&amp;").replace(/</g,"&lt;").replace(/>/g,"&gt;")
    .replace(/\*\*(.*?)\*\*/g,"<strong>$1</strong>").replace(/\*(.*?)\*/g,"<em>$1</em>")
    .replace(/^### (.+)$/gm,'<div style="font-weight:600;font-size:13px;margin:10px 0 4px;color:#166534">$1</div>')
    .replace(/^## (.+)$/gm,'<div style="font-weight:700;font-size:14px;margin:12px 0 6px">$1</div>')
    .replace(/^- (.+)$/gm,'<div style="display:flex;gap:5px;margin:2px 0"><span style="color:#16a34a">•</span><span>$1</span></div>')
    .replace(/\n\n/g,'<div style="height:8px"></div>').replace(/\n/g,"<br/>");
}

// ─── GRAPHIQUES SVG ───────────────────────────────────────────────────────────
function DonutChart({ data, size=140 }) {
  const total = data.reduce((s,d)=>s+d.value,0);
  if(!total) return <div style={{textAlign:"center",color:"#9ca3af",fontSize:12,padding:20}}>Aucune donnée</div>;
  let angle = -90;
  const cx=size/2, cy=size/2, r=size*0.38, ri=size*0.22;
  const slices = data.map(d => {
    const pct = d.value/total;
    const a1 = angle, a2 = angle + pct*360;
    angle = a2;
    const toRad = deg => deg*Math.PI/180;
    const x1=cx+r*Math.cos(toRad(a1)), y1=cy+r*Math.sin(toRad(a1));
    const x2=cx+r*Math.cos(toRad(a2)), y2=cy+r*Math.sin(toRad(a2));
    const xi1=cx+ri*Math.cos(toRad(a1)), yi1=cy+ri*Math.sin(toRad(a1));
    const xi2=cx+ri*Math.cos(toRad(a2)), yi2=cy+ri*Math.sin(toRad(a2));
    const large = pct>0.5?1:0;
    return { ...d, pct, path:`M ${x1} ${y1} A ${r} ${r} 0 ${large} 1 ${x2} ${y2} L ${xi2} ${yi2} A ${ri} ${ri} 0 ${large} 0 ${xi1} ${yi1} Z` };
  });
  return (
    <svg width={size} height={size} viewBox={`0 0 ${size} ${size}`}>
      {slices.map((s,i)=>(
        <path key={i} d={s.path} fill={s.color} opacity={0.9}>
          <title>{s.label}: {Math.round(s.pct*100)}%</title>
        </path>
      ))}
      <circle cx={cx} cy={cy} r={ri*0.9} fill="white"/>
      <text x={cx} y={cy-4} textAnchor="middle" fontSize={9} fontWeight="700" fill="#374151">{data.length}</text>
      <text x={cx} y={cy+8} textAnchor="middle" fontSize={7} fill="#9ca3af">CATÉG.</text>
    </svg>
  );
}

function BarChart({ data, dm }) {
  if(!data.length) return null;
  const max = Math.max(...data.map(d=>Math.max(d.enc||0,d.dec||0)),1);
  const w=280, h=100, pad=30, bw=Math.max(8,(w-pad*2)/data.length/2-2);
  return (
    <svg width="100%" viewBox={`0 0 ${w} ${h+20}`} style={{overflow:"visible"}}>
      {data.map((d,i)=>{
        const x = pad + i*(w-pad*2)/data.length;
        const hEnc = (d.enc/max)*(h-10);
        const hDec = (d.dec/max)*(h-10);
        return (
          <g key={i}>
            <rect x={x} y={h-hEnc} width={bw} height={hEnc} fill="#22c55e" rx={2} opacity={0.85}>
              <title>Entrées: {fmtN(d.enc)} FCFA</title>
            </rect>
            <rect x={x+bw+2} y={h-hDec} width={bw} height={hDec} fill="#ef4444" rx={2} opacity={0.85}>
              <title>Sorties: {fmtN(d.dec)} FCFA</title>
            </rect>
            <text x={x+bw} y={h+14} textAnchor="middle" fontSize={7} fill={dm?"#9ca3af":"#6b7280"}>{d.label}</text>
          </g>
        );
      })}
      <line x1={pad} y1={0} x2={pad} y2={h} stroke={dm?"#374151":"#e5e7eb"} strokeWidth={1}/>
      <line x1={pad} y1={h} x2={w-pad} y2={h} stroke={dm?"#374151":"#e5e7eb"} strokeWidth={1}/>
    </svg>
  );
}

// ─── UI ATOMS ─────────────────────────────────────────────────────────────────
function iSx(dm){ return {width:"100%",padding:"9px 12px",borderRadius:8,border:`1.5px solid ${dm?"#374151":"#e5e7eb"}`,fontSize:13,outline:"none",background:dm?"#1e293b":"white",color:dm?"#f1f5f9":"#111",boxSizing:"border-box"}; }
function Fld({label,children}){return <div style={{marginBottom:10}}><label style={{display:"block",fontSize:10,fontWeight:700,color:"#374151",textTransform:"uppercase",letterSpacing:".05em",marginBottom:4}}>{label}</label>{children}</div>;}
function Sec({title,children,dm}){return <div style={{marginBottom:16}}><div style={{fontWeight:700,fontSize:11,color:dm?"#4ade80":"#166534",textTransform:"uppercase",letterSpacing:".05em",borderLeft:"3px solid "+(dm?"#4ade80":"#166534"),paddingLeft:8,marginBottom:10}}>{title}</div>{children}</div>;}
function Chip({c,bg="#f3f4f6",children}){return <span style={{background:bg,color:c,fontSize:9,padding:"2px 6px",borderRadius:8,fontWeight:700}}>{children||c}</span>;}
function Toast({msg,color="#166534"}){return <div style={{background:color,color:"white",borderRadius:8,padding:"9px 14px",marginBottom:12,fontSize:13,fontWeight:600,textAlign:"center",animation:"slideDown .25s ease"}}>{msg}</div>;}

function KPI({label,value,color,dm,sub}){
  return (
    <div style={{background:dm?"rgba(255,255,255,.05)":"white",borderRadius:10,padding:"10px 12px",borderTop:`3px solid ${color}`,flex:1,minWidth:0,backdropFilter:"blur(8px)",boxShadow:dm?"none":"0 1px 4px rgba(0,0,0,.06)"}}>
      <div style={{fontSize:9,color:dm?"#94a3b8":"#6b7280",fontWeight:700,textTransform:"uppercase",letterSpacing:".06em",marginBottom:2}}>{label}</div>
      <div style={{fontSize:13,fontWeight:700,color:dm?"#f1f5f9":"#111",lineHeight:1.2}}>{value}</div>
      {sub&&<div style={{fontSize:9,color:dm?"#64748b":"#9ca3af",marginTop:2}}>{sub}</div>}
    </div>
  );
}

// ─── SCORE SANTÉ FINANCIÈRE ───────────────────────────────────────────────────
function calcHealthScore(solde, enc, dec, byCat, alertCount) {
  let score = 100;
  if(solde < 0) score -= 40;
  else if(solde < 50000) score -= 20;
  else if(solde < 100000) score -= 10;
  if(dec > enc*0.8) score -= 20;
  else if(dec > enc*0.6) score -= 10;
  score -= alertCount * 10;
  return Math.max(0, Math.min(100, score));
}

// ─── IA HORS-LIGNE ─────────────────────────────────────────────────────────────
function offlineAnswer(q, {solde, enc, dec, ventes, depenses, cotisations}) {
  const qt = q.toLowerCase();
  const td = depenses.reduce((s,d)=>s+d.montant,0);
  const tv = ventes.reduce((s,v)=>s+v.montant,0);
  const tc = Object.values(cotisations).reduce((s,c)=>s+c.total,0);
  const byCat={};depenses.forEach(d=>{const c=d.categorie||"Autres";byCat[c]=(byCat[c]||0)+d.montant;});
  const alertes=Object.entries(byCat).filter(([c])=>BUDGETS[c]&&byCat[c]>BUDGETS[c]);

  if(qt.includes("solde")||qt.includes("caisse")||qt.includes("combien")) {
    return `💰 **Solde actuel : ${fmt(solde)}**\n\n- Encaissements totaux : ${fmt(enc)}\n- Décaissements totaux : ${fmt(td)}\n\n${solde>0?"✅ La trésorerie est positive.":"⚠️ Attention : la trésorerie est négative !"}`;
  }
  if(qt.includes("dépense")||qt.includes("depense")||qt.includes("charge")) {
    const cats = Object.entries(byCat).sort((a,b)=>b[1]-a[1]).slice(0,4);
    return `💸 **Dépenses totales : ${fmt(td)}** (${depenses.length} transactions)\n\n**Top catégories :**\n${cats.map(([c,v])=>`- ${CAT_ICONS[c]||"📌"} ${c} : ${fmt(v)}`).join("\n")}`;
  }
  if(qt.includes("vente")||qt.includes("encaissement")||qt.includes("recette")) {
    return `🛒 **Ventes totales : ${fmt(tv)}** (${ventes.length} transactions)\n\n${ventes.slice(-3).map(v=>`- ${v.date} · ${v.client} : +${fmtN(v.montant)} FCFA`).join("\n")}`;
  }
  if(qt.includes("budget")||qt.includes("alerte")) {
    if(alertes.length===0) return "✅ **Tous les budgets sont respectés !** Aucun dépassement détecté.";
    return `⚠️ **${alertes.length} alerte(s) de budget :**\n${alertes.map(([c,v])=>`- **${c}** : ${fmt(v)} dépensé / budget ${fmt(BUDGETS[c])}`).join("\n")}`;
  }
  if(qt.includes("cotis")||qt.includes("membre")) {
    return `👥 **Cotisations membres : ${fmt(tc)}**\n\n${Object.values(cotisations).map(c=>`- ${c.label} : ${fmt(c.total)} (${c.membres.length} membres)`).join("\n")}`;
  }
  if(qt.includes("conseil")||qt.includes("recommand")) {
    const tips = [];
    if(alertes.length>0) tips.push(`⚠️ Réduire les dépenses **${alertes[0][0]}** (dépassement de ${fmt(alertes[0][1]-BUDGETS[alertes[0][0]])})`);
    if(tv<td) tips.push("📈 Les ventes sont inférieures aux dépenses — intensifier la prospection");
    if(tc>0) tips.push(`💪 Cotisations bien collectées : ${fmt(tc)}`);
    tips.push("📊 Exportez votre rapport mensuel pour un suivi précis");
    return `💡 **Conseils financiers pour Nugalma Bio :**\n\n${tips.map(t=>`- ${t}`).join("\n")}`;
  }
  if(qt.includes("résumé")||qt.includes("resume")||qt.includes("synthèse")) {
    return `🌿 **Synthèse Nugalma Bio**\n\n- 💰 Solde : **${fmt(solde)}**\n- 📥 Encaissements : ${fmt(enc)}\n- 📤 Décaissements : ${fmt(td)}\n- 🛒 Ventes : ${fmt(tv)} (${ventes.length} tx)\n- 👥 Cotisations : ${fmt(tc)}\n- ⚠️ Alertes : ${alertes.length}`;
  }
  return `🤖 **Mode hors-ligne actif**\n\nJe peux répondre à vos questions sur :\n- Solde et trésorerie\n- Dépenses et catégories\n- Ventes et encaissements\n- Alertes budget\n- Cotisations membres\n- Conseils financiers\n\n*Configurez une clé API Anthropic pour des réponses plus précises.*`;
}

// ─── TAB IMPORT ───────────────────────────────────────────────────────────────
function TabImport({onImport,historique,dm}){
  const [drag,setDrag]=useState(false);
  const [loading,setLoading]=useState(false);
  const [preview,setPreview]=useState(null);
  const [toast,setToast]=useState(null);
  const [periode,setPeriode]=useState("");
  const ref=useRef();
  const show=(msg,color)=>{setToast({msg,color});setTimeout(()=>setToast(null),4000);};
  const process=async(file)=>{
    if(!file) return;
    if(!file.name.match(/\.(xlsx|xls|csv)$/i)) return show("❌ Format non supporté. Utilisez .xlsx, .xls ou .csv","#dc2626");
    setLoading(true);setPreview(null);
    try{
      const result=await parseExcelFile(file);
      result.fichier=file.name;
      result.periode=periode||file.name.replace(/\.[^.]+$/,"");
      setPreview(result);
      show(`✅ Fichier analysé — ${result.depenses.length} dépenses, ${result.ventes.length} ventes détectées`);
    }catch(e){show("❌ Erreur : "+e.message,"#dc2626");}
    finally{setLoading(false);}
  };
  const handleDrop=e=>{e.preventDefault();setDrag(false);process(e.dataTransfer.files[0]);};
  const handleFile=e=>process(e.target.files[0]);
  const confirm=()=>{
    if(!preview)return;
    onImport(preview);
    setPreview(null);setPeriode("");
    show("🎉 Données importées et tableau de bord mis à jour !");
  };
  const bg = dm?"#0f172a":"#f8fafc";
  const cardBg = dm?"#1e293b":"white";
  const border = dm?"#334155":"#e5e7eb";
  return (
    <div style={{padding:"0 16px 24px"}}>
      {toast&&<Toast msg={toast.msg} color={toast.color}/>}
      <div style={{background:"linear-gradient(135deg,#1e3a5f,#1d4ed8)",borderRadius:12,padding:"16px",color:"white",marginBottom:14}}>
        <div style={{fontSize:20,marginBottom:4}}>📥</div>
        <div style={{fontWeight:700,fontSize:14,marginBottom:2}}>Import automatique Excel</div>
        <div style={{fontSize:11,opacity:.8}}>Glissez votre TRESORIE.xlsx — toutes les colonnes sont détectées automatiquement</div>
      </div>
      <div style={{marginBottom:10}}>
        <label style={{display:"block",fontSize:10,fontWeight:700,color:dm?"#94a3b8":"#374151",textTransform:"uppercase",letterSpacing:".05em",marginBottom:4}}>Période couverte (optionnel)</label>
        <input type="text" value={periode} onChange={e=>setPeriode(e.target.value)} style={iSx(dm)} placeholder="ex: Mai 2026, Q2 2026..."/>
      </div>
      <div onDragOver={e=>{e.preventDefault();setDrag(true);}} onDragLeave={()=>setDrag(false)} onDrop={handleDrop} onClick={()=>ref.current.click()}
        style={{border:`2px dashed ${drag?"#1d4ed8":"#bfdbfe"}`,borderRadius:12,padding:"30px 20px",textAlign:"center",cursor:"pointer",background:drag?"#eff6ff":bg,transition:"all .2s",marginBottom:14}}>
        <input ref={ref} type="file" accept=".xlsx,.xls,.csv" onChange={handleFile} style={{display:"none"}}/>
        {loading
          ? <><div style={{fontSize:30,marginBottom:8}}>⏳</div><div style={{fontWeight:600,color:"#1d4ed8"}}>Analyse en cours...</div></>
          : <><div style={{fontSize:36,marginBottom:8}}>📂</div>
              <div style={{fontWeight:700,fontSize:14,color:"#1d4ed8",marginBottom:4}}>Glissez votre fichier Excel ici</div>
              <div style={{fontSize:12,color:dm?"#94a3b8":"#6b7280"}}>ou cliquez pour sélectionner · .xlsx, .xls, .csv</div></>}
      </div>
      {preview&&<div style={{background:cardBg,borderRadius:12,border:`1.5px solid #bfdbfe`,padding:"14px",marginBottom:14}}>
        <div style={{fontWeight:700,fontSize:13,color:"#1d4ed8",marginBottom:10}}>📋 Aperçu — {preview.fichier}</div>
        <div style={{display:"grid",gridTemplateColumns:"repeat(3,1fr)",gap:8,marginBottom:12}}>
          {[{label:"Dépenses",val:preview.depenses.length+" lignes",color:"#dc2626",bg:"#fef2f2"},{label:"Ventes",val:preview.ventes.length+" lignes",color:"#166534",bg:"#f0fdf4"},{label:"Cotisations",val:preview.cotisations.length+" lignes",color:"#7c3aed",bg:"#f5f3ff"}].map(s=>(
            <div key={s.label} style={{background:s.bg,borderRadius:8,padding:"8px 10px"}}>
              <div style={{fontSize:9,color:s.color,fontWeight:700,marginBottom:2}}>{s.label}</div>
              <div style={{fontSize:14,fontWeight:700,color:s.color}}>{s.val}</div>
            </div>))}
        </div>
        <div style={{fontSize:11,color:dm?"#94a3b8":"#374151",marginBottom:8,fontWeight:600}}>Feuilles : {preview.sheets.join(", ")}</div>
        {preview.depenses.slice(0,3).map((d,i)=>(
          <div key={i} style={{display:"flex",justifyContent:"space-between",padding:"5px 8px",background:dm?"#0f172a":"#f9fafb",borderRadius:6,marginBottom:3,fontSize:11}}>
            <span style={{color:dm?"#cbd5e1":"#374151"}}>{d.date} · {d.operation}</span>
            <span style={{fontWeight:700,color:"#dc2626"}}>-{fmtN(d.montant)}</span>
          </div>))}
        <div style={{display:"flex",gap:8,marginTop:12}}>
          <button onClick={()=>setPreview(null)} style={{flex:1,padding:"9px",borderRadius:8,border:`1px solid ${border}`,cursor:"pointer",background:cardBg,color:dm?"#f1f5f9":"#374151",fontWeight:600,fontSize:12}}>✕ Annuler</button>
          <button onClick={confirm} style={{flex:2,padding:"9px",borderRadius:8,border:"none",cursor:"pointer",background:"#1d4ed8",color:"white",fontWeight:700,fontSize:13}}>✅ Importer et mettre à jour</button>
        </div>
      </div>}
      {historique.length>0&&<div style={{marginBottom:16}}>
        <div style={{fontWeight:700,fontSize:11,color:dm?"#4ade80":"#166534",textTransform:"uppercase",letterSpacing:".05em",borderLeft:"3px solid "+(dm?"#4ade80":"#166534"),paddingLeft:8,marginBottom:10}}>Historique ({historique.length})</div>
        {historique.map((h,i)=>(
          <div key={i} style={{background:cardBg,border:`1px solid ${border}`,borderRadius:10,padding:"10px 12px",marginBottom:6,display:"flex",alignItems:"center",gap:10}}>
            <div style={{fontSize:22}}>📊</div>
            <div style={{flex:1}}>
              <div style={{fontSize:12,fontWeight:600,color:dm?"#f1f5f9":"#111"}}>{h.fichier}</div>
              <div style={{fontSize:10,color:"#9ca3af"}}>{h.periode} · {h.dateImport} · {h.depenses.length} dép. · {h.ventes.length} ventes</div>
            </div>
            <Chip c="#1d4ed8" bg="#dbeafe">XLSX</Chip>
          </div>))}
      </div>}
      <div style={{padding:"10px 14px",background:"#fffbeb",borderRadius:10,border:"1px solid #fde68a",fontSize:11,color:"#92400e",lineHeight:1.7}}>
        <strong>Colonnes reconnues :</strong> Date, Montant, Client, Désignation, Opération, Encaissement, Décaissement, Solde, Catégorie
      </div>
    </div>
  );
}

// ─── TAB DASHBOARD ────────────────────────────────────────────────────────────
function TabDashboard({ventes,depenses,solde,encaissements,decaissements,cotisations,dm}){
  const [mois,setMois]=useState(Object.keys(cotisations)[0]||"");
  const td=depenses.reduce((s,d)=>s+d.montant,0);
  const byCat={};depenses.forEach(d=>{const c=d.categorie||"Autres";byCat[c]=(byCat[c]||0)+d.montant;});
  const cats=Object.entries(byCat).sort((a,b)=>b[1]-a[1]);
  const alertes=Object.entries(byCat).filter(([c])=>BUDGETS[c]&&byCat[c]>BUDGETS[c]);
  const health=calcHealthScore(solde,encaissements,td,byCat,alertes.length);
  const healthColor = health>=70?"#22c55e":health>=40?"#f59e0b":"#ef4444";
  const healthLabel = health>=70?"Bonne santé":"Attention requise";

  const cardBg = dm?"#1e293b":"white";
  const border = dm?"#334155":"#e5e7eb";
  const textSec = dm?"#94a3b8":"#6b7280";

  // Timeline : dernières 6 transactions mixées
  const timeline = [...ventes.map(v=>({...v,type:"vente"})),...depenses.map(d=>({...d,type:"dep"}))]
    .sort((a,b)=>{const da=parseDate(a.date),db=parseDate(b.date);return db-da;})
    .slice(0,6);

  return (
    <div style={{padding:"0 16px 20px"}}>
      {alertes.length>0&&<div style={{background:"#fffbeb",border:"1px solid #fde68a",borderRadius:10,padding:"10px 14px",marginBottom:12}}>
        <div style={{fontWeight:700,fontSize:12,color:"#92400e",marginBottom:4}}>⚠️ Budgets dépassés</div>
        {alertes.map(([c,v])=><div key={c} style={{fontSize:11,color:"#b45309"}}>• {c} : {fmt(v)} / budget {fmt(BUDGETS[c])}</div>)}
      </div>}

      {/* Score santé */}
      <div style={{background:cardBg,border:`1px solid ${border}`,borderRadius:12,padding:"12px 14px",marginBottom:12,display:"flex",alignItems:"center",gap:14}}>
        <div style={{position:"relative",width:56,height:56,flexShrink:0}}>
          <svg width="56" height="56" viewBox="0 0 56 56">
            <circle cx="28" cy="28" r="22" fill="none" stroke={dm?"#334151":"#f3f4f6"} strokeWidth="6"/>
            <circle cx="28" cy="28" r="22" fill="none" stroke={healthColor} strokeWidth="6"
              strokeDasharray={`${health/100*138.2} 138.2`} strokeLinecap="round" transform="rotate(-90 28 28)"/>
          </svg>
          <div style={{position:"absolute",top:"50%",left:"50%",transform:"translate(-50%,-50%)",fontSize:11,fontWeight:700,color:healthColor}}>{health}</div>
        </div>
        <div>
          <div style={{fontWeight:700,fontSize:13,color:dm?"#f1f5f9":"#111"}}>Score de santé financière</div>
          <div style={{fontSize:11,color:healthColor,fontWeight:600}}>{healthLabel}</div>
          <div style={{fontSize:10,color:textSec,marginTop:2}}>{alertes.length} alerte(s) · {depenses.length} dépenses · {ventes.length} ventes</div>
        </div>
      </div>

      {/* KPIs encaissements/décaissements */}
      <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:8,marginBottom:12}}>
        <div style={{background:dm?"rgba(34,197,94,.1)":"#f0fdf4",border:`1px solid ${dm?"rgba(34,197,94,.2)":"#bbf7d0"}`,borderRadius:10,padding:"11px 12px"}}>
          <div style={{fontSize:9,color:"#16a34a",fontWeight:700,marginBottom:2}}>ENCAISSEMENTS</div>
          <div style={{fontSize:15,fontWeight:700,color:dm?"#4ade80":"#14532d"}}>{fmt(encaissements)}</div>
        </div>
        <div style={{background:dm?"rgba(239,68,68,.1)":"#fff7ed",border:`1px solid ${dm?"rgba(239,68,68,.2)":"#fed7aa"}`,borderRadius:10,padding:"11px 12px"}}>
          <div style={{fontSize:9,color:"#ea580c",fontWeight:700,marginBottom:2}}>DÉCAISSEMENTS</div>
          <div style={{fontSize:15,fontWeight:700,color:dm?"#f87171":"#9a3412"}}>{fmt(td)}</div>
        </div>
      </div>

      {/* Dépenses par catégorie avec donut */}
      <div style={{background:cardBg,border:`1px solid ${border}`,borderRadius:12,padding:"12px 14px",marginBottom:12}}>
        <div style={{fontWeight:700,fontSize:11,color:dm?"#4ade80":"#166534",textTransform:"uppercase",letterSpacing:".05em",borderLeft:"3px solid "+(dm?"#4ade80":"#166534"),paddingLeft:8,marginBottom:12}}>Dépenses par catégorie</div>
        <div style={{display:"flex",gap:12,alignItems:"center"}}>
          <DonutChart data={cats.map(([c,v])=>({label:c,value:v,color:CAT_COLORS[c]||"#6b7280"}))} size={120}/>
          <div style={{flex:1}}>
            {cats.slice(0,5).map(([c,v],i)=>(
              <div key={c} style={{marginBottom:6}}>
                <div style={{display:"flex",justifyContent:"space-between",fontSize:11,marginBottom:2}}>
                  <span style={{color:dm?"#e2e8f0":"#374151"}}>{CAT_ICONS[c]||"📌"} {c}</span>
                  <span style={{fontWeight:600,color:dm?"#f1f5f9":"#111"}}>{Math.round(v/td*100)}%</span>
                </div>
                <div style={{height:4,background:dm?"#334155":"#f3f4f6",borderRadius:4,overflow:"hidden"}}>
                  <div style={{height:"100%",width:td?Math.round(v/td*100)+"%":"0%",background:CAT_COLORS[c]||"#6b7280",borderRadius:4,transition:"width .6s ease"}}/>
                </div>
                {BUDGETS[c]&&<div style={{fontSize:9,color:v>BUDGETS[c]?"#ef4444":textSec,marginTop:1}}>
                  {fmt(v)} / {fmt(BUDGETS[c])} {v>BUDGETS[c]?"⚠️":"✅"}
                </div>}
              </div>))}
          </div>
        </div>
      </div>

      {/* Timeline */}
      <div style={{background:cardBg,border:`1px solid ${border}`,borderRadius:12,padding:"12px 14px",marginBottom:12}}>
        <div style={{fontWeight:700,fontSize:11,color:dm?"#4ade80":"#166534",textTransform:"uppercase",letterSpacing:".05em",borderLeft:"3px solid "+(dm?"#4ade80":"#166534"),paddingLeft:8,marginBottom:10}}>Activité récente</div>
        {timeline.map((t,i)=>(
          <div key={t.id} style={{display:"flex",alignItems:"center",gap:10,padding:"6px 0",borderBottom:i<timeline.length-1?`1px solid ${border}`:"none"}}>
            <div style={{width:28,height:28,borderRadius:"50%",background:t.type==="vente"?"#f0fdf4":"#fef2f2",display:"flex",alignItems:"center",justifyContent:"center",fontSize:13,flexShrink:0}}>
              {t.type==="vente"?"💚":"💸"}
            </div>
            <div style={{flex:1,minWidth:0}}>
              <div style={{fontSize:12,fontWeight:600,color:dm?"#f1f5f9":"#111",whiteSpace:"nowrap",overflow:"hidden",textOverflow:"ellipsis"}}>
                {t.type==="vente"?t.client:t.operation}
              </div>
              <div style={{fontSize:10,color:textSec}}>{t.date}</div>
            </div>
            <div style={{fontWeight:700,fontSize:12,color:t.type==="vente"?"#16a34a":"#dc2626",flexShrink:0}}>
              {t.type==="vente"?"+":"-"}{fmtN(t.montant)}
            </div>
          </div>))}
      </div>

      {/* Cotisations */}
      <div style={{background:cardBg,border:`1px solid ${border}`,borderRadius:12,padding:"12px 14px"}}>
        <div style={{fontWeight:700,fontSize:11,color:dm?"#4ade80":"#166534",textTransform:"uppercase",letterSpacing:".05em",borderLeft:"3px solid "+(dm?"#4ade80":"#166534"),paddingLeft:8,marginBottom:10}}>Cotisations membres</div>
        {Object.keys(cotisations).length===0&&<div style={{color:textSec,fontSize:12,textAlign:"center",padding:10}}>Aucune cotisation</div>}
        {Object.keys(cotisations).length>0&&<>
          <div style={{display:"flex",gap:5,marginBottom:10,flexWrap:"wrap"}}>
            {Object.entries(cotisations).map(([k,v])=>(
              <button key={k} onClick={()=>setMois(k)} style={{padding:"4px 10px",borderRadius:20,fontSize:11,fontWeight:600,border:"none",cursor:"pointer",background:mois===k?"#166534":"#f3f4f6",color:mois===k?"white":"#374151"}}>
                {v.label}
              </button>))}
          </div>
          {cotisations[mois]&&<div style={{background:dm?"#0f172a":"#f9fafb",borderRadius:10,overflow:"hidden"}}>
            {cotisations[mois].membres.map((mb,i,arr)=>(
              <div key={i} style={{display:"flex",justifyContent:"space-between",padding:"7px 12px",borderBottom:i<arr.length-1?`1px solid ${border}`:"none",fontSize:12}}>
                <span style={{color:dm?"#e2e8f0":"#374151"}}>👤 {mb.nom}</span>
                <span style={{fontWeight:700,color:"#166534"}}>{fmtN(mb.m)} FCFA</span>
              </div>))}
            <div style={{display:"flex",justifyContent:"space-between",padding:"7px 12px",background:"#f0fdf4",fontSize:12,fontWeight:700}}>
              <span>TOTAL</span><span style={{color:"#166534"}}>{fmtN(cotisations[mois].total)} FCFA</span>
            </div>
          </div>}
        </>}
      </div>
    </div>
  );
}

// ─── TAB ANALYSE ──────────────────────────────────────────────────────────────
function TabAnalyse({ventes,depenses,solde,encaissements,dm}){
  const td=depenses.reduce((s,d)=>s+d.montant,0);
  const tv=ventes.reduce((s,v)=>s+v.montant,0);
  const byCat={};depenses.forEach(d=>{const c=d.categorie||"Autres";byCat[c]=(byCat[c]||0)+d.montant;});
  const alertes=Object.entries(byCat).filter(([c])=>BUDGETS[c]&&byCat[c]>BUDGETS[c]);
  const health=calcHealthScore(solde,encaissements,td,byCat,alertes.length);
  const healthColor = health>=70?"#22c55e":health>=40?"#f59e0b":"#ef4444";

  const cardBg = dm?"#1e293b":"white";
  const border = dm?"#334155":"#e5e7eb";
  const textColor = dm?"#f1f5f9":"#111";
  const textSec = dm?"#94a3b8":"#6b7280";

  // Données barres mensuelles (simulées à partir des dates)
  const moisMap={};
  ventes.forEach(v=>{const d=parseDate(v.date);if(d){const k=`${d.getMonth()+1}/${d.getFullYear()}`;moisMap[k]={...(moisMap[k]||{enc:0,dec:0,label:k}),enc:(moisMap[k]?.enc||0)+v.montant};}});
  depenses.forEach(d=>{const dt=parseDate(d.date);if(dt){const k=`${dt.getMonth()+1}/${dt.getFullYear()}`;moisMap[k]={...(moisMap[k]||{enc:0,dec:0,label:k}),dec:(moisMap[k]?.dec||0)+d.montant};}});
  const barData=Object.values(moisMap).sort((a,b)=>{const [am,ay]=a.label.split("/");const [bm,by]=b.label.split("/");return new Date(ay,am-1)-new Date(by,bm-1)}).slice(-6);

  // Prévision 30j
  const recentDep = depenses.filter(d=>{const dt=parseDate(d.date);return dt&&(Date.now()-dt)<30*86400000;}).reduce((s,d)=>s+d.montant,0);
  const prev30 = solde - recentDep;

  const donutData = Object.entries(byCat).sort((a,b)=>b[1]-a[1]).map(([c,v])=>({label:c,value:v,color:CAT_COLORS[c]||"#6b7280"}));

  return (
    <div style={{padding:"0 16px 24px"}}>

      {/* Score santé */}
      <div style={{background:"linear-gradient(135deg,"+healthColor+"22,"+healthColor+"11)",border:`1px solid ${healthColor}44`,borderRadius:12,padding:"14px 16px",marginBottom:14,display:"flex",alignItems:"center",gap:16}}>
        <div style={{fontSize:36}}>{health>=70?"💪":health>=40?"⚠️":"🚨"}</div>
        <div>
          <div style={{fontWeight:800,fontSize:22,color:healthColor}}>{health}/100</div>
          <div style={{fontWeight:700,fontSize:13,color:textColor}}>Score de santé financière</div>
          <div style={{fontSize:11,color:textSec}}>{health>=70?"Finances bien gérées — continuez !":health>=40?"Quelques points d'amélioration":"Action requise rapidement"}</div>
        </div>
      </div>

      {/* Répartition donut */}
      <div style={{background:cardBg,border:`1px solid ${border}`,borderRadius:12,padding:"14px",marginBottom:14}}>
        <div style={{fontWeight:700,fontSize:13,color:textColor,marginBottom:12}}>🍩 Répartition des dépenses</div>
        <div style={{display:"flex",flexDirection:"column",alignItems:"center",gap:12}}>
          <DonutChart data={donutData} size={160}/>
          <div style={{width:"100%",display:"grid",gridTemplateColumns:"1fr 1fr",gap:6}}>
            {Object.entries(byCat).sort((a,b)=>b[1]-a[1]).map(([c,v])=>(
              <div key={c} style={{display:"flex",alignItems:"center",gap:6,padding:"5px 8px",background:dm?"#0f172a":"#f9fafb",borderRadius:8}}>
                <div style={{width:8,height:8,borderRadius:"50%",background:CAT_COLORS[c]||"#6b7280",flexShrink:0}}/>
                <div style={{flex:1,minWidth:0}}>
                  <div style={{fontSize:10,fontWeight:600,color:textColor,whiteSpace:"nowrap",overflow:"hidden",textOverflow:"ellipsis"}}>{c}</div>
                  <div style={{fontSize:9,color:textSec}}>{Math.round(v/td*100)}% · {fmtN(v)}</div>
                </div>
              </div>))}
          </div>
        </div>
      </div>

      {/* Graphique barres Enc vs Dec par mois */}
      {barData.length>0&&<div style={{background:cardBg,border:`1px solid ${border}`,borderRadius:12,padding:"14px",marginBottom:14}}>
        <div style={{fontWeight:700,fontSize:13,color:textColor,marginBottom:4}}>📊 Flux mensuel</div>
        <div style={{display:"flex",gap:12,marginBottom:10,fontSize:10}}>
          <span style={{display:"flex",alignItems:"center",gap:4}}><span style={{width:10,height:10,background:"#22c55e",borderRadius:2,display:"inline-block"}}/><span style={{color:textSec}}>Entrées</span></span>
          <span style={{display:"flex",alignItems:"center",gap:4}}><span style={{width:10,height:10,background:"#ef4444",borderRadius:2,display:"inline-block"}}/><span style={{color:textSec}}>Sorties</span></span>
        </div>
        <BarChart data={barData} dm={dm}/>
      </div>}

      {/* Prévision 30j */}
      <div style={{background:cardBg,border:`1px solid ${border}`,borderRadius:12,padding:"14px",marginBottom:14}}>
        <div style={{fontWeight:700,fontSize:13,color:textColor,marginBottom:12}}>🔮 Prévision 30 jours</div>
        <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:8}}>
          <div style={{background:dm?"#0f172a":"#f8fafc",borderRadius:10,padding:"10px 12px",textAlign:"center"}}>
            <div style={{fontSize:9,color:textSec,fontWeight:700,textTransform:"uppercase",marginBottom:4}}>Solde actuel</div>
            <div style={{fontSize:15,fontWeight:700,color:"#22c55e"}}>{fmtN(solde)}</div>
          </div>
          <div style={{background:dm?"#0f172a":"#f8fafc",borderRadius:10,padding:"10px 12px",textAlign:"center"}}>
            <div style={{fontSize:9,color:textSec,fontWeight:700,textTransform:"uppercase",marginBottom:4}}>Estimé dans 30j</div>
            <div style={{fontSize:15,fontWeight:700,color:prev30>0?"#22c55e":"#ef4444"}}>{fmtN(prev30)}</div>
          </div>
        </div>
        <div style={{fontSize:10,color:textSec,marginTop:8,textAlign:"center"}}>*Basé sur le rythme de dépenses des 30 derniers jours</div>
      </div>

      {/* Alertes budget détaillées */}
      <div style={{background:cardBg,border:`1px solid ${border}`,borderRadius:12,padding:"14px"}}>
        <div style={{fontWeight:700,fontSize:13,color:textColor,marginBottom:12}}>🎯 Suivi des budgets</div>
        {Object.entries(BUDGETS).map(([cat,budget])=>{
          const spent=byCat[cat]||0;
          const pct=Math.min(100,Math.round(spent/budget*100));
          const over=spent>budget;
          return (
            <div key={cat} style={{marginBottom:12}}>
              <div style={{display:"flex",justifyContent:"space-between",fontSize:11,marginBottom:4}}>
                <span style={{fontWeight:600,color:textColor}}>{CAT_ICONS[cat]} {cat}</span>
                <span style={{color:over?"#ef4444":"#22c55e",fontWeight:700}}>{pct}% {over?"⚠️":"✅"}</span>
              </div>
              <div style={{height:8,background:dm?"#334155":"#f3f4f6",borderRadius:6,overflow:"hidden"}}>
                <div style={{height:"100%",width:pct+"%",background:over?"#ef4444":"#22c55e",borderRadius:6,transition:"width .8s ease"}}/>
              </div>
              <div style={{display:"flex",justifyContent:"space-between",fontSize:9,color:textSec,marginTop:2}}>
                <span>{fmt(spent)}</span><span>Budget: {fmt(budget)}</span>
              </div>
            </div>);
        })}
      </div>
    </div>
  );
}

// ─── TAB REGISTRE ─────────────────────────────────────────────────────────────
function TabRegistre({depenses,ventes,onDelDep,onDelVente,onEditDep,dm}){
  const [view,setView]=useState("dep");
  const [q,setQ]=useState("");
  const [cat,setCat]=useState("Tout");
  const [src,setSrc]=useState("Tout");
  const [sortKey,setSortKey]=useState("date");
  const [sortDir,setSortDir]=useState("desc");
  const [dateFrom,setDateFrom]=useState("");
  const [dateTo,setDateTo]=useState("");
  const [editing,setEditing]=useState(null);
  const [editData,setEditData]=useState({});

  const cardBg=dm?"#1e293b":"white";
  const border=dm?"#334155":"#e5e7eb";
  const textColor=dm?"#f1f5f9":"#111";
  const textSec=dm?"#94a3b8":"#6b7280";
  const rowBg=dm?"#0f172a":"#f9fafb";

  const sources=["Tout",...new Set([...depenses,...ventes].map(r=>r.source||"manuel"))];

  const sortIcon = k => sortKey===k?(sortDir==="asc"?"↑":"↓"):"↕";
  const toggleSort = k => { if(sortKey===k) setSortDir(d=>d==="asc"?"desc":"asc"); else {setSortKey(k);setSortDir("desc");} };

  const filterAndSort = (arr, extraFilter) => {
    let res = arr.filter(r => {
      const t=q.toLowerCase();
      const matchQ = JSON.stringify(r).toLowerCase().includes(t);
      const matchSrc = src==="Tout"||(r.source||"manuel")===src;
      const matchDate = (()=>{
        if(!dateFrom&&!dateTo) return true;
        const rd=parseDate(r.date);
        if(!rd) return true;
        const from=dateFrom?new Date(dateFrom):null;
        const to=dateTo?new Date(dateTo):null;
        if(from&&rd<from) return false;
        if(to&&rd>to) return false;
        return true;
      })();
      return matchQ&&matchSrc&&matchDate&&(extraFilter?extraFilter(r):true);
    });
    res.sort((a,b)=>{
      let va=a[sortKey]||"", vb=b[sortKey]||"";
      if(sortKey==="montant"){va=a.montant;vb=b.montant;return sortDir==="asc"?va-vb:vb-va;}
      if(sortKey==="date"){const da=parseDate(a.date),db=parseDate(b.date);if(da&&db)return sortDir==="asc"?da-db:db-da;}
      return sortDir==="asc"?String(va).localeCompare(String(vb)):String(vb).localeCompare(String(va));
    });
    return res;
  };

  const fd=filterAndSort(depenses,d=>cat==="Tout"||(d.categorie||"Autres")===cat);
  const fv=filterAndSort(ventes);

  const startEdit = (d) => { setEditing(d.id); setEditData({...d}); };
  const saveEdit = () => { onEditDep(editData); setEditing(null); };

  const ColBtn = ({k,label})=>(
    <button onClick={()=>toggleSort(k)} style={{background:"none",border:"none",cursor:"pointer",fontSize:10,fontWeight:700,color:dm?"#94a3b8":"#6b7280",display:"flex",alignItems:"center",gap:2,padding:"2px 0"}}>
      {label} <span style={{opacity:.7}}>{sortIcon(k)}</span>
    </button>);

  return (
    <div style={{padding:"0 16px 16px"}}>
      {/* Filtres */}
      <div style={{background:cardBg,border:`1px solid ${border}`,borderRadius:12,padding:"12px",marginBottom:10}}>
        <input value={q} onChange={e=>setQ(e.target.value)} placeholder="🔍 Rechercher..." style={{...iSx(dm),marginBottom:8}}/>
        <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:6,marginBottom:6}}>
          <div>
            <label style={{fontSize:9,fontWeight:700,color:textSec,textTransform:"uppercase",display:"block",marginBottom:3}}>Du</label>
            <input type="date" value={dateFrom} onChange={e=>setDateFrom(e.target.value)} style={iSx(dm)}/>
          </div>
          <div>
            <label style={{fontSize:9,fontWeight:700,color:textSec,textTransform:"uppercase",display:"block",marginBottom:3}}>Au</label>
            <input type="date" value={dateTo} onChange={e=>setDateTo(e.target.value)} style={iSx(dm)}/>
          </div>
        </div>
        <div style={{display:"flex",gap:6}}>
          <select value={src} onChange={e=>setSrc(e.target.value)} style={{...iSx(dm),flex:1}}>
            {sources.map(s=><option key={s}>{s}</option>)}
          </select>
          {view==="dep"&&<select value={cat} onChange={e=>setCat(e.target.value)} style={{...iSx(dm),flex:1}}>
            <option>Tout</option>{CATEGORIES.map(c=><option key={c}>{c}</option>)}
          </select>}
        </div>
      </div>

      {/* Onglets */}
      <div style={{display:"flex",gap:5,marginBottom:10}}>
        {[{id:"dep",l:`💸 Dépenses (${depenses.length})`},{id:"ventes",l:`🛒 Ventes (${ventes.length})`},{id:"app",l:"📱 App"}].map(b=>(
          <button key={b.id} onClick={()=>setView(b.id)} style={{flex:1,padding:"7px",borderRadius:8,border:"none",cursor:"pointer",fontWeight:600,fontSize:11,background:view===b.id?"#166534":"#f3f4f6",color:view===b.id?"white":"#374151"}}>
            {b.l}
          </button>))}
      </div>

      {/* En-tête tri */}
      {(view==="dep"||view==="ventes")&&<div style={{display:"flex",gap:8,padding:"4px 12px",marginBottom:4}}>
        <ColBtn k="date" label="Date"/>
        <div style={{flex:1}}/>
        <ColBtn k="montant" label="Montant"/>
      </div>}

      {/* Dépenses */}
      {view==="dep"&&<div style={{background:cardBg,borderRadius:10,overflow:"hidden",border:`1px solid ${border}`}}>
        {fd.length===0&&<div style={{padding:"20px",textAlign:"center",color:textSec,fontSize:13}}>Aucun résultat</div>}
        {fd.map((d,i)=>(
          <div key={d.id}>
            {editing===d.id
              ? <div style={{padding:"10px 12px",background:dm?"#1a2a3a":"#eff6ff",borderBottom:`1px solid ${border}`}}>
                  <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:6,marginBottom:6}}>
                    <input value={editData.operation} onChange={e=>setEditData({...editData,operation:e.target.value})} placeholder="Opération" style={iSx(dm)}/>
                    <input value={editData.montant} onChange={e=>setEditData({...editData,montant:parseInt(e.target.value)||0})} type="number" placeholder="Montant" style={iSx(dm)}/>
                    <input value={editData.designation} onChange={e=>setEditData({...editData,designation:e.target.value})} placeholder="Désignation" style={iSx(dm)}/>
                    <select value={editData.categorie} onChange={e=>setEditData({...editData,categorie:e.target.value})} style={iSx(dm)}>
                      {CATEGORIES.map(c=><option key={c}>{c}</option>)}
                    </select>
                  </div>
                  <div style={{display:"flex",gap:6}}>
                    <button onClick={()=>setEditing(null)} style={{flex:1,padding:"6px",borderRadius:6,border:`1px solid ${border}`,cursor:"pointer",background:dm?"#1e293b":"white",color:dm?"#f1f5f9":"#374151",fontWeight:600,fontSize:11}}>Annuler</button>
                    <button onClick={saveEdit} style={{flex:2,padding:"6px",borderRadius:6,border:"none",cursor:"pointer",background:"#166534",color:"white",fontWeight:700,fontSize:11}}>✅ Sauvegarder</button>
                  </div>
                </div>
              : <div style={{padding:"8px 12px",borderBottom:i<fd.length-1?`1px solid ${border}`:"none",display:"flex",gap:6,alignItems:"center"}}>
                  <div style={{flex:1,minWidth:0}}>
                    <div style={{display:"flex",justifyContent:"space-between",alignItems:"center"}}>
                      <span style={{fontSize:12,fontWeight:600,color:textColor,overflow:"hidden",textOverflow:"ellipsis",whiteSpace:"nowrap"}}>{d.operation}</span>
                      <span style={{fontSize:12,fontWeight:700,color:"#dc2626",flexShrink:0,marginLeft:6}}>-{fmtN(d.montant)}</span>
                    </div>
                    <div style={{fontSize:10,color:textSec}}>{d.date} · {d.designation}</div>
                    <div style={{display:"flex",gap:4,marginTop:2}}>
                      <span style={{background:dm?"#1e3a5f":"#eff6ff",color:"#1d4ed8",fontSize:9,padding:"1px 5px",borderRadius:6,fontWeight:600}}>{d.categorie||"—"}</span>
                      <span style={{background:dm?"#1e293b":"#f3f4f6",color:textSec,fontSize:9,padding:"1px 5px",borderRadius:6}}>{d.source||"manuel"}</span>
                    </div>
                  </div>
                  {(d.source==="manuel"||d.isNew)&&<div style={{display:"flex",gap:4,flexShrink:0}}>
                    <button onClick={()=>startEdit(d)} style={{background:dm?"#1e3a5f":"#eff6ff",border:"none",color:"#1d4ed8",borderRadius:6,padding:"3px 8px",fontSize:11,cursor:"pointer"}}>✏️</button>
                    <button onClick={()=>onDelDep(d.id)} style={{background:"#fef2f2",border:"none",color:"#dc2626",borderRadius:6,padding:"3px 8px",fontSize:11,cursor:"pointer"}}>✕</button>
                  </div>}
                </div>}
          </div>))}
        <div style={{display:"flex",justifyContent:"space-between",padding:"8px 12px",background:"#fef2f2",fontSize:12,fontWeight:700}}>
          <span style={{color:"#dc2626"}}>TOTAL ({fd.length})</span><span style={{color:"#dc2626"}}>{fmt(fd.reduce((s,d)=>s+d.montant,0))}</span>
        </div>
      </div>}

      {/* Ventes */}
      {view==="ventes"&&<div style={{background:cardBg,borderRadius:10,overflow:"hidden",border:`1px solid ${border}`}}>
        {fv.length===0&&<div style={{padding:"20px",textAlign:"center",color:textSec,fontSize:13}}>Aucun résultat</div>}
        {fv.map((v,i)=>(
          <div key={v.id} style={{padding:"8px 12px",borderBottom:i<fv.length-1?`1px solid ${border}`:"none",display:"flex",gap:6,alignItems:"center"}}>
            <div style={{flex:1,minWidth:0}}>
              <div style={{display:"flex",justifyContent:"space-between"}}>
                <span style={{fontSize:12,fontWeight:600,color:textColor}}>{v.client}</span>
                <span style={{fontSize:12,fontWeight:700,color:"#166534"}}>+{fmtN(v.montant)}</span>
              </div>
              <div style={{fontSize:10,color:textSec}}>{v.date} · {v.operation}</div>
              <span style={{background:dm?"#1e293b":"#f3f4f6",color:textSec,fontSize:9,padding:"1px 5px",borderRadius:6}}>{v.source||"manuel"}</span>
            </div>
            {(v.source==="manuel"||v.isNew)&&<button onClick={()=>onDelVente(v.id)} style={{background:"#f0fdf4",border:"none",color:"#166534",borderRadius:6,padding:"3px 8px",fontSize:12,cursor:"pointer"}}>✕</button>}
          </div>))}
        <div style={{display:"flex",justifyContent:"space-between",padding:"8px 12px",background:"#f0fdf4",fontSize:12,fontWeight:700}}>
          <span style={{color:"#166534"}}>TOTAL</span><span style={{color:"#166534"}}>{fmt(fv.reduce((s,v)=>s+v.montant,0))}</span>
        </div>
      </div>}

      {/* App */}
      {view==="app"&&<div style={{background:cardBg,borderRadius:10,overflow:"hidden",border:`1px solid ${border}`}}>
        {BASE.depenses_app.map((d,i)=>(
          <div key={i} style={{padding:"8px 12px",borderBottom:i<BASE.depenses_app.length-1?`1px solid ${border}`:"none"}}>
            <div style={{display:"flex",justifyContent:"space-between"}}>
              <span style={{fontSize:12,fontWeight:600,color:textColor}}>📱 {d.poste}</span>
              <span style={{fontSize:12,fontWeight:700,color:d.montant===0?textSec:"#7c3aed"}}>{d.montant===0?"—":fmtN(d.montant)}</span>
            </div>
            <div style={{fontSize:10,color:textSec}}>{d.detail}</div>
          </div>))}
        <div style={{display:"flex",justifyContent:"space-between",padding:"8px 12px",background:"#f5f3ff",fontSize:12,fontWeight:700}}>
          <span style={{color:"#7c3aed"}}>TOTAL APP</span><span style={{color:"#7c3aed"}}>{fmt(BASE.credit_diallo)}</span>
        </div>
      </div>}
    </div>
  );
}

// ─── TAB SAISIE ───────────────────────────────────────────────────────────────
function TabSaisie({onAddDep,onAddVente,depenses,ventes,dm}){
  const [mode,setMode]=useState("dep");
  const [toast,setToast]=useState(null);
  const [showSuccess,setShowSuccess]=useState(false);
  const empty={date:today(),designation:"",operation:"",montant:"",categorie:"Marketing"};
  const emptyV={date:today(),client:"",operation:"",montant:""};
  const [dep,setDep]=useState(empty);
  const [vente,setVente]=useState(emptyV);
  const [sugDes,setSugDes]=useState([]);
  const [sugOp,setSugOp]=useState([]);
  const [sugCli,setSugCli]=useState([]);
  const show=(msg,color)=>{setToast({msg,color});setTimeout(()=>setToast(null),3000);};

  const cardBg=dm?"#1e293b":"white";
  const border=dm?"#334155":"#e5e7eb";

  // Autocomplete
  const getSugDes = v => {
    if(!v||v.length<2){setSugDes([]);return;}
    const all=[...new Set(depenses.map(d=>d.designation).filter(d=>d&&d.toLowerCase().includes(v.toLowerCase())))].slice(0,4);
    setSugDes(all);
  };
  const getSugOp = v => {
    if(!v||v.length<2){setSugOp([]);return;}
    const all=[...new Set(depenses.map(d=>d.operation).filter(d=>d&&d.toLowerCase().includes(v.toLowerCase())))].slice(0,4);
    setSugOp(all);
  };
  const getSugCli = v => {
    if(!v||v.length<2){setSugCli([]);return;}
    const all=[...new Set(ventes.map(v=>v.client).filter(c=>c&&c.toLowerCase().includes(v.toLowerCase())))].slice(0,4);
    setSugCli(all);
  };

  const submitDep=()=>{
    if(!dep.designation||!dep.operation||!dep.montant)return show("Remplissez tous les champs","#dc2626");
    const m=parseInt(String(dep.montant).replace(/\s/g,""));
    if(isNaN(m)||m<=0)return show("Montant invalide","#dc2626");
    onAddDep({...dep,montant:m,source:"manuel",id:uid(),isNew:true});
    setDep(empty);setShowSuccess(true);setTimeout(()=>setShowSuccess(false),1800);
    setSugDes([]);setSugOp([]);
  };
  const submitVente=()=>{
    if(!vente.client||!vente.operation||!vente.montant)return show("Remplissez tous les champs","#dc2626");
    const m=parseInt(String(vente.montant).replace(/\s/g,""));
    if(isNaN(m)||m<=0)return show("Montant invalide","#dc2626");
    onAddVente({...vente,montant:m,source:"manuel",id:uid(),isNew:true});
    setVente(emptyV);setShowSuccess(true);setTimeout(()=>setShowSuccess(false),1800);
    setSugCli([]);
  };

  const SugList=({items,onSelect})=>items.length===0?null:(
    <div style={{background:cardBg,border:`1px solid ${border}`,borderRadius:8,marginTop:2,overflow:"hidden",position:"relative",zIndex:10}}>
      {items.map((s,i)=><div key={i} onClick={()=>onSelect(s)} style={{padding:"6px 12px",fontSize:12,cursor:"pointer",borderBottom:i<items.length-1?`1px solid ${border}`:"none",color:dm?"#e2e8f0":"#374151"}}
        onMouseEnter={e=>e.target.style.background=dm?"#334155":"#f0fdf4"}
        onMouseLeave={e=>e.target.style.background="transparent"}>{s}</div>)}
    </div>);

  return (
    <div style={{padding:"0 16px 24px"}}>
      {toast&&<Toast msg={toast.msg} color={toast.color}/>}

      {/* Succès animé */}
      {showSuccess&&<div style={{background:"#166534",color:"white",borderRadius:12,padding:"16px",marginBottom:12,textAlign:"center",animation:"popIn .3s ease"}}>
        <div style={{fontSize:28,marginBottom:4}}>✅</div>
        <div style={{fontWeight:700,fontSize:14}}>Enregistré !</div>
      </div>}

      <div style={{display:"flex",gap:6,marginBottom:14}}>
        <button onClick={()=>setMode("dep")} style={{flex:1,padding:"10px",borderRadius:10,border:`2px solid ${mode==="dep"?"#dc2626":border}`,cursor:"pointer",fontWeight:700,fontSize:12,background:mode==="dep"?"#fef2f2":cardBg,color:mode==="dep"?"#dc2626":"#6b7280"}}>
          💸 Dépense
        </button>
        <button onClick={()=>setMode("vente")} style={{flex:1,padding:"10px",borderRadius:10,border:`2px solid ${mode==="vente"?"#166534":border}`,cursor:"pointer",fontWeight:700,fontSize:12,background:mode==="vente"?"#f0fdf4":cardBg,color:mode==="vente"?"#166534":"#6b7280"}}>
          💚 Vente
        </button>
      </div>

      {mode==="dep"&&<>
        {/* Templates rapides */}
        <div style={{marginBottom:12}}>
          <div style={{fontSize:10,fontWeight:700,color:dm?"#94a3b8":"#374151",textTransform:"uppercase",letterSpacing:".05em",marginBottom:6}}>⚡ Saisie rapide</div>
          <div style={{display:"flex",gap:5,flexWrap:"wrap"}}>
            {TEMPLATES_DEP.map(t=>(
              <button key={t.label} onClick={()=>setDep(prev=>({...prev,...t}))}
                style={{padding:"5px 10px",borderRadius:20,fontSize:11,fontWeight:600,border:`1px solid ${border}`,cursor:"pointer",background:cardBg,color:dm?"#e2e8f0":"#374151"}}>
                {CAT_ICONS[t.categorie]} {t.label}
              </button>))}
          </div>
        </div>

        <div style={{background:cardBg,borderRadius:12,border:`1.5px solid #fca5a5`,padding:"14px"}}>
          <div style={{marginBottom:10}}>
            <label style={{display:"block",fontSize:10,fontWeight:700,color:"#374151",textTransform:"uppercase",letterSpacing:".05em",marginBottom:4}}>Date</label>
            <input type="text" value={dep.date} onChange={e=>setDep({...dep,date:e.target.value})} style={iSx(dm)}/>
          </div>
          <div style={{marginBottom:10}}>
            <label style={{display:"block",fontSize:10,fontWeight:700,color:"#374151",textTransform:"uppercase",letterSpacing:".05em",marginBottom:4}}>Désignation / Bénéficiaire</label>
            <input value={dep.designation} onChange={e=>{setDep({...dep,designation:e.target.value});getSugDes(e.target.value);}} style={iSx(dm)} placeholder="ex: Wave Mr Thiam"/>
            <SugList items={sugDes} onSelect={s=>{setDep({...dep,designation:s});setSugDes([]);}}/>
          </div>
          <div style={{marginBottom:10}}>
            <label style={{display:"block",fontSize:10,fontWeight:700,color:"#374151",textTransform:"uppercase",letterSpacing:".05em",marginBottom:4}}>Opération / Nature</label>
            <input value={dep.operation} onChange={e=>{setDep({...dep,operation:e.target.value});getSugOp(e.target.value);}} style={iSx(dm)} placeholder="ex: Campagne Pub"/>
            <SugList items={sugOp} onSelect={s=>{setDep({...dep,operation:s});setSugOp([]);}}/>
          </div>
          <div style={{marginBottom:10}}>
            <label style={{display:"block",fontSize:10,fontWeight:700,color:"#374151",textTransform:"uppercase",letterSpacing:".05em",marginBottom:4}}>Catégorie</label>
            <select value={dep.categorie} onChange={e=>setDep({...dep,categorie:e.target.value})} style={iSx(dm)}>
              {CATEGORIES.map(c=><option key={c}>{c}</option>)}
            </select>
          </div>
          <div style={{marginBottom:14}}>
            <label style={{display:"block",fontSize:10,fontWeight:700,color:"#374151",textTransform:"uppercase",letterSpacing:".05em",marginBottom:4}}>Montant (FCFA)</label>
            <input type="number" value={dep.montant} onChange={e=>setDep({...dep,montant:e.target.value})} style={iSx(dm)} placeholder="25 000"/>
          </div>
          <button onClick={submitDep} style={{width:"100%",padding:"13px",borderRadius:10,border:"none",cursor:"pointer",background:"linear-gradient(135deg,#dc2626,#b91c1c)",color:"white",fontWeight:700,fontSize:14}}>
            💸 Enregistrer la dépense
          </button>
        </div>
      </>}

      {mode==="vente"&&<div style={{background:cardBg,borderRadius:12,border:`1.5px solid #86efac`,padding:"14px"}}>
        <div style={{marginBottom:10}}>
          <label style={{display:"block",fontSize:10,fontWeight:700,color:"#374151",textTransform:"uppercase",letterSpacing:".05em",marginBottom:4}}>Date</label>
          <input type="text" value={vente.date} onChange={e=>setVente({...vente,date:e.target.value})} style={iSx(dm)}/>
        </div>
        <div style={{marginBottom:10}}>
          <label style={{display:"block",fontSize:10,fontWeight:700,color:"#374151",textTransform:"uppercase",letterSpacing:".05em",marginBottom:4}}>Client</label>
          <input value={vente.client} onChange={e=>{setVente({...vente,client:e.target.value});getSugCli(e.target.value);}} style={iSx(dm)} placeholder="ex: MR SY"/>
          <SugList items={sugCli} onSelect={s=>{setVente({...vente,client:s});setSugCli([]);}}/>
        </div>
        <div style={{marginBottom:10}}>
          <label style={{display:"block",fontSize:10,fontWeight:700,color:"#374151",textTransform:"uppercase",letterSpacing:".05em",marginBottom:4}}>Opération</label>
          <input value={vente.operation} onChange={e=>setVente({...vente,operation:e.target.value})} style={iSx(dm)} placeholder="ex: WAVE, OM"/>
        </div>
        <div style={{marginBottom:14}}>
          <label style={{display:"block",fontSize:10,fontWeight:700,color:"#374151",textTransform:"uppercase",letterSpacing:".05em",marginBottom:4}}>Montant (FCFA)</label>
          <input type="number" value={vente.montant} onChange={e=>setVente({...vente,montant:e.target.value})} style={iSx(dm)} placeholder="10 000"/>
        </div>
        <button onClick={submitVente} style={{width:"100%",padding:"13px",borderRadius:10,border:"none",cursor:"pointer",background:"linear-gradient(135deg,#166534,#15803d)",color:"white",fontWeight:700,fontSize:14}}>
          💚 Enregistrer la vente
        </button>
      </div>}
    </div>
  );
}

// ─── TAB RAPPORT ──────────────────────────────────────────────────────────────
function TabRapport({ventes,depenses,solde,encaissements,decaissements,cotisations,dm}){
  const [periode,setPeriode]=useState("Rapport cumulé");
  const [pdfOk,setPdfOk]=useState(false);
  const [xlsOk,setXlsOk]=useState(false);
  const byCat={};depenses.forEach(d=>{const c=d.categorie||"Autres";byCat[c]=(byCat[c]||0)+d.montant;});
  const alertes=Object.entries(byCat).filter(([c])=>BUDGETS[c]&&byCat[c]>BUDGETS[c]);
  const td=depenses.reduce((s,d)=>s+d.montant,0);
  const tv=ventes.reduce((s,v)=>s+v.montant,0);
  const tc=Object.values(cotisations).reduce((s,c)=>s+c.total,0);
  const cardBg=dm?"#1e293b":"white";
  const border=dm?"#334155":"#e5e7eb";
  const textSec=dm?"#94a3b8":"#6b7280";

  return (
    <div style={{padding:"0 16px 24px"}}>
      <div style={{background:"linear-gradient(135deg,#14532d,#15803d)",borderRadius:12,padding:"14px",color:"white",marginBottom:14}}>
        <div style={{fontSize:20,marginBottom:3}}>📋</div>
        <div style={{fontWeight:700,fontSize:14,marginBottom:2}}>Générer le rapport complet</div>
        <div style={{fontSize:11,opacity:.8}}>PDF imprimable + Excel 6 feuilles</div>
      </div>
      <div style={{marginBottom:12}}>
        <label style={{display:"block",fontSize:10,fontWeight:700,color:dm?"#94a3b8":"#374151",textTransform:"uppercase",letterSpacing:".05em",marginBottom:4}}>Intitulé de la période</label>
        <input type="text" value={periode} onChange={e=>setPeriode(e.target.value)} style={iSx(dm)} placeholder="ex: Mai 2026 ou Q2 2026"/>
      </div>
      <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:8,marginBottom:12}}>
        {[{l:"Solde",v:fmt(solde),c:"#166534",bg:dm?"rgba(22,101,52,.2)":"#f0fdf4"},{l:"Encaissements",v:fmt(encaissements),c:"#1d4ed8",bg:dm?"rgba(29,78,216,.2)":"#eff6ff"},{l:"Dépenses",v:fmt(td),c:"#dc2626",bg:dm?"rgba(220,38,38,.2)":"#fef2f2"},{l:"Ventes",v:fmt(tv),c:"#0369a1",bg:dm?"rgba(3,105,161,.2)":"#f0f9ff"},{l:"Cotisations",v:fmt(tc),c:"#059669",bg:dm?"rgba(5,150,105,.2)":"#ecfdf5"},{l:"App",v:fmt(BASE.credit_diallo),c:"#7c3aed",bg:dm?"rgba(124,58,237,.2)":"#f5f3ff"}].map(s=>(
          <div key={s.l} style={{background:s.bg,borderRadius:10,padding:"8px 12px"}}>
            <div style={{fontSize:9,color:s.c,fontWeight:700,textTransform:"uppercase",marginBottom:2}}>{s.l}</div>
            <div style={{fontSize:13,fontWeight:700,color:s.c}}>{s.v}</div>
          </div>))}
      </div>
      {alertes.length>0&&<div style={{background:"#fffbeb",border:"1px solid #fde68a",borderRadius:10,padding:"10px 14px",marginBottom:12}}>
        <div style={{fontWeight:700,fontSize:12,color:"#92400e",marginBottom:4}}>⚠️ Alertes budget</div>
        {alertes.map(([c,v])=><div key={c} style={{fontSize:11,color:"#b45309"}}>• {c} : {fmt(v)} / budget {fmt(BUDGETS[c])}</div>)}
      </div>}
      <button onClick={()=>{exportPDF({ventes,depenses,solde,encaissements,decaissements,periode,cotisations});setPdfOk(true);}}
        style={{width:"100%",padding:"13px",borderRadius:12,border:"none",cursor:"pointer",background:pdfOk?"#f0fdf4":"#1e293b",color:pdfOk?"#166534":"white",fontWeight:700,fontSize:14,marginBottom:10}}>
        {pdfOk?"✅ PDF ouvert — Ctrl+P pour sauvegarder":"🖨️  Générer le PDF"}
      </button>
      <button onClick={()=>{exportExcel({ventes,depenses,solde,encaissements,decaissements,periode,cotisations});setXlsOk(true);}}
        style={{width:"100%",padding:"13px",borderRadius:12,border:"none",cursor:"pointer",background:xlsOk?"#f0fdf4":"#166534",color:xlsOk?"#166534":"white",fontWeight:700,fontSize:14,marginBottom:16}}>
        {xlsOk?"✅ Excel téléchargé !":"📊  Télécharger Excel (6 feuilles)"}
      </button>
      <div style={{background:dm?"#1e293b":"#f8fafc",border:`1px solid ${border}`,borderRadius:10,padding:"12px 14px",fontSize:11,color:textSec,lineHeight:1.7}}>
        <strong style={{color:dm?"#e2e8f0":"#374151"}}>Contenu Excel :</strong><br/>
        📄 Synthèse · 💸 Dépenses · 🛒 Ventes · 👥 Cotisations · 📱 App · 📊 Catégories
      </div>
    </div>
  );
}

// ─── TAB PARAMÈTRES ───────────────────────────────────────────────────────────
function TabParametres({apiKey,setApiKey,dm,onReset,savedAt}){
  const [showKey,setShowKey]=useState(false);
  const [localKey,setLocalKey]=useState(apiKey);
  const [saved,setSaved]=useState(false);
  const cardBg=dm?"#1e293b":"white";
  const border=dm?"#334155":"#e5e7eb";
  const textColor=dm?"#f1f5f9":"#111";
  const textSec=dm?"#94a3b8":"#6b7280";

  const saveKey=()=>{setApiKey(localKey);setSaved(true);setTimeout(()=>setSaved(false),2000);};
  return (
    <div style={{padding:"0 16px 24px"}}>
      <div style={{background:"linear-gradient(135deg,#4f46e5,#7c3aed)",borderRadius:12,padding:"14px",color:"white",marginBottom:14}}>
        <div style={{fontSize:20,marginBottom:3}}>⚙️</div>
        <div style={{fontWeight:700,fontSize:14,marginBottom:2}}>Paramètres</div>
        <div style={{fontSize:11,opacity:.8}}>Configuration de l'application</div>
      </div>

      <div style={{background:cardBg,border:`1px solid ${border}`,borderRadius:12,padding:"14px",marginBottom:14}}>
        <div style={{fontWeight:700,fontSize:13,color:textColor,marginBottom:10}}>🤖 Clé API Anthropic</div>
        <div style={{fontSize:11,color:textSec,marginBottom:10,lineHeight:1.6}}>
          Obtenez votre clé sur <a href="https://console.anthropic.com" target="_blank" rel="noreferrer" style={{color:"#7c3aed"}}>console.anthropic.com</a><br/>
          Sans clé, le chat fonctionne en mode hors-ligne avec des réponses automatiques.
        </div>
        <div style={{position:"relative",marginBottom:8}}>
          <input
            type={showKey?"text":"password"}
            value={localKey}
            onChange={e=>setLocalKey(e.target.value)}
            placeholder="sk-ant-api03-..."
            style={{...iSx(dm),paddingRight:40}}
          />
          <button onClick={()=>setShowKey(v=>!v)} style={{position:"absolute",right:8,top:"50%",transform:"translateY(-50%)",background:"none",border:"none",cursor:"pointer",fontSize:14,color:textSec}}>
            {showKey?"🙈":"👁"}
          </button>
        </div>
        <button onClick={saveKey} style={{width:"100%",padding:"10px",borderRadius:8,border:"none",cursor:"pointer",background:saved?"#f0fdf4":"#7c3aed",color:saved?"#166534":"white",fontWeight:700,fontSize:13}}>
          {saved?"✅ Clé sauvegardée !":"💾 Sauvegarder la clé"}
        </button>
      </div>

      <div style={{background:cardBg,border:`1px solid ${border}`,borderRadius:12,padding:"14px",marginBottom:14}}>
        <div style={{fontWeight:700,fontSize:13,color:textColor,marginBottom:8}}>💾 Données sauvegardées</div>
        {savedAt
          ? <div style={{fontSize:11,color:"#166534",marginBottom:10}}>✅ Dernière sauvegarde : {new Date(savedAt).toLocaleString("fr-FR")}</div>
          : <div style={{fontSize:11,color:textSec,marginBottom:10}}>Pas encore de sauvegarde</div>}
        <div style={{fontSize:11,color:textSec,marginBottom:12,lineHeight:1.6}}>
          Toutes vos données (ventes, dépenses, imports) sont sauvegardées automatiquement dans le navigateur (localStorage).
        </div>
        <button onClick={onReset} style={{width:"100%",padding:"10px",borderRadius:8,border:`1px solid #fca5a5`,cursor:"pointer",background:"#fef2f2",color:"#dc2626",fontWeight:700,fontSize:13}}>
          🗑️ Réinitialiser toutes les données
        </button>
      </div>

      <div style={{background:cardBg,border:`1px solid ${border}`,borderRadius:12,padding:"14px"}}>
        <div style={{fontWeight:700,fontSize:13,color:textColor,marginBottom:8}}>ℹ️ À propos</div>
        <div style={{fontSize:11,color:textSec,lineHeight:1.8}}>
          <div>🌿 <strong style={{color:textColor}}>Nugalma Bio</strong> — Agent Trésorerie Pro</div>
          <div>📦 Version 2.0 — Améliorée</div>
          <div>⚛️ React 18 + Vite</div>
          <div>📊 XLSX.js pour l'import/export</div>
          <div>🤖 Claude Sonnet (Anthropic) pour le chat IA</div>
        </div>
      </div>
    </div>
  );
}

// ─── QUICK REPLIES ─────────────────────────────────────────────────────────────
const QUICK=[
  {icon:"💰",label:"Solde actuel"},{icon:"📊",label:"Résumé dépenses"},
  {icon:"⚠️",label:"Alertes budget"},{icon:"👥",label:"Cotisations"},
  {icon:"🛒",label:"Ventes récentes"},{icon:"💡",label:"Conseils financiers"},
];

// ─── MAIN ──────────────────────────────────────────────────────────────────────
export default function NugalmaAgent(){
  const saved = loadFromLS();

  const [ventes,setVentes]           = useState(saved?.ventes       || BASE.ventes);
  const [depenses,setDepenses]       = useState(saved?.depenses     || BASE.depenses);
  const [cotisations,setCotisations] = useState(saved?.cotisations  || BASE.cotisations);
  const [historique,setHistorique]   = useState(saved?.historique   || []);
  const [apiKey,setApiKey]           = useState(saved?.apiKey       || "");
  const [dm,setDm]                   = useState(saved?.darkMode     || false);
  const [tab,setTab]                 = useState("chat");
  const [savedAt,setSavedAt]         = useState(saved?.savedAt      || null);
  // Base de référence mise à jour à chaque import (remplace les valeurs hardcodées)
  const [importedTotals, setImportedTotals] = useState(saved?.importedTotals || {
    solde: BASE.solde_base,
    ventesTotal: BASE_VENTES_TOTAL,
    depTotal: BASE_DEP_TOTAL,
  });
  // PWA — bouton d'installation
  const [installPrompt, setInstallPrompt] = useState(null);
  const [appInstalled, setAppInstalled]   = useState(false);

  const [msgs,setMsgs]=useState([{role:"assistant",content:"Bonjour ! Je suis l'**agent financier de Nugalma Bio** 🌿\n\n**Nouveauté v2 :** Importez vos fichiers Excel, consultez les graphiques d'analyse et configurez votre clé API dans les ⚙️ Paramètres.\n\n*Mode hors-ligne actif — réponses automatiques disponibles.*\n\nComment puis-je vous aider ?"}]);
  const [input,setInput]=useState("");
  const [loading,setLoading]=useState(false);
  const [error,setError]=useState(null);
  const endRef=useRef(null);
  const inputRef=useRef(null);

  useEffect(()=>{endRef.current?.scrollIntoView({behavior:"smooth"});},[msgs,loading]);

  // Sauvegarde auto
  useEffect(()=>{
    const data={ventes,depenses,cotisations,historique,apiKey,darkMode:dm,importedTotals};
    saveToLS(data);
    setSavedAt(new Date().toISOString());
  },[ventes,depenses,cotisations,historique,apiKey,dm,importedTotals]);

  // PWA — capture de l'événement d'installation
  useEffect(()=>{
    const handler = (e) => { e.preventDefault(); setInstallPrompt(e); };
    const installed = () => { setAppInstalled(true); setInstallPrompt(null); };
    window.addEventListener("beforeinstallprompt", handler);
    window.addEventListener("appinstalled", installed);
    return ()=>{ window.removeEventListener("beforeinstallprompt", handler); window.removeEventListener("appinstalled", installed); };
  },[]);

  const addV    = v  => setVentes(p=>[...p,v]);
  const addD    = d  => setDepenses(p=>[...p,d]);
  const delDep  = id => setDepenses(p=>p.filter(d=>d.id!==id));
  const delVente= id => setVentes(p=>p.filter(v=>v.id!==id));
  const editDep = ed => setDepenses(p=>p.map(d=>d.id===ed.id?ed:d));

  const handleImport = (result) => {
    const fp = r=>`${r.date}|${r.montant}|${(r.designation||r.client||"").slice(0,15)}`;

    // L'import remplace les données de base — on déduplique contre les items déjà importés/manuels
    const nonBaseD = depenses.filter(d=>d.source!=="base");
    const nonBaseV = ventes.filter(v=>v.source!=="base");
    const existDep   = new Set(nonBaseD.map(fp));
    const existVente = new Set(nonBaseV.map(fp));
    const newDep   = result.depenses.filter(d=>!existDep.has(fp(d)));
    const newVente = result.ventes.filter(v=>!existVente.has(fp(v)));

    // Supprime les items "base" hardcodés — l'Excel devient la source de vérité
    const updatedD = [...nonBaseD, ...newDep];
    const updatedV = [...nonBaseV, ...newVente];
    setDepenses(updatedD);
    setVentes(updatedV);

    // Calcul des totaux importés (hors saisies manuelles)
    const impV = updatedV.filter(v=>v.source!=="manuel").reduce((s,v)=>s+v.montant, 0);
    const impD = updatedD.filter(d=>d.source!=="manuel").reduce((s,d)=>s+d.montant, 0);

    // Solde de référence : on utilise celui de l'Excel si disponible,
    // sinon on accumule à partir du précédent
    const refSolde = result.solde > 0
      ? result.solde
      : importedTotals.solde
          + (impV - importedTotals.ventesTotal)
          - (impD - importedTotals.depTotal);

    setImportedTotals({ solde: refSolde, ventesTotal: impV, depTotal: impD });

    if(result.cotisations.length>0){
      const key=result.periode||result.fichier;
      const total=result.cotisations.reduce((s,c)=>s+c.montant,0);
      setCotisations(p=>({...p,[key]:{label:result.periode||key,total,membres:result.cotisations.map(c=>({nom:c.nom,m:c.montant}))}}));
    }
    setHistorique(p=>[{...result,dateImport:today()},...p]);

    // Navigation automatique vers le dashboard
    setTimeout(()=>setTab("dashboard"), 1200);
  };

  const handleReset = () => {
    if(!window.confirm("Réinitialiser toutes les données ? Cette action est irréversible.")) return;
    localStorage.removeItem(LS_KEY);
    setVentes(BASE.ventes);setDepenses(BASE.depenses);setCotisations(BASE.cotisations);
    setHistorique([]);setApiKey("");
    setImportedTotals({solde:BASE.solde_base, ventesTotal:BASE_VENTES_TOTAL, depTotal:BASE_DEP_TOTAL});
    setMsgs([{role:"assistant",content:"Données réinitialisées. Comment puis-je vous aider ?"}]);
  };

  // ── Calcul des totaux depuis l'état (sans filtre sur source) ──
  const allV = ventes.reduce((s,v)=>s+v.montant, 0);
  const allD = depenses.reduce((s,d)=>s+d.montant, 0);
  // Saisies manuelles effectuées après le dernier import
  const manualV = allV - importedTotals.ventesTotal;
  const manualD = allD - importedTotals.depTotal;
  // Encaissements = ENC_EXTRA (part non-transactionnelle) + toutes les ventes en état
  const enc   = ENC_EXTRA + allV;
  // Décaissements = toutes les dépenses en état
  const dec   = allD;
  // Solde = référence importée + variations manuelles ultérieures
  const solde = importedTotals.solde + manualV - manualD;

  const buildSystem=()=>`Tu es l'agent financier de NUGALMA BIO.
DONNÉES LIVE: Solde=${solde} | Enc=${enc} | Dec=${dec}
Ventes(${ventes.length}):${JSON.stringify(ventes.slice(-10))}
Dépenses(${depenses.length}):${JSON.stringify(depenses.slice(-10))}
Cotisations:${JSON.stringify(Object.values(cotisations).map(c=>({label:c.label,total:c.total})))}
Imports effectués:${historique.length}
RÈGLES: Français. Montants "328 620 FCFA". Listes avec -. Gras **texte**. 1 USD=560 FCFA, 1 CHF=700 FCFA.`;

  const send=useCallback(async(text)=>{
    const q=(text||input).trim();if(!q||loading)return;
    setInput("");setError(null);
    const next=[...msgs,{role:"user",content:q}];
    setMsgs(next);setLoading(true);
    try{
      if(!apiKey){
        // Mode hors-ligne
        await new Promise(r=>setTimeout(r,600));
        const reply=offlineAnswer(q,{solde,enc,dec:dec,ventes,depenses,cotisations});
        setMsgs([...next,{role:"assistant",content:reply}]);
        return;
      }
      const res=await fetch("https://api.anthropic.com/v1/messages",{
        method:"POST",
        headers:{"Content-Type":"application/json","x-api-key":apiKey,"anthropic-version":"2023-06-01","anthropic-dangerous-direct-browser-access":"true"},
        body:JSON.stringify({model:"claude-sonnet-4-6",max_tokens:1000,system:buildSystem(),messages:next.map(m=>({role:m.role,content:m.content}))})
      });
      if(!res.ok){const e=await res.json().catch(()=>({}));throw new Error(e.error?.message||`Erreur ${res.status}`);}
      const data=await res.json();
      const reply=(data.content||[]).filter(b=>b.type==="text").map(b=>b.text).join("")||"Réponse vide.";
      setMsgs([...next,{role:"assistant",content:reply}]);
    }catch(e){
      setError(e.message);
      const fallback=offlineAnswer(q,{solde,enc,dec,ventes,depenses,cotisations});
      setMsgs([...next,{role:"assistant",content:fallback}]);
    }
    finally{setLoading(false);setTimeout(()=>inputRef.current?.focus(),80);}
  },[msgs,input,loading,ventes,depenses,cotisations,apiKey]);

  const byCat={};depenses.forEach(d=>{const c=d.categorie||"Autres";byCat[c]=(byCat[c]||0)+d.montant;});
  const alertCount=Object.entries(byCat).filter(([c])=>BUDGETS[c]&&byCat[c]>BUDGETS[c]).length;
  const nouvDep=depenses.filter(d=>d.source!=="base").length;
  const nouvVente=ventes.filter(v=>v.source!=="base").length;

  const bg = dm?"#0f172a":"#f1f5f9";
  const headerBg = dm?"linear-gradient(135deg,#0f2d1a 0%,#14532d 60%,#166534 100%)":"linear-gradient(135deg,#14532d 0%,#166534 60%,#15803d 100%)";
  const contentBg = dm?"#0f172a":"#f1f5f9";

  const TABS=[
    {id:"chat",    label:"💬"},
    {id:"import",  label:"📥"},
    {id:"dashboard",label:"📊"},
    {id:"analyse", label:"📈"},
    {id:"registre",label:"📋"},
    {id:"saisie",  label:"➕"},
    {id:"rapport", label:"📄"},
    {id:"params",  label:"⚙️"},
  ];
  const TAB_LABELS={chat:"Chat IA",import:"Import",dashboard:"Dashboard",analyse:"Analyse",registre:"Registre",saisie:"Saisie",rapport:"Rapport",params:"Paramètres"};

  return (
    <div style={{display:"flex",flexDirection:"column",height:"100dvh",background:bg,fontFamily:"'Inter',-apple-system,sans-serif",maxWidth:700,margin:"0 auto"}}>
      {/* Header */}
      <div style={{background:headerBg,padding:"10px 14px 0",flexShrink:0}}>
        <div style={{display:"flex",alignItems:"center",gap:10,marginBottom:8}}>
          <div style={{width:32,height:32,borderRadius:"50%",background:"rgba(255,255,255,.15)",display:"flex",alignItems:"center",justifyContent:"center",fontSize:15,flexShrink:0}}>🌿</div>
          <div style={{flex:1}}>
            <div style={{color:"white",fontWeight:700,fontSize:13}}>Nugalma Bio — Trésorerie Pro</div>
            <div style={{color:"rgba(255,255,255,.65)",fontSize:10}}>
              {alertCount>0&&<span style={{color:"#fbbf24",fontWeight:600}}>⚠️ {alertCount} alerte{alertCount>1?"s":""} · </span>}
              {apiKey?"🤖 IA active":"🔌 Mode hors-ligne"} · {historique.length} import{historique.length>1?"s":""} · {nouvDep+nouvVente} nouvelles entrées
            </div>
          </div>
          <div style={{display:"flex",gap:5,alignItems:"center"}}>
            {/* Bouton installation PWA */}
            {appInstalled
              ? <div style={{background:"rgba(34,197,94,.2)",border:"1px solid rgba(34,197,94,.4)",borderRadius:8,padding:"4px 8px",fontSize:11,color:"#4ade80",fontWeight:600}}>✅ App</div>
              : installPrompt
                ? <button onClick={async()=>{installPrompt.prompt();const r=await installPrompt.userChoice;if(r.outcome==="accepted")setAppInstalled(true);setInstallPrompt(null);}}
                    style={{background:"rgba(255,255,255,.15)",border:"1px solid rgba(255,255,255,.3)",borderRadius:8,padding:"4px 8px",cursor:"pointer",fontSize:11,color:"white",fontWeight:700,animation:"pulse-border 2s infinite"}}
                    title="Installer l'application">
                    📲 Installer
                  </button>
                : <button onClick={()=>{
                    const isIOS=/iPad|iPhone|iPod/.test(navigator.userAgent);
                    if(isIOS){alert("Sur iPhone :\n1. Appuyez sur le bouton Partager (□↑)\n2. Sélectionnez \"Sur l'écran d'accueil\"\n3. Appuyez sur Ajouter ✅");}
                    else{alert("Pour installer l'app :\nOuvrez ce site dans Chrome, puis menu ⋮ → \"Ajouter à l'écran d'accueil\"");}
                  }}
                    style={{background:"rgba(255,255,255,.1)",border:"1px solid rgba(255,255,255,.2)",borderRadius:8,padding:"4px 8px",cursor:"pointer",fontSize:11,color:"rgba(255,255,255,.7)",fontWeight:600}}
                    title="Comment installer">
                    📱
                  </button>}
            <button onClick={()=>setDm(v=>!v)} style={{background:"rgba(255,255,255,.1)",border:"1px solid rgba(255,255,255,.2)",borderRadius:8,padding:"4px 8px",cursor:"pointer",fontSize:14,color:"white"}} title="Thème">
              {dm?"☀️":"🌙"}
            </button>
          </div>
        </div>


        {/* KPIs */}
        <div style={{display:"flex",gap:6,marginBottom:8}}>
          <KPI label="Solde" value={fmt(solde)} color={solde>=0?"#22c55e":"#ef4444"} dm={dm}/>
          <KPI label="Entrées" value={fmt(enc)} color="#3b82f6" dm={dm}/>
          <KPI label="Sorties" value={fmt(dec)} color="#f59e0b" dm={dm}/>
        </div>

        {/* Tabs */}
        <div style={{display:"flex",gap:0,overflowX:"auto",scrollbarWidth:"none"}}>
          {TABS.map(t=>(
            <button key={t.id} onClick={()=>setTab(t.id)}
              style={{padding:"6px 8px",fontSize:11,fontWeight:600,border:"none",cursor:"pointer",whiteSpace:"nowrap",background:tab===t.id?"white":"transparent",color:tab===t.id?"#166534":"rgba(255,255,255,.75)",borderRadius:"7px 7px 0 0",transition:"all .15s",position:"relative"}}
              title={TAB_LABELS[t.id]}>
              {t.label}
              {t.id==="rapport"&&alertCount>0&&<span style={{position:"absolute",top:2,right:2,width:6,height:6,background:"#ef4444",borderRadius:"50%"}}/>}
            </button>))}
        </div>
      </div>

      {/* Tab label */}
      <div style={{background:dm?"#1a2a1a":"#e8f5e9",padding:"6px 14px",fontSize:11,fontWeight:700,color:dm?"#4ade80":"#166534",letterSpacing:".05em",textTransform:"uppercase",flexShrink:0}}>
        {TAB_LABELS[tab]}
      </div>

      {/* Content */}
      <div style={{flex:1,overflowY:"auto",paddingTop:12,background:contentBg}}>
        {tab==="import"    && <TabImport onImport={handleImport} historique={historique} dm={dm}/>}
        {tab==="dashboard" && <TabDashboard ventes={ventes} depenses={depenses} solde={solde} encaissements={enc} decaissements={dec} cotisations={cotisations} dm={dm}/>}
        {tab==="analyse"   && <TabAnalyse ventes={ventes} depenses={depenses} solde={solde} encaissements={enc} dm={dm}/>}
        {tab==="registre"  && <TabRegistre depenses={depenses} ventes={ventes} onDelDep={delDep} onDelVente={delVente} onEditDep={editDep} dm={dm}/>}
        {tab==="saisie"    && <TabSaisie onAddDep={addD} onAddVente={addV} depenses={depenses} ventes={ventes} dm={dm}/>}
        {tab==="rapport"   && <TabRapport ventes={ventes} depenses={depenses} solde={solde} encaissements={enc} decaissements={dec} cotisations={cotisations} dm={dm}/>}
        {tab==="params"    && <TabParametres apiKey={apiKey} setApiKey={setApiKey} dm={dm} onReset={handleReset} savedAt={savedAt}/>}

        {tab==="chat"&&<div style={{padding:"0 14px"}}>
          {msgs.map((m,i)=>(
            <div key={i} style={{display:"flex",justifyContent:m.role==="user"?"flex-end":"flex-start",marginBottom:10,alignItems:"flex-end",gap:7}}>
              {m.role==="assistant"&&<div style={{width:26,height:26,borderRadius:"50%",background:"linear-gradient(135deg,#14532d,#22c55e)",display:"flex",alignItems:"center",justifyContent:"center",fontSize:12,flexShrink:0}}>🌿</div>}
              <div style={{maxWidth:"82%",padding:"9px 13px",borderRadius:m.role==="user"?"16px 16px 3px 16px":"3px 16px 16px 16px",background:m.role==="user"?"linear-gradient(135deg,#166534,#15803d)":dm?"#1e293b":"white",color:m.role==="user"?"white":dm?"#f1f5f9":"#111",fontSize:13.5,lineHeight:1.6,boxShadow:"0 2px 8px rgba(0,0,0,.1)"}} dangerouslySetInnerHTML={{__html:md(m.content)}}/>
              {m.role==="user"&&<div style={{width:26,height:26,borderRadius:"50%",background:"#e5e7eb",display:"flex",alignItems:"center",justifyContent:"center",fontSize:11,flexShrink:0,fontWeight:700,color:"#374151"}}>V</div>}
            </div>))}
          {loading&&<div style={{display:"flex",alignItems:"flex-end",gap:7,marginBottom:10}}>
            <div style={{width:26,height:26,borderRadius:"50%",background:"linear-gradient(135deg,#14532d,#22c55e)",display:"flex",alignItems:"center",justifyContent:"center",fontSize:12}}>🌿</div>
            <div style={{background:dm?"#1e293b":"white",borderRadius:"3px 16px 16px 16px",padding:"11px 16px",boxShadow:"0 2px 8px rgba(0,0,0,.1)"}}>
              <div style={{display:"flex",gap:5}}>{[0,.2,.4].map((d,i)=><div key={i} style={{width:7,height:7,borderRadius:"50%",background:"#16a34a",animation:`pulse 1.2s ${d}s ease-in-out infinite`}}/>)}</div>
            </div>
          </div>}
          <div ref={endRef}/>
        </div>}
      </div>

      {/* Chat input */}
      {tab==="chat"&&<>
        <div style={{padding:"5px 14px 3px",borderTop:`1px solid ${dm?"#1e293b":"#f0f0f0"}`,background:dm?"#1e293b":"white"}}>
          <div style={{display:"flex",gap:5,overflowX:"auto",paddingBottom:4,scrollbarWidth:"none"}}>
            {QUICK.map(q=>(
              <button key={q.label} onClick={()=>send(q.label)} disabled={loading}
                style={{border:`1px solid ${dm?"#334155":"#e5e7eb"}`,borderRadius:20,padding:"4px 11px",fontSize:11,fontWeight:500,color:dm?"#e2e8f0":"#374151",background:dm?"#1e293b":"white",cursor:"pointer",whiteSpace:"nowrap",opacity:loading?.5:1}}>
                {q.icon} {q.label}
              </button>))}
          </div>
        </div>
        <div style={{padding:"7px 14px 12px",background:dm?"#1e293b":"white",boxShadow:"0 -2px 12px rgba(0,0,0,.07)"}}>
          {error&&<div style={{fontSize:11,color:"#dc2626",marginBottom:6,padding:"4px 8px",background:"#fef2f2",borderRadius:6}}>⚠️ Mode hors-ligne activé</div>}
          <div style={{display:"flex",gap:8,alignItems:"center"}}>
            <input ref={inputRef} value={input} onChange={e=>setInput(e.target.value)}
              onKeyDown={e=>{if(e.key==="Enter"&&!e.shiftKey){e.preventDefault();send();}}}
              placeholder="Posez votre question financière..."
              disabled={loading}
              style={{flex:1,padding:"10px 16px",borderRadius:24,border:`1.5px solid ${dm?"#334155":"#e5e7eb"}`,fontSize:13.5,outline:"none",background:dm?"#0f172a":"#f9fafb",color:dm?"#f1f5f9":"#111",transition:"border-color .2s"}}
              onFocus={e=>e.target.style.borderColor="#16a34a"}
              onBlur={e=>e.target.style.borderColor=dm?"#334155":"#e5e7eb"}/>
            <button onClick={()=>send()} disabled={loading||!input.trim()}
              style={{width:40,height:40,borderRadius:"50%",border:"none",cursor:"pointer",background:input.trim()&&!loading?"linear-gradient(135deg,#166534,#22c55e)":"#e5e7eb",color:input.trim()&&!loading?"white":"#9ca3af",fontSize:17,display:"flex",alignItems:"center",justifyContent:"center",flexShrink:0,transition:"all .2s",boxShadow:input.trim()&&!loading?"0 2px 8px rgba(22,101,52,.4)":"none"}}>
              ↑
            </button>
          </div>
        </div>
      </>}

      <style>{`
        @keyframes pulse{0%,100%{opacity:.3;transform:scale(.85)}50%{opacity:1;transform:scale(1)}}
        @keyframes slideDown{from{opacity:0;transform:translateY(-8px)}to{opacity:1;transform:translateY(0)}}
        @keyframes popIn{from{opacity:0;transform:scale(.9)}to{opacity:1;transform:scale(1)}}
        ::-webkit-scrollbar{width:4px}::-webkit-scrollbar-thumb{background:#d1d5db;border-radius:4px}
        button:active{transform:scale(.97)}
        button{transition:all .15s}
      `}</style>
    </div>
  );
}
