// Stage 1: DATA SECTIONS of the Complete Reference, generated fresh from the dashboard.
// Produces per-account holdings tables (correct pillar assignments), pillar summaries,
// income summary, PIMCO suite, Pillar 2/3 holdings, crypto. NO hand-maintained content here.
const { Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, AlignmentType,
        WidthType, ShadingType, BorderStyle, VerticalAlign } = require('docx');
const fs = require('fs');
const { loadData, computeSummary, computeAllInIncome, fmtMoney, fmtShares, fmtPct,
        posVal, posInc, posYield } = require('./lib.js');

const data = loadData();
const s = computeSummary(data);
const ai = computeAllInIncome(data);

const NAVY='1F3864', TEAL='0D6B52', PURPLE='534AB7', BLUE='185FA5', GRAY='5A5E6B', LIGHT='F5F5F3', GOLD='B8860B';
const border = { style: BorderStyle.SINGLE, size: 1, color: 'CCCCCC' };
const borders = { top: border, bottom: border, left: border, right: border };

function cell(text, opts = {}) {
  const { bold=false, color='000000', fill=null, width=1500, align=AlignmentType.LEFT, size=17, italics=false } = opts;
  return new TableCell({
    borders, width: { size: width, type: WidthType.DXA },
    shading: fill ? { fill, type: ShadingType.CLEAR } : undefined,
    margins: { top: 55, bottom: 55, left: 110, right: 110 },
    verticalAlign: VerticalAlign.CENTER,
    children: [new Paragraph({ alignment: align, children: [new TextRun({ text: String(text), bold, color, size, font: 'Calibri', italics })] })]
  });
}
const R = AlignmentType.RIGHT, L = AlignmentType.LEFT;
function headerRow(cells, widths, fill='EEEEEE') { return new TableRow({ children: cells.map((t,i)=>cell(t,{bold:true,fill,width:widths[i],size:16, align: i===0?L:R})) }); }
function row(cells, widths, opts=[]) { return new TableRow({ children: cells.map((t,i)=>cell(t,{width:widths[i], align:i===0?L:R, ...(opts[i]||{})})) }); }
function table(widths, rows) { return new Table({ width:{size:widths.reduce((a,b)=>a+b,0),type:WidthType.DXA}, columnWidths:widths, rows }); }
function h1(text, color=NAVY) { return new Paragraph({ children:[new TextRun({text,bold:true,size:26,color,font:'Calibri'})], spacing:{before:240,after:100} }); }
function h2(text, color=NAVY) { return new Paragraph({ children:[new TextRun({text,bold:true,size:21,color,font:'Calibri'})], spacing:{before:160,after:80} }); }
function sub(text) { return new Paragraph({ children:[new TextRun({text,size:17,color:GRAY,font:'Calibri'})], spacing:{after:120} }); }
function spacer(h=80) { return new Paragraph({ children:[new TextRun({text:'',size:8})], spacing:{after:h} }); }

const notesMap = {
  'O':'Net lease REIT — monthly','PTY':'PIMCO credit CEF — monthly','ET':'Midstream MLP (K-1) · UBTI watch','ARCC':'BDC — middle market',
  'SPG':'Mall REIT — premier','IRM':'Storage REIT','MAIN':'BDC — LMM','OKE':'Nat gas pipeline','DLR':'Data center REIT',
  'LADR':'Commercial mortgage REIT','STAG':'Industrial REIT — quarterly','IIPR':'Cannabis REIT','PBA':'Canadian pipeline (1099)',
  'UTF':'Infrastructure CEF — monthly','BME':'Healthcare CEF','SCHD':'Dividend ETF','PDO':'PIMCO multi-sector — monthly',
  'WPC':'Net lease REIT','VICI':'Gaming REIT','DFP':'Preferred CEF','PLD':'Industrial REIT','SCHZ':'Bond ETF — monthly',
  'BLOK':'Blockchain ETF — annual','DIS':'Semi-annual','NLOP':'Special distributions only','PFFA':'Preferred ETF',
  'BIZD':'BDC basket ETF','GOF':'Multi-sector CEF — monthly','THQ':'Healthcare CEF','AMLP':'MLP ETF — no K-1','AGNC':'Agency mREIT — monthly',
  'BSTZ':'Sci/tech CEF — monthly','JPC':'Preferred CEF','JRI':'Real asset CEF','ABR':'Commercial mortgage REIT','JEPI':'Covered call ETF',
  'BTO':'Financial CEF','UTG':'Utility CEF — monthly','BCX':'Resources CEF','GHY':'Global high yield CEF','JEPQ':'Covered call Nasdaq ETF',
  'THQ':'Healthcare opportunities CEF','THW':'Global healthcare CEF — monthly',
  'PDI':'PIMCO flagship — monthly','EPD':'Midstream MLP (K-1) — ROC distributions, tax-deferred','WES':'Midstream MLP (K-1) — ROC distributions, tax-deferred (hold-to-death)','MDXBX':'MD muni bond — federal AND Maryland state tax-exempt interest','ORCL':'Oracle — Brad employer','TPL':'Texas Pacific Land',
  'SPCX':'SPAC ETF','FDGRX':'Fidelity Growth','VUG':'Vanguard Growth','VTV':'Vanguard Value','SPDW':'Developed mkts','SCHM':'Mid-cap',
  'SCHA':'Small-cap','SCHE':'Emerging mkts','SCHC':'Intl small-cap','GPool':'401k stable value','VGIntl':'Vanguard Total Intl',
  'BREQI1':'401k real estate','WTSCER':'401k TIPS',
};

// Account display order and tax treatment labels
const P1_ACCTS = [
  ['Brad IRA','Traditional — tax-deferred'],
  ['Lisa IRA','Traditional — tax-deferred'],
  ['Brad Roth IRA','Roth — tax-free'],
  ['Lisa HSA','HSA — triple tax-free'],
  ['Brad HSA','HSA — triple tax-free'],
  ['Joint','Taxable account — but see per-holding tax treatment below'],
];

const children = [];

// ---- Title ----
children.push(new Paragraph({ children:[new TextRun({text:'Brad & Lisa Kitchen — Complete Reference',bold:true,size:32,color:NAVY,font:'Calibri'})], spacing:{after:60} }));
children.push(new Paragraph({ children:[new TextRun({text:`Portfolio data as of ${s.asOf} · Confidential · Dashboard is source of truth`,size:18,color:GRAY,font:'Calibri'})], spacing:{after:80} }));
children.push(new Paragraph({ children:[new TextRun({text:'This document is regenerated from the live dashboard on every refresh — the data sections below never go stale.',size:16,color:GRAY,italics:true,font:'Calibri'})], spacing:{after:160} }));

// ---- Investment Portfolio Summary ----
children.push(h1('Investment Portfolio Summary', NAVY));
const grandTotal = s.grandTotal;
const w1 = [2800, 1900, 1900, 1900, 1400];
children.push(table(w1, [
  headerRow(['Pillar / Category','Value','Income/yr','Income/mo','% of total'], w1),
  row(['Pillar 1 — Income', fmtMoney(s.p1Val), fmtMoney(s.p1Inc), fmtMoney(s.p1Inc/12), fmtPct(s.p1Val/s.investTotal*100)], w1, [{bold:true,color:TEAL}]),
  row(['Pillar 2 — Growth (401k)', fmtMoney(s.p2Val), '—', '—', fmtPct(s.p2Val/s.investTotal*100)], w1, [{bold:true,color:PURPLE}]),
  row(['Pillar 3 — Health/LTC', fmtMoney(s.p3Val), fmtMoney(ai.p3Inc)+' (swept→P1)', fmtMoney(ai.p3Inc/12), fmtPct(s.p3Val/s.investTotal*100)], w1, [{bold:true,color:BLUE}]),
  row(['Three Pillars Subtotal', fmtMoney(s.investTotal), fmtMoney(s.p1Inc), fmtMoney(s.p1Inc/12), '100%'], w1, [{bold:true}]),
  row(['Cap One Savings', fmtMoney(s.capOne.balance), fmtMoney(s.capOneInc)+` (${fmtPct(s.capOne.apy*100)})`, fmtMoney(s.capOneInc/12), '—'], w1),
  row(['Crypto (speculative)', fmtMoney(s.crypto), '—', '—', '—'], w1),
  row(['Grand Total', fmtMoney(grandTotal), '', '', ''], w1, [{bold:true,fill:LIGHT,color:NAVY}]),
]));

// ---- Income Summary ----
children.push(h1('Income Summary', TEAL));
const allInInc = s.combinedInc + ai.p2p3Inc;
const w2 = [4400, 2400, 2400];
children.push(table(w2, [
  headerRow(['Income Source','Annual','Monthly'], w2),
  row(['Pillar 1 portfolio income', fmtMoney(s.p1Inc), fmtMoney(s.p1Inc/12)], w2),
  row(['Cap One interest', fmtMoney(s.capOneInc), fmtMoney(s.capOneInc/12)], w2),
  row(['Combined (Pillar 1 + Cap One)', fmtMoney(s.combinedInc), fmtMoney(s.combinedMo)], w2, [{bold:true,color:TEAL},{bold:true,color:TEAL},{bold:true,color:TEAL}]),
  row(['Pillar 2/3 divs (swept to P1)', fmtMoney(ai.p2p3Inc), fmtMoney(ai.p2p3Inc/12)], w2),
  row(['Total All-In Income', fmtMoney(allInInc), fmtMoney(allInInc/12)], w2, [{bold:true,fill:LIGHT},{bold:true,fill:LIGHT},{bold:true,fill:LIGHT}]),
]));

// ---- Pillar 1 per-account holdings tables ----
children.push(h1('Pillar 1 — Income Portfolio (by account)', TEAL));
const wA = [1300, 2900, 800, 1000, 1200, 900, 900];
for (const [acct, taxlabel] of P1_ACCTS) {
  const holds = data.holdings.filter(p => p.acct === acct && p.pillar === 1)
                             .sort((a,b)=>posInc(b)-posInc(a));
  if (!holds.length) continue;
  const acctVal = holds.reduce((t,p)=>t+posVal(p),0);
  const acctInc = holds.reduce((t,p)=>t+posInc(p),0);
  children.push(h2(`${acct} — ${fmtMoney(acctVal)} · ${fmtMoney(acctInc)}/yr (${fmtMoney(acctInc/12)}/mo)`, NAVY));
  children.push(sub(taxlabel));
  const rows = [ headerRow(['Ticker','Name / Note','Shares','Price','Value','Inc/yr','Inc/mo'], wA) ];
  for (const p of holds) {
    rows.push(row([p.ticker, notesMap[p.ticker]||p.name||'', fmtShares(p.shares), fmtMoney(p.price,2), fmtMoney(posVal(p)), fmtMoney(posInc(p)), fmtMoney(posInc(p)/12)], wA));
  }
  rows.push(row([`${acct} Total`,'','', '', fmtMoney(acctVal), fmtMoney(acctInc), fmtMoney(acctInc/12)], wA, [{bold:true,fill:LIGHT},{},{},{},{bold:true,fill:LIGHT},{bold:true,fill:LIGHT},{bold:true,fill:LIGHT}]));
  children.push(table(wA, rows));
  if (acct === 'Joint') {
    children.push(new Paragraph({ children:[new TextRun({ text:'Tax note: though this is a taxable account, MDXBX pays municipal-bond interest exempt from both federal AND Maryland state tax (home-state muni), and EPD (a K-1 MLP) distributes largely return-of-capital that is tax-deferred until sale. Only the ORCL dividends are ordinary taxable income here. This is why the Joint account contributes little to MAGI — see the retirement tax section below.', size:15, italics:true, color:GRAY, font:'Calibri' })], spacing:{ before:40, after:120 } }));
  }
}

// ---- Pillar 2 holdings ----
children.push(h1('Pillar 2 — Growth / 401k', PURPLE));
const p2 = data.holdings.filter(p=>p.pillar===2).sort((a,b)=>posVal(b)-posVal(a));
const wP2 = [1500, 3600, 1100, 1300, 1400];
const p2rows = [ headerRow(['Ticker','Name / Note','Shares','Price','Value'], wP2) ];
for (const p of p2) p2rows.push(row([p.ticker, notesMap[p.ticker]||p.name||'', fmtShares(p.shares), fmtMoney(p.price,2), fmtMoney(posVal(p))], wP2));
p2rows.push(row(['Pillar 2 Total','','','', fmtMoney(s.p2Val)], wP2, [{bold:true,fill:LIGHT},{},{},{},{bold:true,fill:LIGHT}]));
children.push(table(wP2, p2rows));

// ---- Pillar 3 holdings ----
children.push(h1('Pillar 3 — Health / LTC Self-Insurance', BLUE));
children.push(sub('Dividends are swept to Pillar 1 — projections use price-only growth.'));
const p3 = data.holdings.filter(p=>p.pillar===3).sort((a,b)=>posVal(b)-posVal(a));
const wP3 = [1300, 2700, 900, 1100, 1200, 900, 900];
const p3rows = [ headerRow(['Ticker','Name / Note','Shares','Price','Value','Div/yr','Div/mo'], wP3) ];
for (const p of p3) p3rows.push(row([p.ticker, notesMap[p.ticker]||p.name||'', fmtShares(p.shares), fmtMoney(p.price,2), fmtMoney(posVal(p)), fmtMoney(posInc(p)), fmtMoney(posInc(p)/12)], wP3));
p3rows.push(row(['Pillar 3 Total','','','', fmtMoney(s.p3Val), fmtMoney(ai.p3Inc), fmtMoney(ai.p3Inc/12)], wP3, [{bold:true,fill:LIGHT},{},{},{},{bold:true,fill:LIGHT},{bold:true,fill:LIGHT},{bold:true,fill:LIGHT}]));
children.push(table(wP3, p3rows));

// ---- PIMCO Suite Summary (data-driven) ----
const pimco = ['PDI','PDO','PTY','PDX'];
const pimcoHoldings = data.holdings.filter(p=>pimco.includes(p.ticker));
if (pimcoHoldings.length) {
  const pimcoInc = pimcoHoldings.reduce((t,p)=>t+posInc(p),0);
  const pimcoVal = pimcoHoldings.reduce((t,p)=>t+posVal(p),0);
  children.push(h1(`PIMCO Suite — ${fmtMoney(pimcoInc)}/yr (${fmtMoney(pimcoInc/12)}/mo)`, NAVY));
  const wPi = [1300, 2300, 1300, 1300, 1300];
  const pirows = [ headerRow(['Ticker','Account','Value','Inc/yr','Inc/mo'], wPi) ];
  for (const p of pimcoHoldings.sort((a,b)=>posInc(b)-posInc(a)))
    pirows.push(row([p.ticker, p.acct, fmtMoney(posVal(p)), fmtMoney(posInc(p)), fmtMoney(posInc(p)/12)], wPi));
  pirows.push(row(['PIMCO Total','', fmtMoney(pimcoVal), fmtMoney(pimcoInc), fmtMoney(pimcoInc/12)], wPi, [{bold:true,fill:LIGHT},{},{bold:true,fill:LIGHT},{bold:true,fill:LIGHT},{bold:true,fill:LIGHT}]));
  children.push(table(wPi, pirows));
}

// ---- Crypto ----
children.push(h1('Crypto Holdings (speculative)', GOLD));
children.push(sub(`Total ~${fmtMoney(s.crypto)} · not part of retirement income plan`));

// ═══════════════════════════════════════════════════════════════
// EXPOSURE MAP — classification from exposure.json, dollars/percentages computed live
// ═══════════════════════════════════════════════════════════════
function renderExposure(children) {
  if (!fs.existsSync('./exposure.json')) return;
  const ex = JSON.parse(fs.readFileSync('./exposure.json','utf8'));
  const valBy = {};
  for (const p of data.holdings) valBy[p.ticker] = (valBy[p.ticker]||0) + posVal(p);
  const inv = s.investTotal;
  const k = v => '$' + (v/1000).toFixed(1) + 'K';
  const span = (text, fill, bold, color) => new TableCell({
    borders, columnSpan: 5, width: { size: 10800, type: WidthType.DXA },
    shading: { fill, type: ShadingType.CLEAR }, margins: { top: 60, bottom: 60, left: 110, right: 110 },
    children: [new Paragraph({ children:[new TextRun({ text, bold, color: color||'000000', size: 17, font:'Calibri' })] })]
  });
  children.push(new Paragraph({ children:[new TextRun({text:'',size:8})], spacing:{after:0}, pageBreakBefore:true }));
  children.push(h1(ex.title, NAVY));
  children.push(sub(`Live from the dashboard as of ${s.asOf} · % = share of invested assets (${fmtMoney(inv)})`));
  children.push(new Paragraph({ children:[new TextRun({text:ex.summary,size:17,font:'Calibri'})], spacing:{after:100} }));
  children.push(new Paragraph({ children:[new TextRun({text:'New-money rule: ',bold:true,size:17,color:NAVY,font:'Calibri'}), new TextRun({text:ex.newMoneyRule,size:17,font:'Calibri'})], spacing:{after:120} }));
  const w = [2100, 4600, 1200, 900, 2000];
  const seen = new Set();
  const rows = [ headerRow(['Group','Holdings (value)','Value','% invested','—'], w) ];
  rows.pop();
  rows.push(new TableRow({ children: ['Group','Holdings (value)','Value','% invested','Note'].map((t,i)=>cell(t,{bold:true,fill:'EEEEEE',width:w[i],size:16,align:(i===2||i===3)?R:L})) }));
  for (const t of ex.tiers) {
    const tickers = t.groups.flatMap(g=>g.tickers);
    const tv = tickers.reduce((a,x)=>a+(valBy[x]||0),0);
    tickers.forEach(x=>seen.add(x));
    rows.push(new TableRow({ children:[ span(`${t.label}  ·  ${k(tv)}  ·  ${fmtPct(tv/inv*100)} of invested  —  ${t.guidance}`, t.fill, true, '000000') ] }));
    for (const g of t.groups) {
      const items = g.tickers.filter(x=>(valBy[x]||0)>0.5).sort((a,b)=>valBy[b]-valBy[a]);
      const gv = items.reduce((a,x)=>a+valBy[x],0);
      const list = items.map(x=>`${x} ${k(valBy[x])}`).join(' · ');
      rows.push(new TableRow({ children:[
        cell(g.name,{bold:true,width:w[0],size:15}), cell(list,{width:w[1],size:15}),
        cell(fmtMoney(gv),{width:w[2],size:15,align:R}), cell(fmtPct(gv/inv*100),{width:w[3],size:15,align:R}),
        cell(g.note||'',{width:w[4],size:14,color:GRAY,italics:true}) ] }));
    }
  }
  const unclassified = Object.keys(valBy).filter(x=>!seen.has(x) && valBy[x]>0.5).sort((a,b)=>valBy[b]-valBy[a]);
  if (unclassified.length) {
    const uv = unclassified.reduce((a,x)=>a+valBy[x],0);
    rows.push(new TableRow({ children:[ span(`UNCLASSIFIED — add to exposure.json  ·  ${k(uv)}  ·  ${fmtPct(uv/inv*100)}`, 'FFFF99', true, 'C00000') ] }));
    rows.push(new TableRow({ children:[ cell('New / unlisted',{bold:true,width:w[0],size:15,color:'C00000'}), cell(unclassified.map(x=>`${x} ${k(valBy[x])}`).join(' · '),{width:w[1],size:15,color:'C00000'}), cell(fmtMoney(uv),{width:w[2],size:15,align:R}), cell(fmtPct(uv/inv*100),{width:w[3],size:15,align:R}), cell('Assign a tier',{width:w[4],size:14,color:'C00000'}) ] }));
  }
  children.push(table(w, rows));
  children.push(spacer(60));
  children.push(new Paragraph({ children:[new TextRun({text:ex.disclaimer,size:15,italics:true,color:GRAY,font:'Calibri'})], spacing:{after:120} }));
}
renderExposure(children);

// ═══════════════════════════════════════════════════════════════
// NARRATIVE RENDERER — appends hand-maintained narrative.json below the data
// ═══════════════════════════════════════════════════════════════
function renderNarrative(children) {
  if (!fs.existsSync('./narrative.json')) return;
  const nar = JSON.parse(fs.readFileSync('./narrative.json','utf8'));
  const { liveTokens, fillTokens } = require('./lib.js');
  const live = liveTokens(require('./lib.js').loadData());
  for (const b of nar.blocks) {   // swap {TOKENS} for live dashboard figures
    if (b.text) b.text = fillTokens(b.text, live);
    if (b.rows) b.rows = b.rows.map(r => r.map(t => fillTokens(t, live)));
  }
  children.push(new Paragraph({ children:[new TextRun({text:'',size:8})], spacing:{after:200}, pageBreakBefore:true }));
  for (const b of nar.blocks) {
    if (b.type === 'h1') children.push(h1(b.text, NAVY));
    else if (b.type === 'h2') children.push(h2(b.text, NAVY));
    else if (b.type === 'p') {
      const hasVerify = b.text.includes('[VERIFY');
      children.push(new Paragraph({ children:[new TextRun({text:b.text, size:17, bold:b.bold||false,
        color: hasVerify ? 'C00000' : '000000', font:'Calibri'})], spacing:{after:120} }));
    }
    else if (b.type === 'table') {
      const rows = [ headerRow(b.header, b.widths) ];
      for (const r of b.rows) {
        const cells = r.map((t,i)=> {
          const hasVerify = String(t).includes('[VERIFY');
          return cell(t, { width:b.widths[i], align: i===0?L:L, size:15,
                           color: hasVerify ? 'C00000' : '000000' });
        });
        rows.push(new TableRow({ children: cells }));
      }
      children.push(table(b.widths, rows));
      children.push(spacer(60));
    }
  }
}
renderNarrative(children);

const doc = new Document({ sections:[{ properties:{ page:{ margin:{ top:720,bottom:720,left:720,right:720 } } }, children }] });
Packer.toBuffer(doc).then(buf => {
  fs.writeFileSync('Kitchen Complete Reference.docx', buf);
  console.log('✓ Combined Complete Reference written');
});
