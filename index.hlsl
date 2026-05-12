<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8"/>
<meta name="viewport" content="width=device-width,initial-scale=1"/>
<title>SHAM LAL — Business Intelligence Agent</title>
<link rel="preconnect" href="https://fonts.googleapis.com"/>
<link href="https://fonts.googleapis.com/css2?family=Playfair+Display:wght@600;700&family=DM+Sans:wght@300;400;500;600&display=swap" rel="stylesheet"/>
<link rel="stylesheet" href="https://cdn.jsdelivr.net/npm/@tabler/icons-webfont@2.44.0/tabler-icons.min.css"/>
<script src="https://cdnjs.cloudflare.com/ajax/libs/PapaParse/5.4.1/papaparse.min.js"></script>
<script src="https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js"></script>
<script src="https://cdnjs.cloudflare.com/ajax/libs/Chart.js/4.4.1/chart.umd.js"></script>
<style>
*{box-sizing:border-box;margin:0;padding:0}
:root{
  --bg:#0f1117;--card:#1a1d27;--card2:#21253a;--border:rgba(255,255,255,.08);--border2:rgba(255,255,255,.15);
  --text:#f0f2ff;--text2:#9ba3c9;--text3:#5a6180;
  --blue:#4f8ef7;--green:#2dd4a0;--red:#f7566a;--amber:#f7c04f;--purple:#a78bfa;
  --blue-bg:rgba(79,142,247,.12);--green-bg:rgba(45,212,160,.12);--red-bg:rgba(247,86,106,.12);--amber-bg:rgba(247,192,79,.12);
  --font:'DM Sans',sans-serif;--font-display:'Playfair Display',serif;
  --radius:14px;--radius-sm:8px;
}
body{font-family:var(--font);background:var(--bg);color:var(--text);min-height:100vh;line-height:1.6}
.hidden{display:none!important}

/* SCROLLBAR */
::-webkit-scrollbar{width:5px;height:5px}
::-webkit-scrollbar-track{background:transparent}
::-webkit-scrollbar-thumb{background:var(--border2);border-radius:10px}

/* ── SCREEN 1: API KEY ── */
#screen-key{min-height:100vh;display:flex;align-items:center;justify-content:center;padding:2rem;background:radial-gradient(ellipse at 20% 50%,rgba(79,142,247,.08) 0%,transparent 60%),radial-gradient(ellipse at 80% 20%,rgba(167,139,250,.06) 0%,transparent 50%),var(--bg)}
.key-card{width:100%;max-width:480px;background:var(--card);border:1px solid var(--border2);border-radius:24px;padding:3rem 2.5rem;text-align:center}
.key-logo{font-family:var(--font-display);font-size:26px;color:var(--text);margin-bottom:.25rem}
.key-logo span{color:var(--blue)}
.key-tagline{font-size:13px;color:var(--text3);margin-bottom:2.5rem}
.key-label{font-size:12px;color:var(--text2);text-align:left;margin-bottom:6px;font-weight:500}
.key-input-wrap{position:relative;margin-bottom:1rem}
.key-input{width:100%;padding:14px 44px 14px 16px;background:rgba(255,255,255,.04);border:1px solid var(--border2);border-radius:var(--radius-sm);color:var(--text);font-size:14px;font-family:var(--font);outline:none;transition:border .2s}
.key-input:focus{border-color:var(--blue)}
.key-toggle{position:absolute;right:12px;top:50%;transform:translateY(-50%);background:none;border:none;cursor:pointer;color:var(--text3);font-size:18px}
.key-btn{width:100%;padding:14px;background:var(--blue);border:none;border-radius:var(--radius-sm);color:#fff;font-size:15px;font-weight:600;cursor:pointer;font-family:var(--font);transition:opacity .2s;display:flex;align-items:center;justify-content:center;gap:8px}
.key-btn:hover{opacity:.88}
.key-note{font-size:11px;color:var(--text3);margin-top:1rem;display:flex;align-items:center;justify-content:center;gap:4px}
.key-link{color:var(--blue);text-decoration:none;font-size:12px;display:block;margin-top:1.25rem}

/* ── SCREEN 2: CATEGORY ── */
#screen-cat{min-height:100vh;padding:2rem;background:var(--bg)}
.cat-header{text-align:center;margin-bottom:3rem;padding-top:1rem}
.cat-title{font-family:var(--font-display);font-size:32px;margin-bottom:.5rem}
.cat-title span{color:var(--blue)}
.cat-sub{color:var(--text2);font-size:15px}
.cat-grid{display:grid;grid-template-columns:repeat(auto-fit,minmax(220px,1fr));gap:1rem;max-width:900px;margin:0 auto}
.cat-card{background:var(--card);border:1px solid var(--border);border-radius:var(--radius);padding:1.75rem 1.5rem;cursor:pointer;transition:all .2s;position:relative;overflow:hidden}
.cat-card::before{content:'';position:absolute;inset:0;opacity:0;transition:opacity .2s}
.cat-card:hover{border-color:var(--border2);transform:translateY(-2px)}
.cat-card:hover::before{opacity:1}
.cat-card.retail::before{background:radial-gradient(circle at 100% 0%,rgba(79,142,247,.08),transparent 60%)}
.cat-card.restaurant::before{background:radial-gradient(circle at 100% 0%,rgba(247,192,79,.08),transparent 60%)}
.cat-card.ecommerce::before{background:radial-gradient(circle at 100% 0%,rgba(45,212,160,.08),transparent 60%)}
.cat-card.factory::before{background:radial-gradient(circle at 100% 0%,rgba(167,139,250,.08),transparent 60%)}
.cat-card.pharmacy::before{background:radial-gradient(circle at 100% 0%,rgba(247,86,106,.08),transparent 60%)}
.cat-card.construction::before{background:radial-gradient(circle at 100% 0%,rgba(247,192,79,.08),transparent 60%)}
.cat-card.clothing::before{background:radial-gradient(circle at 100% 0%,rgba(247,86,106,.08),transparent 60%)}
.cat-card.education::before{background:radial-gradient(circle at 100% 0%,rgba(45,212,160,.08),transparent 60%)}
.cat-icon{font-size:32px;margin-bottom:1rem;display:block}
.cat-name{font-size:16px;font-weight:600;margin-bottom:.35rem}
.cat-desc{font-size:12px;color:var(--text3);line-height:1.5}
.cat-chips{display:flex;flex-wrap:wrap;gap:4px;margin-top:.75rem}
.cat-chip{font-size:10px;padding:2px 7px;border-radius:20px;background:rgba(255,255,255,.06);color:var(--text3);border:1px solid var(--border)}
.top-bar-cat{display:flex;align-items:center;justify-content:space-between;max-width:900px;margin:0 auto 2rem;flex-wrap:wrap;gap:8px}
.analyst-badge{display:flex;align-items:center;gap:8px;background:var(--card);border:1px solid var(--border);border-radius:30px;padding:6px 14px 6px 8px}
.analyst-av{width:28px;height:28px;border-radius:50%;background:var(--blue);display:flex;align-items:center;justify-content:center;font-size:12px;font-weight:700;color:#fff}
.analyst-name{font-size:12px;font-weight:500;color:var(--text)}
.analyst-title{font-size:10px;color:var(--text3)}
.lang-toggle{display:flex;background:var(--card);border:1px solid var(--border);border-radius:30px;overflow:hidden}
.lang-btn{padding:6px 14px;font-size:12px;font-weight:500;cursor:pointer;border:none;background:transparent;color:var(--text3);font-family:var(--font);transition:all .15s}
.lang-btn.active{background:var(--blue);color:#fff}

/* ── SCREEN 3: DASHBOARD ── */
#screen-dash{min-height:100vh;display:flex;flex-direction:column}
.dash-top{background:var(--card);border-bottom:1px solid var(--border);padding:.75rem 1.5rem;display:flex;align-items:center;gap:12px;flex-wrap:wrap;position:sticky;top:0;z-index:100}
.dash-back{background:none;border:1px solid var(--border);border-radius:var(--radius-sm);padding:6px 12px;color:var(--text2);cursor:pointer;font-size:13px;display:flex;align-items:center;gap:5px;font-family:var(--font)}
.dash-back:hover{background:rgba(255,255,255,.05);color:var(--text)}
.dash-cat-badge{display:flex;align-items:center;gap:6px;font-size:13px;font-weight:600;color:var(--text)}
.dash-file{font-size:12px;color:var(--text3);flex:1}
.dash-actions{display:flex;gap:6px;margin-left:auto;flex-wrap:wrap}
.action-btn{padding:6px 14px;border-radius:var(--radius-sm);font-size:12px;font-weight:500;cursor:pointer;border:1px solid var(--border);background:transparent;color:var(--text2);font-family:var(--font);display:flex;align-items:center;gap:5px;transition:all .15s;white-space:nowrap}
.action-btn:hover{background:rgba(255,255,255,.05);color:var(--text)}
.action-btn.primary{background:var(--blue);border-color:var(--blue);color:#fff}
.action-btn.primary:hover{opacity:.88}
.dash-lang{display:flex;background:rgba(255,255,255,.04);border:1px solid var(--border);border-radius:20px;overflow:hidden}
.dlang-btn{padding:4px 12px;font-size:11px;font-weight:500;cursor:pointer;border:none;background:transparent;color:var(--text3);font-family:var(--font);transition:all .15s}
.dlang-btn.active{background:var(--blue);color:#fff}

.dash-nav{display:flex;background:var(--card);border-bottom:1px solid var(--border);padding:0 1.5rem;overflow-x:auto;scrollbar-width:none}
.dash-nav::-webkit-scrollbar{display:none}
.nav-t{padding:12px 16px;font-size:13px;cursor:pointer;border-bottom:2px solid transparent;color:var(--text3);white-space:nowrap;margin-bottom:-1px;display:flex;align-items:center;gap:6px;transition:all .15s;border:none;background:transparent;font-family:var(--font)}
.nav-t i{font-size:14px}
.nav-t.active{border-bottom:2px solid var(--blue);color:var(--text);font-weight:500}
.nav-t:hover:not(.active){color:var(--text2)}

.dash-body{flex:1;padding:1.5rem;max-width:1100px;width:100%;margin:0 auto}

/* CARDS */
.card{background:var(--card);border:1px solid var(--border);border-radius:var(--radius);padding:1.25rem}
.card-title{font-size:13px;font-weight:500;color:var(--text2);margin-bottom:1rem;display:flex;align-items:center;gap:6px}
.card-title i{font-size:14px}

/* KPI GRID */
.kpi-grid{display:grid;grid-template-columns:repeat(auto-fit,minmax(150px,1fr));gap:10px;margin-bottom:1.25rem}
.kpi{background:var(--card);border:1px solid var(--border);border-radius:var(--radius);padding:1.1rem 1.25rem;position:relative;overflow:hidden;transition:border .2s}
.kpi:hover{border-color:var(--border2)}
.kpi-label{font-size:11px;color:var(--text3);text-transform:uppercase;letter-spacing:.06em;margin-bottom:.5rem;font-weight:500}
.kpi-value{font-size:24px;font-weight:600;line-height:1;margin-bottom:.4rem}
.kpi-sub{font-size:12px;display:flex;align-items:center;gap:4px}
.kpi-glow{position:absolute;top:-20px;right:-20px;width:80px;height:80px;border-radius:50%;opacity:.06;filter:blur(20px)}
.up{color:var(--green)}.down{color:var(--red)}.neu{color:var(--text3)}.warn{color:var(--amber)}

/* TWO COL */
.two-col{display:grid;grid-template-columns:repeat(auto-fit,minmax(300px,1fr));gap:1rem;margin-bottom:1.25rem}
.chart-wrap{position:relative;width:100%}

/* INSIGHTS */
.insight-card{border-radius:var(--radius);padding:1.1rem 1.25rem;margin-bottom:.75rem;border-left:3px solid}
.insight-card.critical{background:var(--red-bg);border-left-color:var(--red)}
.insight-card.warning{background:var(--amber-bg);border-left-color:var(--amber)}
.insight-card.good{background:var(--green-bg);border-left-color:var(--green)}
.insight-card.info{background:var(--blue-bg);border-left-color:var(--blue)}
.insight-tag{font-size:10px;font-weight:700;letter-spacing:.08em;text-transform:uppercase;margin-bottom:.4rem;display:flex;align-items:center;gap:5px}
.insight-title{font-size:14px;font-weight:600;margin-bottom:.35rem}
.insight-body{font-size:13px;color:var(--text2);line-height:1.65}
.insight-action{font-size:12px;font-weight:600;margin-top:.6rem;display:flex;align-items:flex-start;gap:5px}
.insight-action i{font-size:13px;margin-top:1px;flex-shrink:0;color:var(--blue)}

/* NARRATIVE */
.narrative{background:var(--card2);border:1px solid var(--border);border-radius:var(--radius);padding:1.5rem;margin-bottom:1.25rem}
.narrative-head{display:flex;align-items:center;gap:8px;margin-bottom:1rem;font-size:13px;font-weight:600;color:var(--text2)}
.narrative-head i{font-size:16px;color:var(--blue)}
.narrative-text{font-size:14px;line-height:1.85;color:var(--text);font-weight:300}
.narrative-text p{margin-bottom:.85rem}
.narrative-text p:last-child{margin-bottom:0}
.narrative-text strong{font-weight:600;color:var(--text)}
.ai-loading{display:flex;align-items:center;gap:10px;color:var(--text3);font-size:13px;padding:.5rem 0}
.ai-dot{width:6px;height:6px;border-radius:50%;background:var(--blue);animation:aidot 1.4s infinite}
.ai-dot:nth-child(2){animation-delay:.2s}.ai-dot:nth-child(3){animation-delay:.4s}
@keyframes aidot{0%,60%,100%{opacity:.2;transform:scale(.8)}30%{opacity:1;transform:scale(1)}}

/* CHAT */
.chat-area{display:flex;flex-direction:column;height:500px;background:var(--card);border:1px solid var(--border);border-radius:var(--radius);overflow:hidden}
.chat-msgs{flex:1;overflow-y:auto;padding:1rem;display:flex;flex-direction:column;gap:10px}
.chat-msg{max-width:85%;padding:.75rem 1rem;border-radius:12px;font-size:13.5px;line-height:1.65;word-break:break-word}
.chat-msg.user{align-self:flex-end;background:var(--blue);color:#fff;border-radius:12px 12px 3px 12px}
.chat-msg.bot{align-self:flex-start;background:var(--card2);color:var(--text);border-radius:12px 12px 12px 3px;border:1px solid var(--border)}
.chat-msg.bot strong{color:var(--text);font-weight:600}
.chat-msg.thinking{color:var(--text3);font-style:italic}
.chat-footer{padding:.75rem;border-top:1px solid var(--border);background:var(--card)}
.chat-suggestions{display:flex;flex-wrap:wrap;gap:5px;margin-bottom:.6rem}
.chat-chip{font-size:11px;padding:4px 10px;border-radius:20px;background:rgba(255,255,255,.04);border:1px solid var(--border);color:var(--text3);cursor:pointer;transition:all .15s;white-space:nowrap}
.chat-chip:hover{background:rgba(79,142,247,.15);border-color:var(--blue);color:var(--blue)}
.chat-input-row{display:flex;gap:8px}
.chat-in{flex:1;padding:10px 14px;background:rgba(255,255,255,.04);border:1px solid var(--border);border-radius:var(--radius-sm);color:var(--text);font-size:13px;font-family:var(--font);outline:none;transition:border .15s}
.chat-in:focus{border-color:var(--blue)}
.chat-send{padding:10px 18px;background:var(--blue);border:none;border-radius:var(--radius-sm);color:#fff;cursor:pointer;font-size:13px;font-weight:600;font-family:var(--font);display:flex;align-items:center;gap:5px;transition:opacity .15s}
.chat-send:hover{opacity:.88}
.chat-send:disabled{opacity:.4;cursor:not-allowed}

/* DATA TABLE */
.tbl-wrap{overflow:auto;border:1px solid var(--border);border-radius:var(--radius-sm)}
.tbl-scroll{max-height:320px;overflow-y:auto}
table{width:100%;border-collapse:collapse;font-size:12px}
th{background:rgba(255,255,255,.04);padding:8px 12px;text-align:left;font-weight:500;color:var(--text2);white-space:nowrap;position:sticky;top:0;border-bottom:1px solid var(--border);font-size:11px;letter-spacing:.04em}
td{padding:7px 12px;border-bottom:1px solid rgba(255,255,255,.04);color:var(--text2);white-space:nowrap;font-size:12px}
tr:hover td{background:rgba(255,255,255,.02);color:var(--text)}
tr:last-child td{border-bottom:none}

/* UPLOAD */
.upload-section{max-width:600px;margin:0 auto;padding:2rem 0}
.drop-zone{border:2px dashed var(--border2);border-radius:var(--radius);padding:3rem 2rem;text-align:center;cursor:pointer;transition:all .2s;position:relative}
.drop-zone:hover,.drop-zone.over{border-color:var(--blue);background:rgba(79,142,247,.04)}
.drop-zone input{position:absolute;inset:0;opacity:0;cursor:pointer}
.drop-icon{font-size:42px;color:var(--text3);margin-bottom:1rem;display:block}
.drop-title{font-size:17px;font-weight:600;margin-bottom:.5rem}
.drop-sub{font-size:13px;color:var(--text3)}
.drop-fmts{display:flex;justify-content:center;gap:6px;margin-top:1rem;flex-wrap:wrap}
.drop-fmt{font-size:11px;padding:3px 10px;border-radius:20px;background:rgba(255,255,255,.05);border:1px solid var(--border);color:var(--text3)}
.expected-cols{background:rgba(255,255,255,.02);border:1px solid var(--border);border-radius:var(--radius-sm);padding:1rem 1.25rem;margin-top:1.25rem;font-size:13px}
.expected-cols h4{font-size:12px;font-weight:600;color:var(--text2);margin-bottom:.6rem;text-transform:uppercase;letter-spacing:.05em}
.col-tags{display:flex;flex-wrap:wrap;gap:5px}
.col-tag{font-size:11px;padding:3px 9px;border-radius:20px;background:var(--blue-bg);border:1px solid rgba(79,142,247,.2);color:var(--blue)}
.col-tag.optional{background:rgba(255,255,255,.04);border-color:var(--border);color:var(--text3)}
.sample-btn{margin-top:1rem;padding:8px 20px;background:transparent;border:1px solid var(--border2);border-radius:var(--radius-sm);color:var(--text2);font-size:13px;cursor:pointer;font-family:var(--font);transition:all .15s}
.sample-btn:hover{background:rgba(255,255,255,.05);color:var(--text)}

/* WARN BOX */
.warn-box{background:var(--amber-bg);border:1px solid rgba(247,192,79,.2);border-radius:var(--radius-sm);padding:.75rem 1rem;font-size:13px;color:var(--amber);margin-bottom:.75rem;display:flex;gap:8px;align-items:flex-start}
.warn-box i{font-size:15px;flex-shrink:0;margin-top:1px}

/* REPORT PREVIEW */
.report-preview{background:#fff;color:#111;border-radius:var(--radius);padding:3rem;font-family:'DM Sans',sans-serif;max-width:800px;margin:0 auto}
.report-preview .rp-cover{text-align:center;padding-bottom:2rem;border-bottom:2px solid #e5e7eb;margin-bottom:2rem}
.report-preview .rp-logo{font-size:28px;font-weight:700;color:#111;font-family:'Playfair Display',serif}
.report-preview .rp-logo span{color:#185FA5}
.report-preview .rp-client{font-size:20px;font-weight:600;margin:1rem 0 .25rem;color:#111}
.report-preview .rp-period{font-size:14px;color:#555}
.report-preview .rp-meta{display:flex;justify-content:center;gap:2rem;margin-top:1.5rem;font-size:12px;color:#888}
.report-preview .rp-section{margin-bottom:2rem}
.report-preview .rp-section h2{font-size:16px;font-weight:700;color:#111;border-bottom:1px solid #e5e7eb;padding-bottom:.5rem;margin-bottom:1rem;text-transform:uppercase;letter-spacing:.05em;font-family:'DM Sans',sans-serif}
.report-preview .rp-text{font-size:14px;line-height:1.8;color:#333}
.report-preview .rp-kpis{display:grid;grid-template-columns:repeat(3,1fr);gap:1rem;margin:1rem 0}
.report-preview .rp-kpi{background:#f8f9fa;border-radius:8px;padding:.85rem;text-align:center;border:1px solid #e5e7eb}
.report-preview .rp-kpi .lbl{font-size:11px;color:#888;text-transform:uppercase;letter-spacing:.05em;margin-bottom:.35rem}
.report-preview .rp-kpi .val{font-size:22px;font-weight:700;color:#111}
.report-preview .rp-findings{list-style:none;padding:0}
.report-preview .rp-findings li{padding:.6rem 0;border-bottom:1px solid #f0f0f0;font-size:13px;color:#333;display:flex;gap:8px;line-height:1.6}
.report-preview .rp-findings li::before{content:'→';color:#185FA5;font-weight:700;flex-shrink:0}
.report-preview .rp-footer{text-align:center;padding-top:1.5rem;border-top:1px solid #e5e7eb;font-size:12px;color:#888}

/* LOADER */
.global-loader{position:fixed;inset:0;background:rgba(15,17,23,.95);display:flex;align-items:center;justify-content:center;z-index:999;flex-direction:column;gap:12px}
.loader-spin{width:36px;height:36px;border:3px solid var(--border2);border-top-color:var(--blue);border-radius:50%;animation:spin .7s linear infinite}
@keyframes spin{to{transform:rotate(360deg)}}
.loader-text{font-size:14px;color:var(--text2)}

/* LEGEND */
.legend{display:flex;flex-wrap:wrap;gap:10px;margin-bottom:8px;font-size:12px;color:var(--text3)}
.leg{display:flex;align-items:center;gap:5px}
.leg-sq{width:10px;height:10px;border-radius:2px;flex-shrink:0}

/* SEARCH */
.search-row{display:flex;gap:8px;margin-bottom:10px;flex-wrap:wrap}
.search-row input,.search-row select{height:34px;background:rgba(255,255,255,.04);border:1px solid var(--border);border-radius:var(--radius-sm);padding:0 12px;font-size:13px;color:var(--text);font-family:var(--font);outline:none}
.search-row input{flex:1;min-width:140px}
.search-row input:focus,.search-row select:focus{border-color:var(--blue)}

/* DIVIDER */
.divider{height:1px;background:var(--border);margin:1.5rem 0}

/* BADGE */
.badge{font-size:11px;padding:2px 8px;border-radius:20px;display:inline-block;font-weight:500}
.badge-up{background:var(--green-bg);color:var(--green)}
.badge-down{background:var(--red-bg);color:var(--red)}
.badge-warn{background:var(--amber-bg);color:var(--amber)}
.badge-info{background:var(--blue-bg);color:var(--blue)}

/* EMPTY */
.empty{text-align:center;padding:3rem 1rem;color:var(--text3)}
.empty i{font-size:36px;display:block;margin-bottom:.75rem}

/* PRINT */
@media print{
  body{background:#fff;color:#111}
  #screen-key,#screen-cat,.dash-top,.dash-nav,.chat-area,.action-btn,.dash-back{display:none!important}
  .card,.kpi,.insight-card{background:#fff;border-color:#e5e7eb}
  .kpi-value,.insight-title,.narrative-text{color:#111}
  .kpi-label,.card-title,.text2,.text3{color:#555}
}

/* RESPONSIVE */
@media(max-width:600px){
  .dash-body{padding:1rem}
  .kpi-grid{grid-template-columns:repeat(2,1fr)}
  .two-col{grid-template-columns:1fr}
  .cat-grid{grid-template-columns:repeat(2,1fr)}
  .report-preview{padding:1.5rem}
  .report-preview .rp-kpis{grid-template-columns:repeat(2,1fr)}
}
</style>
</head>
<body>

<div id="global-loader" class="global-loader hidden">
  <div class="loader-spin"></div>
  <div class="loader-text" id="loader-text">Analyzing data...</div>
</div>

<!-- ══════════════════════════════════════════
     SCREEN 1: API KEY
══════════════════════════════════════════ -->
<div id="screen-key">
  <div class="key-card">
    <div class="key-logo">SHAM<span>LAL</span></div>
    <div style="font-size:11px;color:var(--text3);margin-bottom:.25rem">Data Analyst · Business Intelligence</div>
    <div class="key-tagline">Professional AI-Powered Business Analytics</div>
    <div class="key-label"><i class="ti ti-key" style="font-size:13px;vertical-align:-1px;margin-right:4px"></i>Your Gemini API Key</div>
    <div class="key-input-wrap">
      <input type="password" class="key-input" id="apiKeyInput" placeholder="Paste your Gemini API key here..."/>
      <button class="key-toggle" onclick="toggleKeyVis()" id="keyToggle"><i class="ti ti-eye" id="keyEyeIcon"></i></button>
    </div>
    <button class="key-btn" onclick="startWithKey()">
      <i class="ti ti-rocket"></i> Start Analyzing
    </button>
    <div class="key-note"><i class="ti ti-shield-lock" style="font-size:13px"></i> Key stays in your browser only — never shared anywhere</div>
    <a href="https://aistudio.google.com/app/apikey" target="_blank" class="key-link">Get free Gemini API key → aistudio.google.com</a>
  </div>
</div>

<!-- ══════════════════════════════════════════
     SCREEN 2: CATEGORY SELECTION
══════════════════════════════════════════ -->
<div id="screen-cat" class="hidden">
  <div style="max-width:900px;margin:0 auto">
    <div class="top-bar-cat">
      <div class="analyst-badge">
        <div class="analyst-av">SL</div>
        <div>
          <div class="analyst-name">SHAM LAL</div>
          <div class="analyst-title">Data Analyst</div>
        </div>
      </div>
      <div class="lang-toggle">
        <button class="lang-btn active" onclick="setLang('en',this)">English</button>
        <button class="lang-btn" onclick="setLang('ur',this)">اردو</button>
      </div>
    </div>
    <div class="cat-header">
      <div class="cat-title">Business <span>Intelligence</span> Agent</div>
      <div class="cat-sub">Select your business type for specialized analysis</div>
    </div>
    <div class="cat-grid" id="catGrid"></div>
  </div>
</div>

<!-- ══════════════════════════════════════════
     SCREEN 3: DASHBOARD
══════════════════════════════════════════ -->
<div id="screen-dash" class="hidden">
  <div class="dash-top">
    <button class="dash-back" onclick="goBack()"><i class="ti ti-arrow-left"></i> <span data-en="Back" data-ur="واپس">Back</span></button>
    <div class="dash-cat-badge" id="dashCatBadge"></div>
    <div class="dash-file" id="dashFile"></div>
    <div class="dash-lang">
      <button class="dlang-btn active" onclick="setDashLang('en',this)">EN</button>
      <button class="dlang-btn" onclick="setDashLang('ur',this)">اردو</button>
    </div>
    <div class="dash-actions">
      <button class="action-btn" onclick="printReport()"><i class="ti ti-printer"></i> <span data-en="Print" data-ur="پرنٹ">Print</span></button>
      <button class="action-btn" onclick="exportCSV()"><i class="ti ti-download"></i> <span data-en="Export CSV" data-ur="CSV">Export</span></button>
      <button class="action-btn primary" onclick="generateReport()"><i class="ti ti-file-text"></i> <span data-en="Full Report" data-ur="رپورٹ">Full Report</span></button>
      <button class="action-btn" onclick="goBack2()"><i class="ti ti-refresh"></i> <span data-en="New File" data-ur="نئی فائل">New File</span></button>
    </div>
  </div>

  <div class="dash-nav" id="dashNav">
    <button class="nav-t active" onclick="switchTab('overview')" data-tab="overview"><i class="ti ti-layout-dashboard"></i> <span data-en="Overview" data-ur="جائزہ">Overview</span></button>
    <button class="nav-t" onclick="switchTab('insights')" data-tab="insights"><i class="ti ti-bulb"></i> <span data-en="AI Insights" data-ur="AI تجزیہ">AI Insights</span></button>
    <button class="nav-t" onclick="switchTab('breakdown')" data-tab="breakdown"><i class="ti ti-chart-bar"></i> <span data-en="Breakdown" data-ur="تفصیل">Breakdown</span></button>
    <button class="nav-t" onclick="switchTab('trends')" data-tab="trends"><i class="ti ti-trending-up"></i> <span data-en="Trends" data-ur="رجحانات">Trends</span></button>
    <button class="nav-t" onclick="switchTab('chat')" data-tab="chat"><i class="ti ti-message-circle"></i> <span data-en="AI Analyst" data-ur="AI تجزیہ کار">AI Analyst</span></button>
    <button class="nav-t" onclick="switchTab('report')" data-tab="report"><i class="ti ti-file-analytics"></i> <span data-en="Report" data-ur="رپورٹ">Report</span></button>
    <button class="nav-t" onclick="switchTab('data')" data-tab="data"><i class="ti ti-table"></i> <span data-en="Data" data-ur="ڈیٹا">Data</span></button>
  </div>

  <div class="dash-body">
    <div id="tab-overview"></div>
    <div id="tab-insights" class="hidden"></div>
    <div id="tab-breakdown" class="hidden"></div>
    <div id="tab-trends" class="hidden"></div>
    <div id="tab-chat" class="hidden"></div>
    <div id="tab-report" class="hidden"></div>
    <div id="tab-data" class="hidden"></div>
  </div>
</div>

<script>
// ═══════════════════════════════════════════════════════════════
// STATE
// ═══════════════════════════════════════════════════════════════
// ← OPTIONAL: Replace YOUR_GEMINI_API_KEY_HERE with your key to skip the login screen
let GEMINI_KEY='AIzaSyAFTY-9eslQAli1pEsa6-UJ7ibx1OPAYxY',LANG='en',CATEGORY=null,RAW=[],COLS=[],CHARTS=[];
let RC=null,PROFC=null,COSTC=null,QTYC=null,DATEC=null,PRODC=null,REGC=null,SPC=null,CUSTC=null;
let METRICS={},BY_PROD=[],BY_REG=[],BY_SP=[],BY_DATE=[],BY_CUST=[];
let CURR='Rs ',CHAT_HISTORY=[],NARRATIVE_CACHE='';

// ═══════════════════════════════════════════════════════════════
// CATEGORIES CONFIG
// ═══════════════════════════════════════════════════════════════
const CATS={
  retail:{
    name:'Retail / General Shop',nameUr:'ریٹیل / جنرل شاپ',
    icon:'🛒',cls:'retail',
    desc:'Shops, stores, general trade businesses',
    chips:['Sales','Products','Inventory','Customers'],
    expectedCols:{required:['Date','Product','Revenue/Sales'],optional:['Quantity','Region','Salesperson','Cost','Customer']},
    samplePrompt:'retail shop selling electronics, clothing and groceries in Pakistan',
    insights:['product margins','best sellers','dead stock','regional performance','salesperson efficiency']
  },
  restaurant:{
    name:'Restaurant / Food',nameUr:'ریسٹورنٹ / فوڈ',
    icon:'🍽️',cls:'restaurant',
    desc:'Restaurants, cafes, food businesses, catering',
    chips:['Menu Items','Food Cost','Daily Sales','Covers'],
    expectedCols:{required:['Date','Item/Menu','Revenue'],optional:['Quantity','Cost','Category','Waiter','Table']},
    samplePrompt:'restaurant in Pakistan serving desi and continental food',
    insights:['food cost ratio','menu profitability','peak hours','waste analysis','best items']
  },
  ecommerce:{
    name:'E-commerce / Daraz',nameUr:'ای کامرس / دراز',
    icon:'📦',cls:'ecommerce',
    desc:'Online stores, Daraz sellers, digital retail',
    chips:['Orders','Returns','Products','Shipping'],
    expectedCols:{required:['Date','Product','Revenue'],optional:['Quantity','Returns','Region','Category','Customer']},
    samplePrompt:'e-commerce seller on Daraz Pakistan selling electronics and accessories',
    insights:['return rate','top products','regional demand','category performance','growth trend']
  },
  factory:{
    name:'Factory / Manufacturing',nameUr:'فیکٹری / مینوفیکچرنگ',
    icon:'🏭',cls:'factory',
    desc:'Manufacturing units, production facilities',
    chips:['Production','Raw Material','Output','Orders'],
    expectedCols:{required:['Date','Product','Revenue'],optional:['Cost','Quantity','Category','Client','Region']},
    samplePrompt:'manufacturing factory in Pakistan producing industrial goods',
    insights:['production efficiency','cost per unit','order fulfillment','client profitability','waste ratio']
  },
  pharmacy:{
    name:'Pharmacy / Medical',nameUr:'فارمیسی / میڈیکل',
    icon:'💊',cls:'pharmacy',
    desc:'Pharmacies, medical stores, healthcare',
    chips:['Medicines','Categories','Suppliers','Expiry'],
    expectedCols:{required:['Date','Medicine/Product','Revenue'],optional:['Category','Quantity','Cost','Supplier','Expiry']},
    samplePrompt:'pharmacy and medical store in Pakistan',
    insights:['category performance','expiry risk','supplier efficiency','margin by category','prescription vs OTC']
  },
  construction:{
    name:'Construction / Real Estate',nameUr:'تعمیر / رئیل اسٹیٹ',
    icon:'🏗️',cls:'construction',
    desc:'Construction firms, real estate, contractors',
    chips:['Projects','Materials','Labor','Clients'],
    expectedCols:{required:['Date','Project','Revenue'],optional:['Cost','Category','Client','Region','Status']},
    samplePrompt:'construction company in Pakistan handling residential and commercial projects',
    insights:['project profitability','material cost ratio','client performance','timeline vs budget','regional projects']
  },
  clothing:{
    name:'Clothing / Fashion',nameUr:'کپڑے / فیشن',
    icon:'👔',cls:'clothing',
    desc:'Garment factories, clothing brands, fashion retail',
    chips:['Products','Seasons','Returns','Brands'],
    expectedCols:{required:['Date','Product','Revenue'],optional:['Category','Quantity','Cost','Region','Season','Return']},
    samplePrompt:'clothing brand and fashion retail business in Pakistan',
    insights:['season performance','category margins','return rates','size analysis','trend identification']
  },
  education:{
    name:'Education / Academy',nameUr:'تعلیم / اکیڈمی',
    icon:'🎓',cls:'education',
    desc:'Schools, academies, tutoring centers, online courses',
    chips:['Students','Courses','Fees','Attendance'],
    expectedCols:{required:['Date','Course/Class','Revenue/Fees'],optional:['Students','Teacher','Category','Status','Region']},
    samplePrompt:'education academy and tutoring center in Pakistan',
    insights:['course performance','fee collection rate','enrollment trends','teacher efficiency','student retention']
  }
};

// ═══════════════════════════════════════════════════════════════
// SCREEN NAVIGATION
// ═══════════════════════════════════════════════════════════════
function showScreen(id){
  ['screen-key','screen-cat','screen-dash'].forEach(s=>document.getElementById(s).classList.add('hidden'));
  document.getElementById(id).classList.remove('hidden');
}

function toggleKeyVis(){
  const inp=document.getElementById('apiKeyInput');
  const icon=document.getElementById('keyEyeIcon');
  if(inp.type==='password'){inp.type='text';icon.className='ti ti-eye-off';}
  else{inp.type='password';icon.className='ti ti-eye';}
}

function startWithKey(){
  const key=document.getElementById('apiKeyInput').value.trim();
  if(!key||key.length<30){alert('Please enter a valid Gemini API key.');return;}
  GEMINI_KEY=key;
  buildCategoryScreen();
  showScreen('screen-cat');
}

function setLang(lang,btn){
  LANG=lang;
  document.querySelectorAll('.lang-btn').forEach(b=>b.classList.remove('active'));
  btn.classList.add('active');
}

function setDashLang(lang,btn){
  LANG=lang;
  document.querySelectorAll('.dlang-btn').forEach(b=>b.classList.remove('active'));
  btn.classList.add('active');
  applyLang();
}

function applyLang(){
  document.querySelectorAll('[data-en]').forEach(el=>{
    el.textContent=LANG==='ur'?el.dataset.ur:el.dataset.en;
  });
}

function goBack(){showScreen('screen-cat');CATEGORY=null;resetData();}
function goBack2(){showScreen('screen-cat');CATEGORY=null;resetData();}
function resetData(){RAW=[];COLS=[];METRICS={};BY_PROD=[];BY_REG=[];BY_SP=[];BY_DATE=[];BY_CUST=[];CHARTS.forEach(c=>{try{c.destroy();}catch(e){}});CHARTS=[];NARRATIVE_CACHE='';CHAT_HISTORY=[];}

// ═══════════════════════════════════════════════════════════════
// CATEGORY SCREEN
// ═══════════════════════════════════════════════════════════════
function buildCategoryScreen(){
  const grid=document.getElementById('catGrid');
  grid.innerHTML=Object.entries(CATS).map(([key,cat])=>`
    <div class="cat-card ${cat.cls}" onclick="selectCategory('${key}')">
      <span class="cat-icon">${cat.icon}</span>
      <div class="cat-name">${LANG==='ur'?cat.nameUr:cat.name}</div>
      <div class="cat-desc">${cat.desc}</div>
      <div class="cat-chips">${cat.chips.map(c=>`<span class="cat-chip">${c}</span>`).join('')}</div>
    </div>`).join('');
}

function selectCategory(key){
  CATEGORY=key;
  buildUploadScreen();
  showScreen('screen-dash');
  switchTab('overview');
}

// ═══════════════════════════════════════════════════════════════
// UPLOAD SCREEN (shown in overview tab before data)
// ═══════════════════════════════════════════════════════════════
function buildUploadScreen(){
  const cat=CATS[CATEGORY];
  const dashBadge=document.getElementById('dashCatBadge');
  dashBadge.innerHTML=`<span style="font-size:18px;margin-right:4px">${cat.icon}</span>${LANG==='ur'?cat.nameUr:cat.name}`;

  const req=cat.expectedCols.required.map(c=>`<span class="col-tag">${c}</span>`).join('');
  const opt=cat.expectedCols.optional.map(c=>`<span class="col-tag optional">${c}</span>`).join('');

  document.getElementById('tab-overview').innerHTML=`
    <div class="upload-section">
      <div class="drop-zone" id="dropZone">
        <input type="file" id="fileInput" accept=".csv,.xlsx,.xls"/>
        <i class="ti ti-cloud-upload drop-icon"></i>
        <div class="drop-title">${LANG==='ur'?'فائل یہاں ڈراپ کریں':'Drop your data file here'}</div>
        <div class="drop-sub">${LANG==='ur'?'CSV یا Excel فائل':'CSV, Excel (.xlsx, .xls) supported'}</div>
        <div class="drop-fmts">
          <span class="drop-fmt">CSV</span>
          <span class="drop-fmt">XLSX</span>
          <span class="drop-fmt">XLS</span>
        </div>
      </div>
      <div class="expected-cols">
        <h4>${LANG==='ur'?'متوقع کالم':'Expected Columns'}</h4>
        <div style="margin-bottom:.5rem;font-size:12px;color:var(--text3)">${LANG==='ur'?'ضروری:':'Required:'}</div>
        <div class="col-tags" style="margin-bottom:.65rem">${req}</div>
        <div style="margin-bottom:.5rem;font-size:12px;color:var(--text3)">${LANG==='ur'?'اختیاری:':'Optional (for deeper analysis):'}</div>
        <div class="col-tags">${opt}</div>
      </div>
      <div style="text-align:center">
        <button class="sample-btn" onclick="loadSample()">
          <i class="ti ti-table" style="font-size:13px;vertical-align:-1px;margin-right:5px"></i>
          ${LANG==='ur'?'نمونہ ڈیٹا آزمائیں':'Try with sample data'}
        </button>
      </div>
    </div>`;

  setupDropzone();
}

function setupDropzone(){
  const dz=document.getElementById('dropZone');
  const fi=document.getElementById('fileInput');
  if(!dz||!fi)return;
  dz.addEventListener('dragover',e=>{e.preventDefault();dz.classList.add('over')});
  dz.addEventListener('dragleave',()=>dz.classList.remove('over'));
  dz.addEventListener('drop',e=>{e.preventDefault();dz.classList.remove('over');if(e.dataTransfer.files[0])loadFile(e.dataTransfer.files[0])});
  fi.addEventListener('change',e=>{if(e.target.files[0])loadFile(e.target.files[0])});
}

// ═══════════════════════════════════════════════════════════════
// FILE LOADING
// ═══════════════════════════════════════════════════════════════
function loadFile(f){
  showLoader('Reading your file...');
  const ext=f.name.split('.').pop().toLowerCase();
  setTimeout(()=>{
    try{
      if(['xlsx','xls'].includes(ext)){
        const reader=new FileReader();
        reader.onerror=()=>{hideLoader();alert('Cannot read this file.');};
        reader.onload=ev=>{
          try{
            const wb=XLSX.read(ev.target.result,{type:'array',cellDates:true});
            const ws=wb.Sheets[wb.SheetNames[0]];
            const raw=XLSX.utils.sheet_to_json(ws,{header:1,defval:'',raw:false,dateNF:'yyyy-mm-dd'});
            if(raw.length){
              COLS=raw[0].map(String);
              RAW=raw.slice(1).filter(r=>r.some(v=>String(v).trim()!=='')).map(r=>{const o={};COLS.forEach((c,i)=>o[c]=r[i]??'');return o;});
            }
            processData(f.name);
          }catch(err){hideLoader();alert('Excel error: '+err.message);}
        };
        reader.readAsArrayBuffer(f);
      }else{
        Papa.parse(f,{
          header:true,skipEmptyLines:true,dynamicTyping:true,
          complete:res=>{RAW=res.data;COLS=res.meta.fields||[];processData(f.name);},
          error:err=>{hideLoader();alert('CSV error: '+err.message);}
        });
      }
    }catch(err){hideLoader();alert('Error: '+err.message);}
  },50);
}

// ═══════════════════════════════════════════════════════════════
// SAMPLE DATA
// ═══════════════════════════════════════════════════════════════
function loadSample(){
  showLoader('Loading sample data...');
  const cat=CATEGORY;
  setTimeout(()=>{
    RAW=generateSampleData(cat);
    COLS=Object.keys(RAW[0]||{});
    processData('sample_'+cat+'_data.csv');
  },300);
}

function generateSampleData(cat){
  const months=['Jan-24','Feb-24','Mar-24','Apr-24','May-24','Jun-24','Jul-24','Aug-24','Sep-24','Oct-24','Nov-24','Dec-24'];
  const regions=['Karachi','Lahore','Islamabad','Peshawar','Multan'];
  const data=[];
  const configs={
    retail:{products:['Mobile Phone','Laptop','Headphones','Smart Watch','Tablet','Charger','Power Bank'],
      salespeople:['Ahmed','Sara','Hassan','Fatima','Ali'],
      baseRev:15000,costs:.65},
    restaurant:{products:['Chicken Karahi','Biryani','Nihari','Chapli Kabab','Haleem','BBQ Platter','Mutton Karahi','Tea/Coffee'],
      salespeople:['Waiter-1','Waiter-2','Waiter-3'],baseRev:3500,costs:.38},
    ecommerce:{products:['Mobile Covers','Earphones','USB Cables','Power Banks','Screen Guards','Chargers','Smartwatches'],
      salespeople:['Online Store'],baseRev:8000,costs:.55},
    factory:{products:['Steel Pipe','Aluminum Sheet','Plastic Parts','Rubber Seal','Metal Bracket'],
      salespeople:['Sales Rep-1','Sales Rep-2'],baseRev:85000,costs:.72},
    pharmacy:{products:['Antibiotics','Pain Killers','Vitamins','Cough Syrup','Antacids','Eye Drops','Bandages'],
      salespeople:['Pharmacist-1','Pharmacist-2'],baseRev:2800,costs:.60},
    construction:{products:['Residential Project','Commercial Building','Road Work','Renovation','Interior Design'],
      salespeople:['Project Manager-1','Project Manager-2'],baseRev:500000,costs:.78},
    clothing:{products:['Shalwar Kameez','Jeans','T-Shirts','Formal Shirts','Kurta','Abaya','Kids Wear'],
      salespeople:['Zara','Omar','Nadia'],baseRev:6000,costs:.55},
    education:{products:['Matric Prep','FSc Prep','IELTS Course','Computer Course','English Speaking','Math Tuition'],
      salespeople:['Sir Ahmed','Ma\'am Sara','Sir Hassan'],baseRev:8000,costs:.30}
  };
  const cfg=configs[cat]||configs.retail;
  months.forEach(month=>{
    cfg.products.forEach(prod=>{
      const qty=Math.floor(Math.random()*50)+5;
      const unitPrice=cfg.baseRev*(0.7+Math.random()*0.6);
      const rev=Math.round(qty*unitPrice);
      const cost=Math.round(rev*(cfg.costs+Math.random()*0.1-0.05));
      data.push({
        Date:month,
        [cat==='restaurant'?'MenuItem':cat==='education'?'Course':'Product']:prod,
        Revenue:rev,Cost:cost,Profit:rev-cost,
        Quantity:qty,
        Region:regions[Math.floor(Math.random()*regions.length)],
        Salesperson:cfg.salespeople[Math.floor(Math.random()*cfg.salespeople.length)]
      });
    });
  });
  return data;
}

// ═══════════════════════════════════════════════════════════════
// CORE UTILITIES
// ═══════════════════════════════════════════════════════════════
function num(v){
  if(v===null||v===undefined)return null;
  let s=String(v).trim();
  if(!s||s==='-'||s==='—')return null;
  if(['N/A','n/a','NA','null','undefined','#N/A','#VALUE!',''].includes(s))return null;
  if(/^\([\d,.]+\)$/.test(s))s='-'+s.slice(1,-1);
  if(/\d[eE][+\-]?\d/.test(s)){const x=parseFloat(s);if(!isNaN(x))return x;}
  s=s.replace(/[^0-9.\-]/g,'');
  if(!s)return null;
  const dots=s.match(/\./g)||[];
  if(dots.length>1){const fi=s.indexOf('.');s=s.slice(0,fi+1)+s.slice(fi+1).replace(/\./g,'');}
  const x=parseFloat(s);
  return isNaN(x)?null:x;
}

function fmt(v,pre){
  if(v===null||v===undefined||isNaN(v)||!isFinite(v))return'—';
  const p=pre!==undefined?pre:CURR;
  const neg=v<0;const a=Math.abs(v);
  let s;
  if(a>=999500000)s=p+(a/1e9).toFixed(2)+'B';
  else if(a>=999500)s=p+(a/1e6).toFixed(1)+'M';
  else if(a>=10000)s=p+(a/1e3).toFixed(1)+'K';
  else s=p+Math.round(a).toLocaleString();
  return(neg?'-':'')+s;
}

function pct(v,sign=true){
  if(v===null||v===undefined||isNaN(v)||!isFinite(v))return'—';
  return(sign&&v>0?'+':'')+v.toFixed(1)+'%';
}

function esc(s){return String(s==null?'':s).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;');}

function trunc(s,n){return s&&s.length>n?s.slice(0,n)+'…':s||'';}

function detect(...kws){
  const cl=c=>c.toLowerCase().replace(/[\s_\-]/g,'');
  const excl=[['count','country'],['count','account'],['count','discount'],['name','productname'],['name','customername'],['total','totalcost'],['total','totaltax']];
  const blocked=(col,kw)=>{const cc=cl(col),kc=cl(kw);return excl.some(([k,c])=>kc===k&&cc===cl(c));};
  for(const kw of kws){for(const c of COLS){if(cl(c)===cl(kw))return c;}}
  for(const kw of kws){for(const c of COLS){const cc=cl(c),kc=cl(kw);if(kc.length>=4&&cc.startsWith(kc)&&!blocked(c,kw))return c;}}
  for(const kw of kws){for(const c of COLS){const cc=cl(c),kc=cl(kw);if(kc.length>=5&&cc.includes(kc)&&!blocked(c,kw))return c;}}
  return null;
}

function parseDate(raw){
  if(!raw)return null;
  const s=String(raw).trim();
  if(!s||s==='0')return null;
  if(s.match(/^\d{4}-\d{2}$/))return s;
  if(s.match(/^\d{4}-\d{2}-\d{2}/))return s.slice(0,7);
  const serial=parseInt(s);
  if(s.match(/^\d{4,6}$/)&&serial>1&&serial<99999){
    const d=new Date((serial-25569)*86400000);
    if(!isNaN(d)&&d.getFullYear()>1970&&d.getFullYear()<2100)return d.toISOString().slice(0,7);
  }
  const dmy=s.match(/^(\d{1,2})[\/\-\.](\d{1,2})[\/\-\.](\d{2,4})$/);
  if(dmy){let[,a,b,y]=dmy;if(y.length===2)y=parseInt(y)<50?'20'+y:'19'+y;const ai=parseInt(a),bi=parseInt(b);const month=ai>12?b.padStart(2,'0'):bi>12?a.padStart(2,'0'):b.padStart(2,'0');return`${y}-${month}`;}
  const mn={jan:'01',feb:'02',mar:'03',apr:'04',may:'05',jun:'06',jul:'07',aug:'08',sep:'09',oct:'10',nov:'11',dec:'12'};
  const mre=s.match(/([a-zA-Z]{3})[a-zA-Z]*[\s\-,\.]*(\d{2,4})|(\d{2,4})[\s\-,\.]+([a-zA-Z]{3})/);
  if(mre){const m=(mre[1]||mre[4]||'').toLowerCase().slice(0,3);const yr=mre[2]||mre[3]||'';if(mn[m]&&yr){const y=yr.length===2?(parseInt(yr)<50?'20'+yr:'19'+yr):yr;return`${y}-${mn[m]}`;}}
  const d=new Date(s);
  if(!isNaN(d)&&d.getFullYear()>1970&&d.getFullYear()<2100)return d.toISOString().slice(0,7);
  return null;
}

function groupBy(col,valCol){
  if(!col||!valCol)return[];
  const m={},cnt={},orig={};
  RAW.forEach(r=>{
    const raw=String(r[col]===null||r[col]===undefined?'':r[col]).trim();
    const k=raw===''?'(blank)':raw;const kl=k.toLowerCase();
    const v=num(r[valCol]);
    if(v!==null){if(!orig[kl])orig[kl]=k;m[kl]=(m[kl]||0)+v;cnt[kl]=(cnt[kl]||0)+1;}
  });
  return Object.entries(m).sort((a,b)=>b[1]-a[1]).map(([kl,v])=>({name:orig[kl],val:v,count:cnt[kl]||0}));
}

function detectCurrency(){
  const s=RAW.slice(0,30).map(r=>Object.values(r).join(' ')).join(' ');
  if(/Rs\.?\s*[\d]|PKR|₨|rupee/i.test(s))return'Rs ';
  if(s.includes('£'))return'£';
  if(s.includes('€'))return'€';
  if(s.includes('₹')||s.includes('INR'))return'₹';
  return'Rs ';
}

function showLoader(msg){document.getElementById('loader-text').textContent=msg||'Analyzing...';document.getElementById('global-loader').classList.remove('hidden');}
function hideLoader(){document.getElementById('global-loader').classList.add('hidden');}

const CHART_COLORS=['#4f8ef7','#2dd4a0','#f7566a','#f7c04f','#a78bfa','#fb923c','#34d399','#f472b6'];

// ═══════════════════════════════════════════════════════════════
// PROCESS DATA
// ═══════════════════════════════════════════════════════════════
function processData(fname){
  showLoader('Detecting columns...');
  setTimeout(async()=>{
    try{
      CURR=detectCurrency();
      // Detect columns
      RC=detect('revenue','sales','netsales','totalsales','amount','income','fees','total')||detect('turnover','receipts');
      PROFC=detect('profit','netprofit','grossprofit','netincome','earnings')||null;
      COSTC=detect('cost','expense','expenses','totalcost','cogs','expenditure','spend')||null;
      QTYC=detect('quantity','qty','units','count','volume','orders','items','sold','covers','students')||null;
      DATEC=detect('date','month','period','week','year','time','created','orderdate','saledate')||null;
      PRODC=detect('product','item','menu','menuitem','medicine','course','project','category','service','sku')||null;
      REGC=detect('region','area','city','branch','location','zone','territory','store')||null;
      SPC=detect('salesperson','waiter','teacher','salesrep','employee','agent','staff','manager','handler','rep')||null;
      CUSTC=detect('customer','client','buyer','patient','student')||null;

      // Compute metrics
      let totRev=null,totProfit=null,totCost=null,totQty=null;
      RAW.forEach(r=>{
        if(RC){const v=num(r[RC]);if(v!==null)totRev=(totRev||0)+v;}
        if(PROFC){const v=num(r[PROFC]);if(v!==null)totProfit=(totProfit||0)+v;}
        if(COSTC){const v=num(r[COSTC]);if(v!==null)totCost=(totCost||0)+v;}
        if(QTYC){const v=num(r[QTYC]);if(v!==null)totQty=(totQty||0)+v;}
      });
      const grossP=(totRev!==null&&totCost!==null&&totProfit===null)?totRev-totCost:null;
      const profitVal=totProfit!==null?totProfit:grossP;
      const margin=(totRev&&totRev!==0&&profitVal!==null)?(profitVal/totRev)*100:null;
      const expRatio=(totRev&&totRev!==0&&totCost!==null)?(totCost/totRev)*100:null;
      const avgTxn=(totRev&&RAW.length>0)?totRev/RAW.length:null;
      METRICS={totRev,totProfit,totCost,totQty,profitVal,margin,expRatio,avgTxn};

      BY_PROD=groupBy(PRODC,RC);
      BY_REG=groupBy(REGC,RC);
      BY_SP=groupBy(SPC,RC);
      BY_CUST=groupBy(CUSTC,RC);

      BY_DATE=(()=>{
        if(!DATEC||!RC)return[];
        const m={};
        RAW.forEach(r=>{const key=parseDate(r[DATEC]);const v=num(r[RC]);if(key&&v!==null)m[key]=(m[key]||0)+v;});
        return Object.entries(m).sort((a,b)=>a[0]<b[0]?-1:1);
      })();

      document.getElementById('dashFile').textContent=`${fname} · ${RAW.length.toLocaleString()} rows · ${COLS.length} cols`;

      CHARTS.forEach(c=>{try{c.destroy();}catch(e){}});CHARTS=[];

      showLoader('Building dashboard...');
      await new Promise(r=>setTimeout(r,50));
      buildOverview();
      buildInsights();
      buildBreakdown();
      buildTrends();
      buildChat();
      buildReport();
      buildDataTab();
      switchTab('overview');

      // Generate AI narrative in background
      generateNarrative();
    }catch(err){alert('Analysis error: '+err.message);console.error(err);}
    hideLoader();
  },80);
}

// ═══════════════════════════════════════════════════════════════
// BUILD OVERVIEW
// ═══════════════════════════════════════════════════════════════
function buildOverview(){
  const{totRev,profitVal,totCost,totQty,margin,expRatio,avgTxn}=METRICS;
  const best=BY_DATE.length?BY_DATE.reduce((a,b)=>b[1]>a[1]?b:a):null;
  const worst=BY_DATE.length?BY_DATE.reduce((a,b)=>b[1]<a[1]?b:a):null;
  const trend=BY_DATE.length>1&&BY_DATE[0][1]!==0?((BY_DATE[BY_DATE.length-1][1]-BY_DATE[0][1])/BY_DATE[0][1]*100):null;
  const cat=CATS[CATEGORY];

  const kpis=[];
  if(totRev!==null)kpis.push({label:LANG==='ur'?'کل آمدنی':'Total Revenue',val:fmt(totRev),sub:trend!==null?pct(trend)+' overall trend':'',cls:trend===null?'neu':trend>=0?'up':'down',glow:CHART_COLORS[0]});
  if(profitVal!==null)kpis.push({label:LANG==='ur'?'کل منافع':'Total Profit',val:fmt(profitVal),sub:margin!==null?margin.toFixed(1)+'% margin':'',cls:profitVal>0?'up':profitVal<0?'down':'neu',glow:CHART_COLORS[1]});
  if(totCost!==null)kpis.push({label:LANG==='ur'?'کل اخراجات':'Total Expenses',val:fmt(totCost),sub:expRatio!==null?expRatio.toFixed(1)+'% of revenue':'',cls:'down',glow:CHART_COLORS[2]});
  if(totQty!==null)kpis.push({label:LANG==='ur'?'کل مقدار':'Total Quantity',val:Math.round(totQty).toLocaleString(),sub:'across '+RAW.length.toLocaleString()+' transactions',cls:'neu',glow:CHART_COLORS[3]});
  kpis.push({label:LANG==='ur'?'ٹرانزیکشن':'Transactions',val:RAW.length.toLocaleString(),sub:COLS.length+' columns',cls:'neu',glow:CHART_COLORS[4]});
  if(avgTxn!==null)kpis.push({label:LANG==='ur'?'اوسط فی ڈیل':'Avg per Deal',val:fmt(avgTxn),sub:'per transaction',cls:'neu',glow:CHART_COLORS[0]});
  if(best)kpis.push({label:LANG==='ur'?'بہترین دور':'Best Period',val:best[0],sub:fmt(best[1]),cls:'up',glow:CHART_COLORS[1]});
  if(worst&&(worst[1]!==(best?.[1])))kpis.push({label:LANG==='ur'?'کمزور دور':'Weakest Period',val:worst[0],sub:fmt(worst[1]),cls:'down',glow:CHART_COLORS[2]});

  let h=`
  <div id="narrative-section" class="narrative">
    <div class="narrative-head"><i class="ti ti-sparkles"></i> ${LANG==='ur'?'AI تجزیہ':'Executive Analysis'} — ${cat.name}</div>
    <div class="ai-loading" id="narrativeLoading">
      <span class="ai-dot"></span><span class="ai-dot"></span><span class="ai-dot"></span>
      <span>${LANG==='ur'?'AI تجزیہ تیار ہو رہا ہے...':'AI is analyzing your business data...'}</span>
    </div>
    <div class="narrative-text" id="narrativeText" style="display:none"></div>
  </div>
  <div class="kpi-grid">${kpis.map(k=>`
    <div class="kpi">
      <div class="kpi-glow" style="background:${k.glow}"></div>
      <div class="kpi-label">${k.label}</div>
      <div class="kpi-value ${k.cls}">${k.val}</div>
      ${k.sub?`<div class="kpi-sub ${k.cls}"><i class="ti ti-${k.cls==='up'?'arrow-up-right':k.cls==='down'?'arrow-down-right':'minus'}" style="font-size:11px"></i>${k.sub}</div>`:''}
    </div>`).join('')}
  </div>`;

  if(BY_DATE.length>1){
    h+=`<div class="card" style="margin-bottom:1.25rem">
      <div class="card-title"><i class="ti ti-trending-up"></i> ${LANG==='ur'?'آمدنی رجحان':'Revenue Trend'}</div>
      <div class="legend"><span class="leg"><span class="leg-sq" style="background:${CHART_COLORS[0]}"></span>Revenue</span></div>
      <div class="chart-wrap" style="height:220px"><canvas id="cv-main-trend" role="img" aria-label="Revenue trend"></canvas></div>
    </div>`;
  }

  if(BY_PROD.length>0||BY_REG.length>0){
    h+='<div class="two-col">';
    if(BY_PROD.length>0)h+=`<div class="card">
      <div class="card-title"><i class="ti ti-award"></i> ${LANG==='ur'?'بہترین مصنوعات':'Top Performers'}</div>
      <div class="legend"><span class="leg"><span class="leg-sq" style="background:${CHART_COLORS[1]}"></span>${PRODC||'Product'}</span></div>
      <div class="chart-wrap" style="height:${Math.max(160,Math.min(BY_PROD.length,6)*42+60)}px"><canvas id="cv-main-prod" role="img" aria-label="Top products"></canvas></div>
    </div>`;
    if(BY_REG.length>0)h+=`<div class="card">
      <div class="card-title"><i class="ti ti-map-pin"></i> ${LANG==='ur'?'علاقہ وار آمدنی':'Revenue by Region'}</div>
      <div class="legend"><span class="leg"><span class="leg-sq" style="background:${CHART_COLORS[0]}"></span>Region</span></div>
      <div class="chart-wrap" style="height:${Math.max(160,Math.min(BY_REG.length,6)*42+60)}px"><canvas id="cv-main-reg" role="img" aria-label="Revenue by region"></canvas></div>
    </div>`;
    h+='</div>';
  }

  document.getElementById('tab-overview').innerHTML=h;

  setTimeout(()=>{
    if(BY_DATE.length>1&&document.getElementById('cv-main-trend')){
      const best2=BY_DATE.reduce((a,b)=>b[1]>a[1]?b:a);
      const worst2=BY_DATE.reduce((a,b)=>b[1]<a[1]?b:a);
      CHARTS.push(new Chart(document.getElementById('cv-main-trend'),{
        type:'line',
        data:{labels:BY_DATE.map(x=>x[0]),datasets:[{
          data:BY_DATE.map(x=>Math.round(x[1])),
          borderColor:CHART_COLORS[0],backgroundColor:'rgba(79,142,247,.08)',
          borderWidth:2.5,pointRadius:4,fill:true,tension:0.3,
          pointBackgroundColor:BY_DATE.map(x=>x===best2?CHART_COLORS[1]:x===worst2?CHART_COLORS[2]:CHART_COLORS[0])
        }]},
        options:{responsive:true,maintainAspectRatio:false,
          plugins:{legend:{display:false},tooltip:{callbacks:{label:c=>CURR+Math.round(c.raw).toLocaleString()}}},
          scales:{x:{ticks:{autoSkip:true,maxTicksLimit:10,maxRotation:45,color:'#5a6180'},grid:{color:'rgba(255,255,255,.04)'}},
            y:{ticks:{callback:v=>fmt(v),color:'#5a6180'},grid:{color:'rgba(255,255,255,.04)'}}}}
      }));
    }
    if(BY_PROD.length>0&&document.getElementById('cv-main-prod')){
      const t=BY_PROD.slice(0,6);
      CHARTS.push(new Chart(document.getElementById('cv-main-prod'),{
        type:'bar',
        data:{labels:t.map(x=>trunc(x.name,16)),datasets:[{data:t.map(x=>Math.round(x.val)),backgroundColor:CHART_COLORS[1]+'88',borderColor:CHART_COLORS[1],borderWidth:1.5,borderRadius:4}]},
        options:{indexAxis:'y',responsive:true,maintainAspectRatio:false,
          plugins:{legend:{display:false},tooltip:{callbacks:{label:c=>fmt(c.raw)}}},
          scales:{x:{ticks:{callback:v=>fmt(v),color:'#5a6180'},grid:{color:'rgba(255,255,255,.04)'}},y:{ticks:{color:'#9ba3c9'},grid:{display:false}}}}
      }));
    }
    if(BY_REG.length>0&&document.getElementById('cv-main-reg')){
      const t=BY_REG.slice(0,6);
      CHARTS.push(new Chart(document.getElementById('cv-main-reg'),{
        type:'bar',
        data:{labels:t.map(x=>trunc(x.name,16)),datasets:[{data:t.map(x=>Math.round(x.val)),backgroundColor:CHART_COLORS[0]+'88',borderColor:CHART_COLORS[0],borderWidth:1.5,borderRadius:4}]},
        options:{indexAxis:'y',responsive:true,maintainAspectRatio:false,
          plugins:{legend:{display:false},tooltip:{callbacks:{label:c=>fmt(c.raw)}}},
          scales:{x:{ticks:{callback:v=>fmt(v),color:'#5a6180'},grid:{color:'rgba(255,255,255,.04)'}},y:{ticks:{color:'#9ba3c9'},grid:{display:false}}}}
      }));
    }
  },200);
}

// ═══════════════════════════════════════════════════════════════
// GEMINI API
// ═══════════════════════════════════════════════════════════════
async function callGemini(prompt,systemCtx){
  const fullPrompt=systemCtx?`${systemCtx}\n\n${prompt}`:prompt;
  const resp=await fetch(`https://generativelanguage.googleapis.com/v1beta/models/gemini-1.5-flash:generateContent?key=${GEMINI_KEY}`,{
    method:'POST',
    headers:{'Content-Type':'application/json'},
    body:JSON.stringify({contents:[{parts:[{text:fullPrompt}]}],generationConfig:{temperature:0.7,maxOutputTokens:2048}})
  });
  if(!resp.ok){const e=await resp.json();throw new Error(e.error?.message||'Gemini API error');}
  const data=await resp.json();
  return data.candidates?.[0]?.content?.parts?.[0]?.text||'No response generated.';
}

function buildDataSummary(){
  const{totRev,profitVal,totCost,totQty,margin,expRatio,avgTxn}=METRICS;
  const lines=[
    `Business Category: ${CATS[CATEGORY]?.name}`,
    `Dataset: ${RAW.length} rows, ${COLS.length} columns`,
    `Columns available: ${COLS.join(', ')}`,
    `Currency: ${CURR}`,
  ];
  if(RC)lines.push(`Revenue column: "${RC}"`);
  if(totRev!==null)lines.push(`Total Revenue: ${CURR}${Math.round(totRev).toLocaleString()}`);
  if(profitVal!==null)lines.push(`Total Profit: ${CURR}${Math.round(profitVal).toLocaleString()}`);
  if(margin!==null)lines.push(`Profit Margin: ${margin.toFixed(1)}%`);
  if(totCost!==null)lines.push(`Total Expenses: ${CURR}${Math.round(totCost).toLocaleString()}`);
  if(totQty!==null)lines.push(`Total Quantity: ${Math.round(totQty).toLocaleString()}`);
  if(avgTxn!==null)lines.push(`Average per transaction: ${CURR}${Math.round(avgTxn).toLocaleString()}`);
  if(BY_DATE.length>1){
    const trend=BY_DATE[0][1]!==0?((BY_DATE[BY_DATE.length-1][1]-BY_DATE[0][1])/BY_DATE[0][1]*100):null;
    lines.push(`Time periods: ${BY_DATE.length} (${BY_DATE[0][0]} to ${BY_DATE[BY_DATE.length-1][0]})`);
    if(trend!==null)lines.push(`Overall trend: ${trend.toFixed(1)}%`);
    const best=BY_DATE.reduce((a,b)=>b[1]>a[1]?b:a);
    const worst=BY_DATE.reduce((a,b)=>b[1]<a[1]?b:a);
    lines.push(`Best period: ${best[0]} (${CURR}${Math.round(best[1]).toLocaleString()})`);
    lines.push(`Worst period: ${worst[0]} (${CURR}${Math.round(worst[1]).toLocaleString()})`);
  }
  if(BY_PROD.length>0){
    lines.push(`Top 5 products by revenue:`);
    BY_PROD.slice(0,5).forEach((x,i)=>lines.push(`  ${i+1}. ${x.name}: ${CURR}${Math.round(x.val).toLocaleString()} (${x.count} transactions, avg ${CURR}${Math.round(x.val/x.count).toLocaleString()})`));
    if(BY_PROD.length>5)lines.push(`  ...and ${BY_PROD.length-5} more products`);
  }
  if(BY_REG.length>1){
    lines.push(`Regional breakdown:`);
    BY_REG.forEach(x=>lines.push(`  ${x.name}: ${CURR}${Math.round(x.val).toLocaleString()} (${x.count} transactions)`));
  }
  if(BY_SP.length>1){
    lines.push(`Sales team performance:`);
    BY_SP.slice(0,8).forEach((x,i)=>lines.push(`  ${i+1}. ${x.name}: ${CURR}${Math.round(x.val).toLocaleString()} (${x.count} deals, avg ${CURR}${Math.round(x.val/x.count).toLocaleString()})`));
  }
  return lines.join('\n');
}

async function generateNarrative(){
  const summary=buildDataSummary();
  const cat=CATS[CATEGORY];
  const lang=LANG==='ur'?'Urdu':'English';
  const prompt=`You are SHAM LAL, a senior professional business data analyst with 15 years of experience analyzing ${cat.name} businesses in Pakistan. 

Write a detailed executive analysis narrative in ${lang} based on this business data. Write like a real senior analyst — specific, insightful, and actionable. Use actual numbers from the data. Write 3-4 substantial paragraphs covering: overall business performance, key strengths, critical concerns, and strategic recommendations.

Data Summary:
${summary}

Write the analysis in a professional narrative style. Use <p> tags for paragraphs. Use <strong> for emphasis on key numbers and findings. Be specific — mention actual figures, percentages, and names from the data. Do not use bullet points — write flowing analytical prose like a McKinsey report.`;

  try{
    const text=await callGemini(prompt);
    NARRATIVE_CACHE=text;
    const el=document.getElementById('narrativeText');
    const loading=document.getElementById('narrativeLoading');
    if(el&&loading){
      loading.style.display='none';
      el.style.display='block';
      el.innerHTML=text;
    }
    // Update just the narrative section in the report tab if it exists, avoid full rebuild
    const reportNarrative=document.querySelector('#reportContent .rp-text');
    if(reportNarrative)reportNarrative.innerHTML=text;
  }catch(err){
    const loading=document.getElementById('narrativeLoading');
    if(loading)loading.innerHTML=`<span style="color:var(--red)">AI analysis failed: ${esc(err.message)}</span>`;
  }
}

// ═══════════════════════════════════════════════════════════════
// BUILD INSIGHTS (Rule-based + AI enhanced)
// ═══════════════════════════════════════════════════════════════
function buildInsights(){
  const{totRev,profitVal,totCost,margin,expRatio}=METRICS;
  const ins=[];
  const trend=BY_DATE.length>1&&BY_DATE[0][1]!==0?((BY_DATE[BY_DATE.length-1][1]-BY_DATE[0][1])/BY_DATE[0][1]*100):null;
  const momChanges=BY_DATE.slice(1).map((x,i)=>({period:x[0],val:x[1],prev:BY_DATE[i][1],chg:BY_DATE[i][1]!==0?((x[1]-BY_DATE[i][1])/BY_DATE[i][1]*100):null}));
  const anomalies=momChanges.filter(x=>x.chg!==null&&Math.abs(x.chg)>30);

  if(margin!==null){
    if(margin<0)ins.push({type:'critical',icon:'ti-alert-triangle',tag:'🚨 CRITICAL — Losing Money',title:`Business is running at a ${Math.abs(margin).toFixed(1)}% loss`,body:`For every ${CURR}100 earned, ${CURR}${Math.abs(margin).toFixed(0)} is being lost. Total loss: ${fmt(profitVal)}. This is unsustainable and requires immediate intervention.`,action:'Stop all non-essential spending today. Raise prices on top products by 15-20% immediately. Review every expense line this week.'});
    else if(margin<8)ins.push({type:'critical',icon:'ti-alert-circle',tag:'🔴 CRITICAL — Near-Zero Margin',title:`Profit margin is only ${margin.toFixed(1)}% — dangerously thin`,body:`Only ${CURR}${margin.toFixed(0)} profit per ${CURR}100 earned. Total profit: ${fmt(profitVal)} on ${fmt(totRev)} revenue. Any cost increase will push into loss territory.`,action:'Raise prices 10-15% on your top 3 products this week. Simultaneously cut your 2 largest expense categories by 20%.'});
    else if(margin<18)ins.push({type:'warning',icon:'ti-alert-circle',tag:'⚠️ WARNING — Low Margin',title:`Margin at ${margin.toFixed(1)}% — below healthy benchmark of 20-25%`,body:`Current profit: ${fmt(profitVal)}. A 10% price increase on top products could add approximately ${fmt(totRev?totRev*0.1:0)} to profit with zero additional cost.`,action:'Test a 5-10% price increase on your top 3 products this month. Track conversion rate carefully.'});
    else if(margin<30)ins.push({type:'good',icon:'ti-circle-check',tag:'✅ GOOD — Healthy Margin',title:`Margin at ${margin.toFixed(1)}% — solid business performance`,body:`Generating ${fmt(profitVal)} profit from ${fmt(totRev)} revenue. You are converting revenue to profit efficiently. Priority should now be scaling revenue.`,action:'Invest in marketing for your top product. Your margin can absorb growth costs — now is the time to scale aggressively.'});
    else ins.push({type:'good',icon:'ti-star',tag:'🌟 EXCELLENT — Premium Margin',title:`Margin at ${margin.toFixed(1)}% — exceptional performance`,body:`Strong pricing power or very lean operations. Generating ${fmt(profitVal)} profit. This business is positioned to scale or enter new markets.`,action:'Use your strong margin to invest in expansion — new regions, new products, or hiring top talent.'});
  }

  if(expRatio!==null&&expRatio>65)ins.push({type:'warning',icon:'ti-coin',tag:'⚠️ WARNING — High Expenses',title:`${expRatio.toFixed(0)}% of revenue consumed by costs`,body:`${CURR}${expRatio.toFixed(0)} of every ${CURR}100 goes to expenses. Total expenses: ${fmt(totCost)}. Small cuts to top expense categories have a large impact on profitability.`,action:'List every expense above 5% of revenue. Find one way to cut each by 10-15%. Do this audit this week.'});

  if(BY_PROD.length>1&&totRev){
    const top=BY_PROD[0];const bot=BY_PROD[BY_PROD.length-1];
    const topShare=(top.val/totRev)*100;const botShare=(bot.val/totRev)*100;
    if(topShare>55)ins.push({type:'warning',icon:'ti-alert-circle',tag:'⚠️ RISK — Revenue Concentration',title:`"${esc(top.name)}" drives ${topShare.toFixed(0)}% of total revenue`,body:`Dangerous concentration — ${fmt(top.val)} of ${fmt(totRev)} from a single product. A supply issue, competitor move, or demand drop could devastate the entire business.`,action:'Develop or actively promote 2-3 alternative products. Target a 30-30-30 revenue distribution within 6 months.'});
    else ins.push({type:'good',icon:'ti-award',tag:'🏆 TOP PERFORMER IDENTIFIED',title:`"${esc(top.name)}" is your strongest performer`,body:`Generates ${fmt(top.val)} — ${topShare.toFixed(0)}% of total revenue across ${top.count} transactions. Average deal size: ${fmt(top.count?top.val/top.count:0)}.`,action:'Double your marketing investment on this product. This is your highest return on every extra rupee spent.'});
    if(botShare<2&&BY_PROD.length>3)ins.push({type:'warning',icon:'ti-trash',tag:'⚠️ UNDERPERFORMER — Consider Cutting',title:`"${esc(bot.name)}" contributes only ${botShare.toFixed(1)}% of revenue`,body:`Only ${fmt(bot.val)} across ${bot.count} transactions. Likely costs more to manage than it generates. This is deadweight hurting your focus and resources.`,action:'Calculate the full cost to maintain this product. If cost-to-revenue exceeds 70%, discontinue it and redirect resources.'});
  }

  if(BY_REG.length>1&&totRev){
    const top=BY_REG[0];const bot=BY_REG[BY_REG.length-1];
    const gap=top.val!==0?((top.val-bot.val)/top.val)*100:0;
    if(gap>40)ins.push({type:'info',icon:'ti-map-pin',tag:'💡 OPPORTUNITY — Regional Gap',title:`${esc(top.name)} outperforms ${esc(bot.name)} by ${gap.toFixed(0)}%`,body:`${esc(top.name)}: ${fmt(top.val)} vs ${esc(bot.name)}: ${fmt(bot.val)}. The performance gap suggests untapped demand or systematic underinvestment in ${esc(bot.name)}.`,action:`Assign your best salesperson to ${esc(bot.name)} for 30 days. Consider targeted promotions specifically for that region. Measure the revenue uplift weekly.`});
  }

  if(BY_SP.length>1){
    const top=BY_SP[0];const bot=BY_SP[BY_SP.length-1];
    const mult=bot.val>0?(top.val/bot.val):null;
    ins.push({type:'info',icon:'ti-users',tag:'👥 TEAM PERFORMANCE ANALYSIS',title:`${esc(top.name)} generates ${mult?mult.toFixed(1)+'x':'significantly'} more than lowest performer`,body:`Top performer ${esc(top.name)}: ${fmt(top.val)} across ${top.count} deals (avg ${fmt(top.count?top.val/top.count:0)}/deal). Bottom performer ${esc(bot.name)}: ${fmt(bot.val)} across ${bot.count} deals.`,action:`Interview ${esc(top.name)} this week. Document their exact sales process, approach, and scripts. Build a training program and run it with the full team within 2 weeks.`});
  }

  anomalies.slice(0,2).forEach(a=>{
    if(a.chg<-30)ins.push({type:'critical',icon:'ti-trending-down',tag:'🚨 CRITICAL — Sharp Revenue Drop',title:`${a.period}: revenue dropped ${Math.abs(a.chg).toFixed(0)}% in a single period`,body:`Revenue fell from ${fmt(a.prev)} to ${fmt(a.val)} — a drop of ${fmt(a.prev-a.val)}. A decline this severe points to a specific event: lost client, supply disruption, operational failure, or market change.`,action:`Pull all transactions for ${a.period} immediately. Identify the exact root cause. Was it a specific product, region, or salesperson? Fix that root cause this week.`});
    else ins.push({type:'good',icon:'ti-trending-up',tag:'📈 GROWTH SPIKE — Replicate This',title:`${a.period}: revenue jumped ${a.chg.toFixed(0)}% in a single period`,body:`Revenue grew from ${fmt(a.prev)} to ${fmt(a.val)} — an increase of ${fmt(a.val-a.prev)}. Something specifically worked in this period that must be identified and repeated.`,action:`Analyze exactly what was different in ${a.period}. Was it a promotion, new product, seasonal event, or salesperson action? Build a strategy to replicate it every period.`});
  });

  if(trend!==null){
    if(trend>20)ins.push({type:'good',icon:'ti-chart-line',tag:'📈 STRONG GROWTH TRAJECTORY',title:`Revenue grew ${trend.toFixed(0)}% from first to latest period`,body:`From ${fmt(BY_DATE[0][1])} in ${BY_DATE[0][0]} to ${fmt(BY_DATE[BY_DATE.length-1][1])} in ${BY_DATE[BY_DATE.length-1][0]}. Consistent growth trajectory is your most valuable business asset.`,action:'Identify the top 3 specific drivers of this growth and protect them above all else. Scale what is already working — do not change winning strategies.'});
    else if(trend<-15)ins.push({type:'critical',icon:'ti-chart-line',tag:'🚨 CRITICAL — Sustained Revenue Decline',title:`Revenue declined ${Math.abs(trend).toFixed(0)}% from first to latest period`,body:`From ${fmt(BY_DATE[0][1])} in ${BY_DATE[0][0]} to ${fmt(BY_DATE[BY_DATE.length-1][1])} in ${BY_DATE[BY_DATE.length-1][0]}. This is structural decline. Without specific intervention it will continue.`,action:'Call your top 10 clients personally this week. Understand exactly why revenue is falling. Is it product quality, competition, pricing, or service? Act on root causes immediately.'});
  }

  ins.sort((a,b)=>({critical:0,warning:1,good:2,info:3})[a.type]-({critical:0,warning:1,good:2,info:3})[b.type]);

  let h=`<div id="ai-insight-section" class="narrative" style="margin-bottom:1.25rem">
    <div class="narrative-head"><i class="ti ti-sparkles"></i> AI Deep Analysis — ${CATS[CATEGORY]?.name}</div>
    <div class="ai-loading" id="insightAiLoading">
      <span class="ai-dot"></span><span class="ai-dot"></span><span class="ai-dot"></span>
      <span>Generating AI insights...</span>
    </div>
    <div id="insightAiText" style="display:none;font-size:14px;line-height:1.8;color:var(--text)"></div>
  </div>`;

  h+=ins.map(i=>`
    <div class="insight-card ${i.type}">
      <div class="insight-tag" style="color:${i.type==='critical'?'var(--red)':i.type==='warning'?'var(--amber)':i.type==='good'?'var(--green)':'var(--blue)'}">
        <i class="ti ${i.icon}" style="font-size:13px"></i>${i.tag}
      </div>
      <div class="insight-title">${i.title}</div>
      <div class="insight-body">${i.body}</div>
      <div class="insight-action"><i class="ti ti-arrow-right"></i>${i.action}</div>
    </div>`).join('');

  if(!ins.length)h+=`<div class="empty"><i class="ti ti-mood-happy"></i>No critical issues detected in your data.</div>`;

  document.getElementById('tab-insights').innerHTML=h;
  generateAIInsights();
}

async function generateAIInsights(){
  const summary=buildDataSummary();
  const cat=CATS[CATEGORY];
  try{
    const text=await callGemini(
      `You are SHAM LAL, a senior business analyst specializing in ${cat.name} businesses in Pakistan. Based on this data, write 4-5 specific, numbered insights that a business owner needs to act on. Each insight must include a specific number from the data and a specific action. Write in English, professional analyst style.

Data:
${summary}

Format: Write numbered insights (1. 2. 3. etc.) as flowing sentences, not bullet points. Each insight should be 2-3 sentences maximum. Focus on what is MOST IMPORTANT for this specific ${cat.name} business.`
    );
    const el=document.getElementById('insightAiText');
    const loading=document.getElementById('insightAiLoading');
    if(el&&loading){loading.style.display='none';el.style.display='block';el.innerHTML=text.replace(/\n/g,'<br>');}
  }catch(err){
    const loading=document.getElementById('insightAiLoading');
    if(loading)loading.innerHTML=`<span style="color:var(--text3);font-size:13px">AI insights unavailable: ${esc(err.message)}</span>`;
  }
}

// ═══════════════════════════════════════════════════════════════
// BUILD BREAKDOWN
// ═══════════════════════════════════════════════════════════════
function buildBreakdown(){
  const{totRev}=METRICS;
  const CC=CHART_COLORS;
  let h='';

  if(BY_PROD.length>1){
    const top8=BY_PROD.slice(0,8);
    h+=`<div class="card" style="margin-bottom:1.25rem">
      <div class="card-title"><i class="ti ti-package"></i> ${PRODC||'Product'} Performance Breakdown</div>
      <div class="two-col">
        <div>
          <div class="legend">${top8.slice(0,5).map((x,i)=>`<span class="leg"><span class="leg-sq" style="background:${CC[i%CC.length]}"></span>${esc(trunc(x.name,16))} ${totRev?((x.val/totRev)*100).toFixed(1)+'%':''}</span>`).join('')}</div>
          <div class="chart-wrap" style="height:240px"><canvas id="cv-bd-pie" role="img" aria-label="Product share"></canvas></div>
        </div>
        <div class="tbl-wrap tbl-scroll">
          <table><thead><tr><th>Product</th><th>Revenue</th><th>Deals</th><th>Avg Deal</th><th>Share</th></tr></thead><tbody>
          ${BY_PROD.map((x,i)=>{
            const sh=totRev?(x.val/totRev*100):0;
            return`<tr><td style="color:var(--text);font-weight:500">${esc(x.name)}</td><td style="color:${CC[i%CC.length]};font-weight:600">${fmt(x.val)}</td><td>${x.count}</td><td>${fmt(x.count?x.val/x.count:0)}</td><td><span class="badge badge-info">${sh.toFixed(1)}%</span></td></tr>`;
          }).join('')}
          </tbody></table>
        </div>
      </div>
    </div>`;
    setTimeout(()=>{
      if(!document.getElementById('cv-bd-pie'))return;
      CHARTS.push(new Chart(document.getElementById('cv-bd-pie'),{
        type:'doughnut',
        data:{labels:top8.map(x=>trunc(x.name,18)),datasets:[{data:top8.map(x=>Math.round(x.val)),backgroundColor:CC.slice(0,top8.length),borderWidth:2,borderColor:'rgba(26,29,39,.8)'}]},
        options:{responsive:true,maintainAspectRatio:false,plugins:{legend:{display:false},tooltip:{callbacks:{label:c=>fmt(c.raw)+' — '+esc(c.label)}}}}
      }));
    },200);
  }

  if(BY_REG.length>1){
    if(h)h+=`<div class="divider"></div>`;
    const top=BY_REG.slice(0,8);
    h+=`<div class="card" style="margin-bottom:1.25rem">
      <div class="card-title"><i class="ti ti-map-2"></i> Regional Performance Breakdown</div>
      <div class="chart-wrap" style="height:${Math.max(160,top.length*42+60)}px"><canvas id="cv-bd-reg" role="img" aria-label="Regional breakdown"></canvas></div>
      <div class="tbl-wrap" style="margin-top:1rem">
        <table><thead><tr><th>Region</th><th>Revenue</th><th>Transactions</th><th>Avg Deal</th><th>Share</th></tr></thead><tbody>
        ${BY_REG.map((x,i)=>{
          const sh=totRev?(x.val/totRev*100):0;
          return`<tr><td style="color:var(--text);font-weight:500">${esc(x.name)}${i===0?' <span class="badge badge-up">Top</span>':''}${i===BY_REG.length-1&&BY_REG.length>2?' <span class="badge badge-down">Low</span>':''}</td><td style="font-weight:600;color:${CHART_COLORS[0]}">${fmt(x.val)}</td><td>${x.count}</td><td>${fmt(x.count?x.val/x.count:0)}</td><td>${sh.toFixed(1)}%</td></tr>`;
        }).join('')}
        </tbody></table>
      </div>
    </div>`;
    setTimeout(()=>{
      if(!document.getElementById('cv-bd-reg'))return;
      CHARTS.push(new Chart(document.getElementById('cv-bd-reg'),{
        type:'bar',
        data:{labels:top.map(x=>trunc(x.name,16)),datasets:[{data:top.map(x=>Math.round(x.val)),backgroundColor:top.map((_,i)=>CC[i%CC.length]+'88'),borderColor:top.map((_,i)=>CC[i%CC.length]),borderWidth:1.5,borderRadius:4}]},
        options:{indexAxis:'y',responsive:true,maintainAspectRatio:false,plugins:{legend:{display:false},tooltip:{callbacks:{label:c=>fmt(c.raw)}}},scales:{x:{ticks:{callback:v=>fmt(v),color:'#5a6180'},grid:{color:'rgba(255,255,255,.04)'}},y:{ticks:{color:'#9ba3c9'},grid:{display:false}}}}
      }));
    },200);
  }

  if(BY_SP.length>1){
    if(h)h+=`<div class="divider"></div>`;
    const top=BY_SP.slice(0,8);
    h+=`<div class="card" style="margin-bottom:1.25rem">
      <div class="card-title"><i class="ti ti-users"></i> Team Performance — ${SPC||'Salesperson'}</div>
      <div class="chart-wrap" style="height:${Math.max(160,top.length*42+60)}px"><canvas id="cv-bd-sp" role="img" aria-label="Team performance"></canvas></div>
      <div class="tbl-wrap" style="margin-top:1rem">
        <table><thead><tr><th>Name</th><th>Revenue</th><th>Deals</th><th>Avg Deal</th><th>Rank</th></tr></thead><tbody>
        ${BY_SP.map((x,i)=>`<tr><td style="color:var(--text);font-weight:500">${esc(x.name)}</td><td style="font-weight:600;color:${i===0?'var(--green)':i===BY_SP.length-1?'var(--red)':'var(--text)'}">${fmt(x.val)}</td><td>${x.count}</td><td>${fmt(x.count?x.val/x.count:0)}</td><td><span class="badge ${i===0?'badge-up':i===BY_SP.length-1&&BY_SP.length>2?'badge-down':'badge-info'}">#${i+1}</span></td></tr>`).join('')}
        </tbody></table>
      </div>
    </div>`;
    setTimeout(()=>{
      if(!document.getElementById('cv-bd-sp'))return;
      CHARTS.push(new Chart(document.getElementById('cv-bd-sp'),{
        type:'bar',
        data:{labels:top.map(x=>trunc(x.name,14)),datasets:[{data:top.map(x=>Math.round(x.val)),backgroundColor:top.map((_,i)=>CC[i%CC.length]+'88'),borderColor:top.map((_,i)=>CC[i%CC.length]),borderWidth:1.5,borderRadius:4}]},
        options:{indexAxis:'y',responsive:true,maintainAspectRatio:false,plugins:{legend:{display:false},tooltip:{callbacks:{label:c=>fmt(c.raw)}}},scales:{x:{ticks:{callback:v=>fmt(v),color:'#5a6180'},grid:{color:'rgba(255,255,255,.04)'}},y:{ticks:{color:'#9ba3c9'},grid:{display:false}}}}
      }));
    },200);
  }

  if(!h)h='<div class="empty"><i class="ti ti-chart-bar"></i>No product, region, or team columns detected. Add Product, Region, or Salesperson columns for breakdown analysis.</div>';
  document.getElementById('tab-breakdown').innerHTML=h;
}

// ═══════════════════════════════════════════════════════════════
// BUILD TRENDS
// ═══════════════════════════════════════════════════════════════
function buildTrends(){
  if(BY_DATE.length<2){document.getElementById('tab-trends').innerHTML='<div class="empty"><i class="ti ti-calendar"></i>No date data found. Add a Date column to unlock trend analysis.</div>';return;}
  const best=BY_DATE.reduce((a,b)=>b[1]>a[1]?b:a);
  const worst=BY_DATE.reduce((a,b)=>b[1]<a[1]?b:a);
  const momChanges=BY_DATE.slice(1).map((x,i)=>({period:x[0],val:x[1],prev:BY_DATE[i][1],chg:BY_DATE[i][1]!==0?((x[1]-BY_DATE[i][1])/BY_DATE[i][1]*100):null}));
  const trend=BY_DATE[0][1]!==0?((BY_DATE[BY_DATE.length-1][1]-BY_DATE[0][1])/BY_DATE[0][1]*100):null;

  // Simple linear forecast
  const n=BY_DATE.length;
  const vals=BY_DATE.map(x=>x[1]);
  const meanX=(n-1)/2;
  const meanY=vals.reduce((a,b)=>a+b,0)/n;
  let num2=0,den=0;
  vals.forEach((v,i)=>{num2+=(i-meanX)*(v-meanY);den+=(i-meanX)**2;});
  const slope=den!==0?num2/den:0;
  const intercept=meanY-slope*meanX;
  const forecastPeriods=3;
  const forecastLabels=['Next 1','Next 2','Next 3'];
  const forecastVals=Array.from({length:forecastPeriods},(_,i)=>Math.max(0,Math.round(intercept+slope*(n+i))));

  let h=`<div class="kpi-grid" style="margin-bottom:1.25rem">
    <div class="kpi"><div class="kpi-glow" style="background:${CHART_COLORS[1]}"></div><div class="kpi-label">Best Period</div><div class="kpi-value up">${best[0]}</div><div class="kpi-sub up"><i class="ti ti-arrow-up-right" style="font-size:11px"></i>${fmt(best[1])}</div></div>
    ${worst[1]!==best[1]?`<div class="kpi"><div class="kpi-glow" style="background:${CHART_COLORS[2]}"></div><div class="kpi-label">Lowest Period</div><div class="kpi-value down">${worst[0]}</div><div class="kpi-sub down"><i class="ti ti-arrow-down-right" style="font-size:11px"></i>${fmt(worst[1])}</div></div>`:''}
    ${trend!==null?`<div class="kpi"><div class="kpi-glow" style="background:${CHART_COLORS[0]}"></div><div class="kpi-label">Overall Trend</div><div class="kpi-value ${trend>=0?'up':'down'}">${pct(trend)}</div><div class="kpi-sub neu">first → last period</div></div>`:''}
    <div class="kpi"><div class="kpi-glow" style="background:${CHART_COLORS[3]}"></div><div class="kpi-label">Forecast (Next Period)</div><div class="kpi-value neu">${fmt(forecastVals[0])}</div><div class="kpi-sub neu">linear projection</div></div>
  </div>
  <div class="card" style="margin-bottom:1.25rem">
    <div class="card-title"><i class="ti ti-trending-up"></i> Revenue Trend + Forecast</div>
    <div class="legend">
      <span class="leg"><span class="leg-sq" style="background:${CHART_COLORS[0]}"></span>Actual Revenue</span>
      <span class="leg"><span class="leg-sq" style="background:${CHART_COLORS[3]};opacity:.6"></span>Forecast</span>
    </div>
    <div class="chart-wrap" style="height:240px"><canvas id="cv-trend-main" role="img" aria-label="Revenue trend and forecast"></canvas></div>
  </div>`;

  h+=`<div class="card" style="margin-bottom:1.25rem">
    <div class="card-title"><i class="ti ti-arrows-exchange"></i> Period-over-Period Analysis</div>
    <div class="tbl-wrap tbl-scroll">
      <table><thead><tr><th>Period</th><th>Revenue</th><th>Prior Period</th><th>Change</th><th>Signal</th></tr></thead><tbody>
      ${momChanges.map(x=>{
        const up=x.chg===null?null:x.chg>=0;
        return`<tr><td style="font-weight:500;color:var(--text)">${x.period}</td><td style="font-weight:600;color:var(--text)">${fmt(x.val)}</td><td style="color:var(--text3)">${fmt(x.prev)}</td><td class="${up===null?'neu':up?'up':'down'}" style="font-weight:600">${x.chg===null?'—':pct(x.chg)}</td><td>${x.chg===null?'—':`<span class="badge ${up?'badge-up':'badge-down'}">${up?'Growth':'Decline'}</span>`}</td></tr>`;
      }).join('')}
      </tbody></table>
    </div>
  </div>`;

  document.getElementById('tab-trends').innerHTML=h;

  setTimeout(()=>{
    if(!document.getElementById('cv-trend-main'))return;
    const allLabels=[...BY_DATE.map(x=>x[0]),...forecastLabels];
    const actualData=[...BY_DATE.map(x=>Math.round(x[1])),...Array(forecastPeriods).fill(null)];
    const forecastData=[...Array(n-1).fill(null),Math.round(BY_DATE[n-1][1]),...forecastVals];
    CHARTS.push(new Chart(document.getElementById('cv-trend-main'),{
      type:'line',
      data:{labels:allLabels,datasets:[
        {label:'Actual',data:actualData,borderColor:CHART_COLORS[0],backgroundColor:'rgba(79,142,247,.08)',borderWidth:2.5,pointRadius:4,fill:true,tension:0.3,pointBackgroundColor:CHART_COLORS[0]},
        {label:'Forecast',data:forecastData,borderColor:CHART_COLORS[3],backgroundColor:'rgba(247,192,79,.06)',borderWidth:2,pointRadius:4,fill:true,tension:0.3,pointBackgroundColor:CHART_COLORS[3],segment:{borderDash:ctx=>ctx.p0DataIndex>=n-1?[6,4]:undefined}}
      ]},
      options:{responsive:true,maintainAspectRatio:false,plugins:{legend:{display:false},tooltip:{callbacks:{label:c=>(c.dataset.label||'')+': '+fmt(c.raw)}}},scales:{x:{ticks:{autoSkip:true,maxTicksLimit:12,maxRotation:45,color:'#5a6180'},grid:{color:'rgba(255,255,255,.04)'}},y:{ticks:{callback:v=>fmt(v),color:'#5a6180'},grid:{color:'rgba(255,255,255,.04)'}}}}
    }));
  },200);
}

// ═══════════════════════════════════════════════════════════════
// BUILD CHAT
// ═══════════════════════════════════════════════════════════════
function buildChat(){
  const cat=CATS[CATEGORY];
  const chips=[
    'Give me a full business summary',
    'What is my profit margin?',
    'Which product should I focus on?',
    'Am I growing or declining?',
    'What are my biggest risks?',
    'How can I increase revenue?',
    'Which region needs attention?',
    'Who is my best performer?',
    'Forecast next month revenue',
    'What should I do first?'
  ];
  const h=`<div class="chat-area">
    <div class="chat-msgs" id="chatMsgs" role="log" aria-live="polite">
      <div class="chat-msg bot">
        👋 Hello! I'm <strong>SHAM LAL</strong>, your AI Business Analyst.<br><br>
        I've fully analyzed your <strong>${esc(cat.name)}</strong> data — <strong>${RAW.length.toLocaleString()} transactions</strong> across <strong>${COLS.length} columns</strong>.<br><br>
        Ask me anything about your business — revenue, profits, trends, recommendations, team performance, or specific products. I'll give you real analysis with your actual numbers.
      </div>
    </div>
    <div class="chat-footer">
      <div class="chat-suggestions">${chips.map(c=>`<span class="chat-chip" onclick="askChip('${c.replace(/'/g,"\\'")}')">${c}</span>`).join('')}</div>
      <div class="chat-input-row">
        <input type="text" class="chat-in" id="chatInput" placeholder="Ask anything about your business data..." onkeydown="if(event.key==='Enter'&&!event.shiftKey){event.preventDefault();sendChat()}"/>
        <button class="chat-send" id="chatSendBtn" onclick="sendChat()"><i class="ti ti-send"></i> Ask</button>
      </div>
    </div>
  </div>`;
  document.getElementById('tab-chat').innerHTML=h;
}

function askChip(q){
  const inp=document.getElementById('chatInput');
  if(inp){inp.value=q;sendChat();}
}

async function sendChat(){
  const inp=document.getElementById('chatInput');
  const btn=document.getElementById('chatSendBtn');
  const q=(inp?.value||'').trim();
  if(!q||!inp||!btn)return;
  inp.value='';
  btn.disabled=true;

  addChatMsg(q,'user');
  const thinkingId='thinking-'+Date.now();
  addChatMsg('<span class="ai-dot"></span><span class="ai-dot"></span><span class="ai-dot"></span> Analyzing...',  'bot thinking',thinkingId);

  CHAT_HISTORY.push({role:'user',content:q});
  if(CHAT_HISTORY.length>20)CHAT_HISTORY=CHAT_HISTORY.slice(-20);

  try{
    const summary=buildDataSummary();
    const cat=CATS[CATEGORY];
    const historyText=CHAT_HISTORY.slice(-6).map(m=>`${m.role==='user'?'User':'Analyst'}: ${m.content}`).join('\n');

    const systemPrompt=`You are SHAM LAL, a senior professional business data analyst with 15 years experience specializing in ${cat.name} businesses in Pakistan. You have deeply analyzed this client's business data and you are their personal analyst.

COMPLETE BUSINESS DATA ANALYSIS:
${summary}

CONVERSATION HISTORY:
${historyText}

INSTRUCTIONS:
- Answer as a real senior analyst would — specific, data-driven, professional
- Always reference actual numbers from the data
- Give actionable recommendations, not generic advice  
- Use ${CURR} for currency amounts
- Keep answers focused and clear — 3-5 sentences for simple questions, more for complex ones
- If asked in Urdu, respond in Urdu
- Sign your analysis insights with professional authority
- Format with <strong> for important numbers and findings`;

    const response=await callGemini(`User question: ${q}\n\nProvide a professional analyst response based on the data.`,systemPrompt);

    CHAT_HISTORY.push({role:'assistant',content:response});

    const thinkingEl=document.getElementById(thinkingId);
    if(thinkingEl){thinkingEl.innerHTML=response;thinkingEl.className='chat-msg bot';}
  }catch(err){
    const thinkingEl=document.getElementById(thinkingId);
    if(thinkingEl){thinkingEl.innerHTML=`<span style="color:var(--red)">Error: ${esc(err.message)}</span>`;thinkingEl.className='chat-msg bot';}
  }

  btn.disabled=false;
  inp.focus();
}

function addChatMsg(html,cls,id){
  const area=document.getElementById('chatMsgs');
  if(!area)return;
  const d=document.createElement('div');
  d.className=`chat-msg ${cls}`;
  d.innerHTML=html;
  if(id)d.id=id;
  area.appendChild(d);
  area.scrollTop=area.scrollHeight;
}

// ═══════════════════════════════════════════════════════════════
// BUILD REPORT
// ═══════════════════════════════════════════════════════════════
function buildReport(){
  const{totRev,profitVal,totCost,margin,avgTxn}=METRICS;
  const cat=CATS[CATEGORY];
  const trend=BY_DATE.length>1&&BY_DATE[0][1]!==0?((BY_DATE[BY_DATE.length-1][1]-BY_DATE[0][1])/BY_DATE[0][1]*100):null;
  const now=new Date().toLocaleDateString('en-PK',{year:'numeric',month:'long',day:'numeric'});

  const narrative=NARRATIVE_CACHE||`<p>Analysis prepared by SHAM LAL, Data Analyst. This report covers ${RAW.length.toLocaleString()} transactions across ${COLS.length} data columns for this ${cat.name} business.</p>${totRev?`<p>Total revenue recorded: ${fmt(totRev)}${margin?` with a profit margin of ${margin.toFixed(1)}%`:''}.</p>`:''}`;

  const findings=[];
  if(totRev)findings.push(`Total revenue: <strong>${fmt(totRev)}</strong> across ${RAW.length.toLocaleString()} transactions`);
  if(margin!==null)findings.push(`Profit margin: <strong>${margin.toFixed(1)}%</strong> — ${margin>=20?'healthy performance':margin>=10?'moderate, needs improvement':'requires urgent attention'}`);
  if(BY_PROD.length>0)findings.push(`Top performer: <strong>"${esc(BY_PROD[0].name)}"</strong> generating ${fmt(BY_PROD[0].val)} (${totRev?((BY_PROD[0].val/totRev)*100).toFixed(1)+'%':''} of revenue)`);
  if(BY_REG.length>1)findings.push(`Best region: <strong>${esc(BY_REG[0].name)}</strong> with ${fmt(BY_REG[0].val)} in revenue`);
  if(BY_SP.length>1)findings.push(`Top performer: <strong>${esc(BY_SP[0].name)}</strong> — ${fmt(BY_SP[0].val)} across ${BY_SP[0].count} deals`);
  if(trend!==null)findings.push(`Overall business trend: <strong>${pct(trend)}</strong> from first to latest period`);
  if(avgTxn)findings.push(`Average transaction value: <strong>${fmt(avgTxn)}</strong>`);

  const recs=[];
  if(margin!==null&&margin<15)recs.push('Immediately raise prices 10-15% on top 3 products and cut top 2 expense lines by 20%');
  if(BY_PROD.length>0)recs.push(`Double marketing investment on "${esc(BY_PROD[0].name)}" — your highest return product`);
  if(BY_REG.length>1&&totRev){const gap=(BY_REG[0].val-BY_REG[BY_REG.length-1].val);if(gap>0)recs.push(`Develop ${esc(BY_REG[BY_REG.length-1].name)} region — potential ${fmt(gap)} revenue uplift`);}
  if(BY_SP.length>1)recs.push(`Train full team using ${esc(BY_SP[0].name)}'s sales process and approach`);
  recs.push('Implement monthly data review to track these metrics and respond to changes proactively');

  const h=`
  <div class="report-preview" id="reportContent">
    <div class="rp-cover">
      <div class="rp-logo">SHAM<span style="color:#185FA5">LAL</span></div>
      <div style="font-size:13px;color:#888;margin-bottom:1.5rem">Data Analyst · Business Intelligence</div>
      <div class="rp-client">${cat.name} — Business Intelligence Report</div>
      <div class="rp-period">Analysis Period: ${BY_DATE.length>1?BY_DATE[0][0]+' to '+BY_DATE[BY_DATE.length-1][0]:'Full Dataset'}</div>
      <div class="rp-meta">
        <span><strong>Prepared by:</strong> SHAM LAL, Data Analyst</span>
        <span><strong>Date:</strong> ${now}</span>
        <span><strong>Records:</strong> ${RAW.length.toLocaleString()}</span>
      </div>
    </div>
    <div class="rp-section">
      <h2>Executive Summary</h2>
      <div class="rp-text">${narrative}</div>
    </div>
    <div class="rp-section">
      <h2>Key Performance Indicators</h2>
      <div class="rp-kpis">
        ${totRev?`<div class="rp-kpi"><div class="lbl">Total Revenue</div><div class="val">${fmt(totRev)}</div></div>`:''}
        ${profitVal!==null?`<div class="rp-kpi"><div class="lbl">Total Profit</div><div class="val" style="color:${profitVal>=0?'#1D9E75':'#D85A30'}">${fmt(profitVal)}</div></div>`:''}
        ${margin!==null?`<div class="rp-kpi"><div class="lbl">Profit Margin</div><div class="val" style="color:${margin>=20?'#1D9E75':margin>=10?'#EF9F27':'#D85A30'}">${margin.toFixed(1)}%</div></div>`:''}
        ${totCost!==null?`<div class="rp-kpi"><div class="lbl">Total Expenses</div><div class="val">${fmt(totCost)}</div></div>`:''}
        ${avgTxn?`<div class="rp-kpi"><div class="lbl">Avg Transaction</div><div class="val">${fmt(avgTxn)}</div></div>`:''}
        ${trend!==null?`<div class="rp-kpi"><div class="lbl">Overall Trend</div><div class="val" style="color:${trend>=0?'#1D9E75':'#D85A30'}">${pct(trend)}</div></div>`:''}
      </div>
    </div>
    <div class="rp-section">
      <h2>Key Findings</h2>
      <ul class="rp-findings">${findings.map(f=>`<li>${f}</li>`).join('')}</ul>
    </div>
    ${BY_PROD.length>0?`<div class="rp-section">
      <h2>Top Products / Services</h2>
      <ul class="rp-findings">${BY_PROD.slice(0,5).map((x,i)=>`<li>#${i+1} <strong>${esc(x.name)}</strong> — ${fmt(x.val)} (${x.count} transactions, avg ${fmt(x.count?x.val/x.count:0)} per deal)</li>`).join('')}</ul>
    </div>`:''}
    ${BY_REG.length>1?`<div class="rp-section">
      <h2>Regional Performance</h2>
      <ul class="rp-findings">${BY_REG.map(x=>`<li><strong>${esc(x.name)}</strong> — ${fmt(x.val)} (${x.count} transactions, ${totRev?((x.val/totRev)*100).toFixed(1)+'% share':''})</li>`).join('')}</ul>
    </div>`:''}
    ${BY_SP.length>1?`<div class="rp-section">
      <h2>Team Performance</h2>
      <ul class="rp-findings">${BY_SP.slice(0,8).map((x,i)=>`<li>#${i+1} <strong>${esc(x.name)}</strong> — ${fmt(x.val)} across ${x.count} deals (avg ${fmt(x.count?x.val/x.count:0)}/deal)</li>`).join('')}</ul>
    </div>`:''}
    <div class="rp-section">
      <h2>Strategic Recommendations</h2>
      <ul class="rp-findings">${recs.map(r=>`<li>${r}</li>`).join('')}</ul>
    </div>
    <div class="rp-footer">
      <strong>SHAM LAL</strong> · Data Analyst · Business Intelligence<br>
      Report generated: ${now} · Confidential — For client use only
    </div>
  </div>
  <div style="text-align:center;margin-top:1rem">
    <button class="action-btn primary" onclick="printReport()" style="margin:0 auto"><i class="ti ti-printer"></i> Print / Save as PDF</button>
  </div>`;

  document.getElementById('tab-report').innerHTML=h;
}

// ═══════════════════════════════════════════════════════════════
// DATA TAB
// ═══════════════════════════════════════════════════════════════
function buildDataTab(){
  const visC=COLS.slice(0,8);
  const missing=COLS.map(c=>({col:c,miss:RAW.filter(r=>String(r[c]===null||r[c]===undefined?'':r[c]).trim()==='').length})).filter(x=>x.miss>0);
  const complete=RAW.filter(r=>COLS.every(c=>String(r[c]===null||r[c]===undefined?'':r[c]).trim()!=='')).length;
  const cpct=(complete/RAW.length*100).toFixed(0);

  let h=`
  <div class="card" style="margin-bottom:1.25rem">
    <div class="card-title"><i class="ti ti-shield-check"></i> Data Quality Report</div>
    <div class="kpi-grid">
      <div class="kpi"><div class="kpi-label">Total Rows</div><div class="kpi-value neu">${RAW.length.toLocaleString()}</div></div>
      <div class="kpi"><div class="kpi-label">Columns</div><div class="kpi-value neu">${COLS.length}</div></div>
      <div class="kpi"><div class="kpi-label">Complete Rows</div><div class="kpi-value ${cpct>=90?'up':cpct<70?'down':'warn'}">${cpct}%</div><div class="kpi-sub neu">${complete.toLocaleString()} rows</div></div>
      <div class="kpi"><div class="kpi-label">Cols with Gaps</div><div class="kpi-value ${missing.length>0?'warn':'up'}">${missing.length}</div></div>
    </div>
    ${missing.length>0?`<div class="tbl-wrap" style="margin-top:1rem"><table><thead><tr><th>Column</th><th>Missing Values</th><th>% Missing</th></tr></thead><tbody>${missing.sort((a,b)=>b.miss-a.miss).map(x=>{const p=(x.miss/RAW.length*100).toFixed(1);return`<tr><td style="color:var(--text)">${esc(x.col)}</td><td class="down">${x.miss}</td><td><span class="badge ${parseFloat(p)>20?'badge-down':'badge-warn'}">${p}%</span></td></tr>`;}).join('')}</tbody></table></div>`:'<div style="color:var(--green);font-size:13px;margin-top:.5rem;display:flex;align-items:center;gap:6px"><i class="ti ti-circle-check"></i>No missing values — clean data</div>'}
  </div>
  <div class="card">
    <div class="card-title"><i class="ti ti-table"></i> Raw Data Preview (first 100 rows)</div>
    <div class="search-row">
      <input type="text" id="dataSrch" placeholder="Search..." oninput="filterData()"/>
      <select id="dataSrchCol" onchange="filterData()"><option value="">All columns</option>${visC.map(c=>`<option value="${esc(c)}">${esc(c)}</option>`).join('')}</select>
    </div>
    <div class="tbl-wrap tbl-scroll" id="dataTableBox"></div>
  </div>`;

  document.getElementById('tab-data').innerHTML=h;
  renderDataTable(RAW.slice(0,100),visC);
}

function renderDataTable(rows,cols){
  let h='<table><thead><tr>'+cols.map(c=>`<th>${esc(c)}</th>`).join('')+'</tr></thead><tbody>';
  rows.forEach(r=>{h+='<tr>'+cols.map(c=>`<td>${esc(String(r[c]===null||r[c]===undefined?'':r[c]))}</td>`).join('')+'</tr>';});
  h+='</tbody></table>';
  const el=document.getElementById('dataTableBox');
  if(el)el.innerHTML=h;
}

function filterData(){
  const q=(document.getElementById('dataSrch')?.value||'').toLowerCase();
  const col=document.getElementById('dataSrchCol')?.value||'';
  const visC=COLS.slice(0,8);
  let filtered=RAW.slice(0,500);
  if(q)filtered=filtered.filter(r=>col?String(r[col]||'').toLowerCase().includes(q):Object.values(r).some(v=>String(v||'').toLowerCase().includes(q)));
  renderDataTable(filtered.slice(0,100),visC);
}

// ═══════════════════════════════════════════════════════════════
// TAB SWITCHING
// ═══════════════════════════════════════════════════════════════
function switchTab(name){
  const tabs=['overview','insights','breakdown','trends','chat','report','data'];
  tabs.forEach(t=>{
    document.getElementById('tab-'+t)?.classList.toggle('hidden',t!==name);
    document.querySelector(`[data-tab="${t}"]`)?.classList.toggle('active',t===name);
  });
}

// ═══════════════════════════════════════════════════════════════
// ACTIONS
// ═══════════════════════════════════════════════════════════════
function printReport(){
  switchTab('report');
  setTimeout(()=>window.print(),300);
}

function generateReport(){switchTab('report');}

function exportCSV(){
  if(!RAW.length)return;
  const rows=[COLS.map(c=>JSON.stringify(c)).join(','),...RAW.map(r=>COLS.map(c=>{const v=String(r[c]??'');return v.includes(',')||v.includes('"')?JSON.stringify(v):v;}).join(','))];
  const blob=new Blob([rows.join('\n')],{type:'text/csv;charset=utf-8;'});
  const a=document.createElement('a');a.href=URL.createObjectURL(blob);a.download='sham_lal_analysis.csv';
  document.body.appendChild(a);a.click();document.body.removeChild(a);URL.revokeObjectURL(a.href);
}

document.getElementById('apiKeyInput').addEventListener('keydown',e=>{if(e.key==='Enter')startWithKey();});

// Auto-skip key screen if key is already hardcoded
if(GEMINI_KEY&&GEMINI_KEY!=='YOUR_GEMINI_API_KEY_HERE'&&GEMINI_KEY.length>=30){
  buildCategoryScreen();
  showScreen('screen-cat');
}
</script>
</body>
</html>