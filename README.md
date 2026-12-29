<html lang="pt-BR" class="dark"><head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<link rel="apple-touch-icon" href="apple-touch-icon.png">
<meta name="apple-mobile-web-app-title" content="Perebas">
<title>⚽ Perebas Society Laguna — Dashboard de Scouts</title>
<script src="https://cdn.jsdelivr.net/npm/chart.js@4.4.2/dist/chart.umd.min.js"></script>
<script src="https://cdn.jsdelivr.net/npm/chartjs-plugin-datalabels@2.2.0/dist/chartjs-plugin-datalabels.min.js"></script>
<script src="https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js"></script>
<link rel="preconnect" href="https://cdn.jsdelivr.net" crossorigin>
<link rel="stylesheet" href="https://cdn.jsdelivr.net/npm/@fontsource-variable/inter@5/index.css">
<link rel="stylesheet" href="https://cdn.jsdelivr.net/npm/@fontsource/rajdhani@5/600.css">
<link rel="stylesheet" href="https://cdn.jsdelivr.net/npm/@fontsource/rajdhani@5/700.css">
<link rel="stylesheet" href="https://cdn.jsdelivr.net/npm/@fontsource/orbitron@5/900.css">
<style>
:root{--grass:#5aa81a;--grass-l:#7ed321;--pitch:#050816;--surf:#0b1233;--surf2:#121b4a;--border:#26337a;--text:#eef1ff;--muted:#8d9be0;}
html:not(.dark){--pitch:#eef1fb;--surf:#ffffff;--surf2:#eef1fb;--border:#c9d1f3;--text:#0b1233;--muted:#2b3a8c;}
*{box-sizing:border-box;margin:0;padding:0}
body{background:var(--pitch);color:var(--text);font-family:system-ui,-apple-system,sans-serif;min-height:100vh;transition:background .3s,color .3s}
.card{background:var(--surf);border:1px solid var(--border);border-radius:14px;transition:background .3s,border .3s}
.card:hover{border-color:var(--grass);box-shadow:0 0 0 1px var(--grass),0 6px 28px rgba(91,108,255,.15);transform:translateY(-1px);transition:all .2s}
.kpi{background:var(--surf);border:1px solid var(--border);border-radius:12px;padding:.9rem 1rem;cursor:default;transition:all .2s}
.kpi:hover{transform:translateY(-2px);box-shadow:0 8px 28px rgba(0,0,0,.35)}
.kpi-lbl{font-size:.62rem;text-transform:uppercase;letter-spacing:.09em;color:var(--muted);margin-top:2px}
.kpi-name{font-size:.8rem;font-weight:700;margin-top:4px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
.badge{display:inline-flex;align-items:center;padding:2px 8px;border-radius:20px;font-size:.67rem;font-weight:700}
.tab-btn{padding:6px 13px;border-radius:8px;font-size:.77rem;font-weight:700;cursor:pointer;border:none;background:transparent;color:var(--muted);transition:all .2s;white-space:nowrap}
.tab-btn.active{background:var(--grass);color:#fff}
.tab-btn:hover:not(.active){background:var(--surf2);color:var(--text)}
input,select{background:var(--surf2);border:1px solid var(--border);color:var(--text);border-radius:8px;padding:5px 10px;font-size:.78rem;outline:none;transition:border .2s}
input:focus,select:focus{border-color:var(--grass)}
.btn{display:inline-flex;align-items:center;gap:5px;padding:6px 12px;border-radius:8px;font-size:.76rem;font-weight:700;cursor:pointer;border:none;transition:all .2s}
.bp{background:var(--grass);color:#fff}.bp:hover{background:var(--grass-l)}
.bg2{background:var(--surf2);color:var(--text);border:1px solid var(--border)}.bg2:hover{border-color:var(--grass);color:var(--grass)}
.cf{display:flex;align-items:center;justify-content:space-between;flex-wrap:wrap;gap:.5rem;margin-bottom:.8rem;padding-bottom:.7rem;border-bottom:1px solid var(--border)}
.cf-label{font-size:.68rem;color:var(--muted);font-weight:600;white-space:nowrap}
.cf-right{display:flex;align-items:center;gap:.4rem;flex-wrap:wrap}
.tn-group{display:flex;gap:3px}
.tn{padding:3px 10px;border-radius:6px;font-size:.69rem;font-weight:700;cursor:pointer;border:1px solid var(--border);background:var(--surf2);color:var(--muted);transition:all .15s}
.tn.on{background:var(--grass);color:#fff;border-color:var(--grass)}
.tn:hover:not(.on){border-color:var(--grass);color:var(--grass)}
table{width:100%;border-collapse:collapse;font-size:.79rem}
th{background:var(--surf2);color:var(--muted);font-weight:700;text-transform:uppercase;letter-spacing:.05em;font-size:.65rem;padding:9px 10px;text-align:left;position:sticky;top:0;z-index:2;border-bottom:1px solid var(--border)}
td{padding:8px 10px;border-bottom:1px solid var(--border)}
tr:hover td{background:rgba(91,108,255,.05)}
.rb{width:24px;height:24px;border-radius:50%;display:flex;align-items:center;justify-content:center;font-size:.68rem;font-weight:900;flex-shrink:0}
.r1{background:linear-gradient(135deg,#f59e0b,#d97706);color:#fff}
.r2{background:linear-gradient(135deg,#94a3b8,#64748b);color:#fff}
.r3{background:linear-gradient(135deg,#cd7f32,#92400e);color:#fff}
.rn{background:var(--surf2);color:var(--muted)}
.panel{visibility:hidden;opacity:0;height:0;overflow:hidden;pointer-events:none;position:relative;}
.panel.active{visibility:visible;opacity:1;height:auto;overflow:visible;pointer-events:auto;position:relative;}
/* Mobile: garantir que canvas sempre tenha largura definida */
@media (max-width:768px){
  .panel canvas{max-width:100%;width:100% !important;}
  /* Garante que gráficos de linha têm altura mínima no mobile */
  #cEvolWrap, #cPtsYearWrap { min-height:280px !important; height:280px !important; }
}
.pbar{height:5px;border-radius:3px;background:var(--surf2);overflow:hidden;flex:1;max-width:110px}
.pfill{height:100%;border-radius:3px;background:linear-gradient(90deg,var(--grass),var(--grass-l));transition:width .6s ease}
.row-item{display:flex;align-items:center;gap:.55rem;padding:.45rem .55rem;border-radius:8px;transition:background .15s}
.row-item:hover{background:var(--surf2)}
.hcell{width:52px;height:26px;border-radius:5px;display:flex;align-items:center;justify-content:center;font-size:.72rem;font-weight:700}
.sec{font-size:.78rem;font-weight:800;letter-spacing:.01em}
#valModal{position:fixed;inset:0;background:#0009;z-index:9999;display:none;align-items:center;justify-content:center;padding:1rem}
#valModal.open{display:flex}
#valBox{background:var(--surf);border:1px solid var(--border);border-radius:16px;width:100%;max-width:680px;max-height:88vh;display:flex;flex-direction:column;overflow:hidden}
#valHead{padding:1rem 1.2rem;border-bottom:1px solid var(--border);display:flex;align-items:flex-start;gap:.7rem}
#valBody{overflow-y:auto;padding:1rem 1.2rem;flex:1}
#valFoot{padding:.85rem 1.2rem;border-top:1px solid var(--border);display:flex;gap:.5rem;justify-content:flex-end}
.val-section{margin-bottom:1rem;border:1px solid var(--border);border-radius:10px;overflow:hidden}
.val-sec-head{padding:.5rem .85rem;font-size:.75rem;font-weight:800;letter-spacing:.03em}
.val-sec-ok{background:#5aa81a18;border-bottom:1px solid #5aa81a30;color:#5aa81a}
.val-sec-warn{background:#f59e0b18;border-bottom:1px solid #f59e0b30;color:#d97706}
.val-sec-err{background:#e63c4118;border-bottom:1px solid #e63c4130;color:#e63c41}
.val-row{display:flex;align-items:center;gap:.5rem;padding:.45rem .85rem;font-size:.78rem;border-bottom:1px solid var(--border)}
.val-row:last-child{border-bottom:none}
.val-chip{padding:2px 7px;border-radius:12px;font-size:.66rem;font-weight:700;white-space:nowrap;flex-shrink:0}
.val-badge-e{background:#e63c4122;color:#e63c41}
.val-badge-w{background:#f59e0b22;color:#d97706}
.val-line{color:var(--muted);font-size:.7rem;white-space:nowrap;flex-shrink:0}
.ano-check-item{display:flex;align-items:center;gap:.45rem;padding:4px 6px;border-radius:6px;cursor:pointer;font-size:.79rem;font-weight:600;transition:background .15s}
.ano-check-item:hover{background:var(--surf2)}
.ano-check-item input[type=checkbox]{accent-color:var(--grass);width:14px;height:14px;cursor:pointer;flex-shrink:0}
.drop-zone{border:2px dashed var(--border);border-radius:16px;padding:3rem 2rem;text-align:center;transition:all .2s;cursor:pointer}
.drop-zone.drag,.drop-zone:hover{border-color:var(--grass);background:rgba(91,108,255,.05)}

/* ─── INFO TOOLTIP ─── */
.info-wrap{position:relative;display:inline-flex;align-items:center}
.info-btn{width:20px;height:20px;border-radius:50%;border:1.5px solid var(--muted);background:transparent;color:var(--muted);font-size:.68rem;font-weight:900;cursor:pointer;display:flex;align-items:center;justify-content:center;line-height:1;transition:all .2s;flex-shrink:0}
.info-btn:hover{border-color:var(--grass);color:var(--grass);background:rgba(91,108,255,.08)}
.info-tip{display:none;position:absolute;top:calc(100% + 6px);right:0;width:300px;background:var(--surf);border:1px solid var(--border);border-radius:10px;padding:.75rem .9rem;font-size:.75rem;line-height:1.55;color:var(--text);z-index:300;box-shadow:0 8px 28px #0007;pointer-events:none}
.info-tip strong{color:var(--grass);font-size:.73rem;text-transform:uppercase;letter-spacing:.05em}
.info-tip p{margin-top:.35rem}
.info-wrap:hover .info-tip,.info-btn:focus + .info-tip{display:block}


/* ─── PASSWORD MODAL ─── */
#pwdModal{position:fixed;inset:0;background:#0009;z-index:10000;display:none;align-items:center;justify-content:center;padding:1rem}
#pwdModal.open{display:flex}
#pwdBox{background:var(--surf);border:1px solid var(--border);border-radius:16px;width:100%;max-width:340px;padding:1.6rem 1.4rem;display:flex;flex-direction:column;gap:1rem;box-shadow:0 12px 40px #0008}
#pwdBox h2{font-size:1rem;font-weight:800;text-align:center}
#pwdBox p{font-size:.78rem;color:var(--muted);text-align:center;margin-top:-.4rem}
#pwdInput{width:100%;padding:8px 12px;border-radius:8px;border:1.5px solid var(--border);background:var(--surf2);color:var(--text);font-size:.9rem;outline:none;text-align:center;letter-spacing:.12em;transition:border .2s}
#pwdInput:focus{border-color:var(--grass)}
#pwdInput.err{border-color:#e63c41;animation:shake .3s}
#pwdErr{font-size:.74rem;color:#e63c41;text-align:center;min-height:16px}
#pwdActions{display:flex;gap:.5rem}
@keyframes shake{0%,100%{transform:translateX(0)}25%{transform:translateX(-6px)}75%{transform:translateX(6px)}}


/* ─── LEGENDA SCOUTS ─── */
.leg-wrap{position:relative;display:inline-flex;align-items:center}
.leg-btn{display:inline-flex;align-items:center;gap:5px;padding:5px 11px;border-radius:8px;font-size:.75rem;font-weight:700;cursor:pointer;border:1px solid var(--border);background:var(--surf2);color:var(--muted);transition:all .2s;white-space:nowrap}
.leg-btn:hover{border-color:var(--grass);color:var(--grass)}
.leg-panel{display:none;position:absolute;top:calc(100% + 6px);left:0;z-index:500;background:var(--surf);border:1px solid var(--border);border-radius:12px;padding:.7rem;min-width:480px;box-shadow:0 10px 32px #0008}
.leg-wrap:hover .leg-panel{display:block}
.leg-table{width:100%;border-collapse:collapse;font-size:.74rem}
.leg-table th{background:var(--surf2);color:var(--muted);font-size:.65rem;text-transform:uppercase;letter-spacing:.06em;padding:5px 8px;text-align:left;border-bottom:1px solid var(--border)}
.leg-table td{padding:4px 8px;border-bottom:1px solid var(--border);vertical-align:top}
.leg-table tr:last-child td{border-bottom:none}
.leg-table tr:hover td{background:rgba(91,108,255,.05)}
.leg-cod{font-weight:900;color:var(--grass);white-space:nowrap}
.leg-pts{font-weight:800;text-align:center}
.leg-pts-pos{color:#5aa81a}
.leg-pts-neg{color:#e63c41}
.leg-obs{font-size:.68rem;color:var(--muted);line-height:1.4}
/* ─── DATA ATUALIZAÇÃO ─── */
.upd-badge{display:inline-flex;align-items:center;gap:4px;padding:3px 9px;border-radius:20px;font-size:.68rem;font-weight:600;background:var(--surf2);border:1px solid var(--border);color:var(--muted);white-space:nowrap}
.upd-badge span{color:var(--grass);font-weight:700}


/* ─── SAVE / STORAGE ─── */
.save-btn{background:var(--surf2);color:var(--muted);border:1px solid var(--border)}
.save-btn.saved{background:#5aa81a22;color:#5aa81a;border-color:#5aa81a}
.save-btn:hover{border-color:var(--grass);color:var(--grass)}
.storage-badge{display:inline-flex;align-items:center;gap:4px;padding:3px 9px;border-radius:20px;font-size:.68rem;font-weight:600;background:#5aa81a18;border:1px solid #5aa81a40;color:#5aa81a;white-space:nowrap;cursor:default}



/* ══════════════════════════════════════════
   HEADER NOVO — desktop + mobile
══════════════════════════════════════════ */
#dashHeader{
  background:var(--surf);
  border:1px solid var(--border);
  border-radius:14px;
  margin-bottom:1.1rem;
  position:sticky;
  top:.5rem;
  z-index:50;
  padding:.6rem .9rem;
  display:flex;
  flex-direction:column;
  gap:.5rem;
}

/* Linha 1: brand + meta + tema */
#hdr-top{
  display:flex;
  align-items:center;
  gap:.6rem;
  flex-wrap:nowrap;
}
#hdr-brand{
  display:flex;
  align-items:center;
  gap:.55rem;
  flex-shrink:0;
}
#hdr-logo{
  height:46px;width:46px;
  object-fit:contain;border-radius:8px;flex-shrink:0;
}
#hdr-title{font-size:.95rem;font-weight:900;letter-spacing:-.02em;line-height:1.1}
#hdr-sub{font-size:.6rem;color:var(--muted);margin-top:1px}
#hdr-meta{
  display:flex;flex-direction:column;gap:3px;
  margin-left:.3rem;
}

/* Linha 2: filtros + ações */
#hdr-controls{
  display:flex;
  align-items:center;
  gap:.4rem;
  flex-wrap:wrap;
}
#hdr-filters{
  display:flex;
  gap:.4rem;
  flex:1;
  min-width:0;
}
#hdr-filters > *{flex:1;min-width:0;}
#hdr-actions{
  display:flex;
  gap:.35rem;
  flex-wrap:nowrap;
  align-items:center;
}

/* ══════════════════════════════════════════
   MOBILE RESPONSIVO — breakpoints
══════════════════════════════════════════ */

/* ── Tablet / mobile (≤ 768px) ── */
@media (max-width: 768px) {

  /* Header compacto */
  #dashHeader{ padding:.45rem .6rem; gap:.4rem; top:0; border-radius:10px; }

  /* Linha 1: logo menor, sem legenda, tema à direita */
  #hdr-logo{ height:36px; width:36px; }
  #hdr-title{ font-size:.78rem; }
  #hdr-sub{ font-size:.55rem; }
  .leg-wrap, .upd-badge{ display:none !important; }
  #themeBtn{ padding:5px 8px; font-size:.8rem; }

  /* Linha 2: filtros em grid 2 colunas, ações em linha */
  #hdr-controls{ flex-direction:column; gap:.35rem; align-items:stretch; }
  #hdr-filters{ display:grid; grid-template-columns:1fr 1fr; gap:.35rem; }
  #hdr-filters > *{ width:100%; font-size:.72rem; }
  #fPago{ grid-column:1 / -1; }
  #anoBtnLabel{ min-width:0 !important; font-size:.72rem; }

  /* Ações: linha com todos os botões sem quebra */
  #hdr-actions{
    display:grid;
    grid-template-columns:1fr 1fr 1fr;
    gap:.3rem;
    width:100%;
  }
  #hdr-actions .btn{
    font-size:.68rem;
    padding:5px 4px;
    justify-content:center;
    white-space:nowrap;
    text-align:center;
  }

  /* Dropdown de anos: abrir para cima em mobile para não sair da tela */
  #anoPanel{ left:0 !important; right:auto; z-index:500; min-width:100%; }

  /* Dash padding */
  #dash{ padding:.5rem .4rem 2rem; }

  /* Tab bar */
  #dash > div[style*="overflow-x"]{
    flex-wrap:nowrap !important;
  }
  .tab-btn{ font-size:.68rem; padding:5px 9px; white-space:nowrap; }

  /* KPI grid: 2 colunas */
  #kpiGrid{
    grid-template-columns: repeat(2,1fr) !important;
    gap:.4rem !important;
  }
  .kpi{ padding:.55rem .65rem; }
  .kpi-name{ font-size:.7rem; }
  .kpi-lbl{ font-size:.55rem; }
  .badge{ font-size:.58rem; padding:2px 5px; }

  /* Painéis: 1 coluna */
  #ov-row1,#ov-row2,#ov-row3,
  #at-row1,#df-row1,#di-row1{
    grid-template-columns:1fr !important;
  }

  /* Alturas canvas */
  div[style*="position:relative;height:400px"]{ height:260px !important; }
  div[style*="position:relative;height:500px"]{ height:300px !important; }
  div[style*="position:relative;height:350px"]{ height:240px !important; }
  div[style*="position:relative;height:460px"]{ height:280px !important; }
  div[style*="position:relative;height:330px"]{ height:220px !important; }
  div[style*="position:relative;height:310px"]{ height:220px !important; }
  div[style*="position:relative;height:420px"]{ height:260px !important; }

  .panel canvas{ max-width:100%; width:100% !important; }

  /* Top-N */
  .tn{ padding:2px 6px; font-size:.6rem; }
  .cf{ gap:.3rem; margin-bottom:.55rem; padding-bottom:.45rem; }
  .cf-label{ font-size:.58rem; }
  .sec{ font-size:.7rem; }

  /* Heatmap */
  #heatmap{ overflow-x:auto; -webkit-overflow-scrolling:touch; }
  .hcell{ width:36px; height:20px; font-size:.6rem; }

  /* Listas */
  #iegList,#fpList,#regList{ max-height:280px; overflow-y:auto; }
  .row-item{ padding:.32rem .4rem; gap:.35rem; }

  /* Tabela */
  #ptable{ overflow-x:auto; }
  table{ font-size:.67rem; }
  th,td{ padding:5px 6px; }
  #search{ width:120px; font-size:.7rem; }

  /* Radar */
  #rp1,#rp2{ font-size:.68rem; max-width:120px; }

  /* Tooltip info */
  .info-tip{ width:210px; right:0; left:auto; }

  /* Modais */
  #valBox{ max-height:92vh; border-radius:12px; }
  #valHead,#valBody,#valFoot{ padding:.65rem .85rem; }
}

/* ── Smartphone pequeno (≤ 420px) ── */
@media (max-width:420px){
  #hdr-logo{ height:30px; width:30px; }
  #hdr-title{ font-size:.7rem; }
  #hdr-sub{ font-size:.5rem; }

  #hdr-actions{
    grid-template-columns:1fr 1fr 1fr;
  }
  #hdr-actions .btn{ font-size:.62rem; padding:4px 3px; }

  #kpiGrid{
    grid-template-columns:repeat(2,1fr) !important;
    gap:.3rem !important;
  }
  .kpi{ padding:.45rem .5rem; }
  .kpi-name{ font-size:.65rem; }
  .tab-btn{ font-size:.62rem; padding:4px 7px; }
  table{ font-size:.62rem; }
  th,td{ padding:4px 5px; }
}

/* ─── SELEÇÃO PEREBAS — CAMPO FUT7 ─── */
.sel-ranking{display:flex;flex-direction:column;gap:.35rem;max-height:480px;overflow-y:auto;}
.sel-rank-item{display:flex;align-items:center;gap:.5rem;padding:.4rem .6rem;border-radius:8px;background:var(--surf2);border:1px solid var(--border);transition:all .2s;}
.sel-rank-item:hover{background:rgba(91,108,255,.1);border-color:var(--grass);}
.sel-rank-pos{width:22px;height:22px;border-radius:50%;display:flex;align-items:center;justify-content:center;font-size:.65rem;font-weight:900;flex-shrink:0;}
.sel-rank-nome{font-size:.76rem;font-weight:700;flex:1;}
.sel-rank-score{font-size:.7rem;font-weight:800;color:var(--grass);}
.sel-rank-badge{padding:2px 6px;border-radius:10px;font-size:.6rem;font-weight:700;background:rgba(91,108,255,.15);color:var(--grass);}
/* Campo Fut7 */
.campo-wrapper{
  position:relative;
  width:100%;
  max-width:420px;
  margin:0 auto;
  border-radius:12px;
  box-shadow:0 10px 40px rgba(0,0,0,.6);
  overflow:visible;
  /* Aspect ratio 380:520 — usa aspect-ratio nativo para garantir
     que height seja real em todos os níveis de zoom */
  aspect-ratio:380/520;
}
.campo-wrapper svg{
  position:absolute;
  top:0;left:0;
  width:100%;
  height:100%;
  border-radius:12px;
  display:block;
}
/* Overlay — mesma posição e dimensão que o SVG */
.campo-overlay{
  position:absolute;
  top:0;left:0;
  width:100%;
  height:100%;
  pointer-events:none;
}
.jcard{position:absolute;transform:translate(-50%,-50%);text-align:center;cursor:default;z-index:10;pointer-events:auto;transition:all .45s cubic-bezier(.34,1.56,.64,1);}
/* Escala por perspectiva — fundo menor, frente maior */
#jZagE .jcard-avatar,#jZagC .jcard-avatar,#jZagD .jcard-avatar{width:42px;height:42px;font-size:.48rem;}
#jMeiE .jcard-avatar,#jMeiD .jcard-avatar{width:50px;height:50px;font-size:.54rem;}
#jAtaE .jcard-avatar,#jAtaD .jcard-avatar{width:52px;height:52px;font-size:.56rem;}
.jcard-avatar{border-radius:50%;border:3px solid rgba(255,255,255,.9);display:flex;align-items:center;justify-content:center;font-weight:900;margin:0 auto 3px;box-shadow:0 4px 16px rgba(0,0,0,.7);transition:transform .2s,box-shadow .2s;line-height:1.2;padding:3px;color:#fff;word-break:break-word;text-shadow:0 1px 4px rgba(0,0,0,.9);position:relative;}
.jcard-avatar::after{content:'';position:absolute;inset:0;border-radius:50%;background:linear-gradient(135deg,rgba(255,255,255,.22),transparent 60%);pointer-events:none;}
.jcard:hover .jcard-avatar{transform:scale(1.15);box-shadow:0 8px 24px rgba(0,0,0,.8);}
.jcard-num{position:absolute;top:-5px;right:-5px;width:17px;height:17px;border-radius:50%;background:#fff;color:#111;font-size:.5rem;font-weight:900;display:flex;align-items:center;justify-content:center;box-shadow:0 1px 4px rgba(0,0,0,.5);}
.jcard-nome{font-size:.57rem;font-weight:800;color:#fff;text-shadow:0 1px 6px rgba(0,0,0,.95);white-space:nowrap;max-width:72px;overflow:hidden;text-overflow:ellipsis;background:rgba(0,0,0,.65);border-radius:4px;padding:1px 4px;display:inline-block;margin-top:2px;}
.jcard-pos{font-size:.45rem;font-weight:700;text-transform:uppercase;letter-spacing:.06em;color:#c9d1f3;text-shadow:0 1px 3px rgba(0,0,0,.9);background:rgba(0,0,0,.5);border-radius:3px;padding:0 3px;display:inline-block;margin-top:1px;}
.jcard-stat{font-size:.46rem;font-weight:700;color:#fef9c3;text-shadow:0 1px 3px rgba(0,0,0,.9);background:rgba(0,0,0,.5);border-radius:3px;padding:0 3px;display:inline-block;margin-top:1px;}
.jcard.zag  .jcard-avatar{background:linear-gradient(145deg,#0369a1,#0ea5e9);}
.jcard.meia .jcard-avatar{background:linear-gradient(145deg,#b45309,#f59e0b);}
.jcard.ata  .jcard-avatar{background:linear-gradient(145deg,#b91c1c,#e63c41);}
.jcard.gol  .jcard-avatar{background:linear-gradient(145deg,#7c3aed,#a78bfa);}
@media(max-width:768px){
  .campo-wrapper{max-width:100%;}
  #jZagE .jcard-avatar,#jZagC .jcard-avatar,#jZagD .jcard-avatar{width:34px;height:34px;font-size:.42rem;}
  #jMeiE .jcard-avatar,#jMeiD .jcard-avatar{width:40px;height:40px;font-size:.46rem;}
  #jAtaE .jcard-avatar,#jAtaD .jcard-avatar{width:44px;height:44px;font-size:.5rem;}
  .jcard-nome{font-size:.5rem;max-width:60px;}
  .jcard-pos,.jcard-stat{font-size:.4rem;}
  .jcard-num{width:14px;height:14px;font-size:.42rem;}
}

/* ── Impressão PDF ── */
#printMenu{position:fixed;z-index:20000;background:var(--surf);border:1px solid var(--border);border-radius:12px;box-shadow:0 8px 32px #0008;padding:.5rem;min-width:220px;display:none;flex-direction:column;gap:.3rem}
#printMenu button{display:flex;align-items:center;gap:.6rem;width:100%;padding:.65rem .9rem;border:none;border-radius:8px;cursor:pointer;font-size:.82rem;font-weight:600;background:transparent;color:var(--text);text-align:left;transition:background .15s}
#printMenu button:hover{background:var(--surf2)}
#printOverlay{position:fixed;inset:0;z-index:19999;display:none}
/* Folha A4 retrato para impressão */



/* AJUSTE MOBILE v4 — enquadra filtros, KPIs, gráficos, tabelas e Seleção em telas de celular */
@media (max-width:768px){
  html,body{max-width:100%;overflow-x:hidden}
  #dash{padding:.5rem .45rem 2rem !important}
  /* colunas de grid nunca crescem além da tela (min-content) */
  #poverview{grid-template-columns:minmax(0,1fr) !important}
  #ov-row1,#ov-row2,#ov-row3,#at-row1,#df-row1,#di-row1,#pselecao > div{grid-template-columns:minmax(0,1fr) !important}
  .panel > *,.card{min-width:0;max-width:100%}
  .card[style*="padding:1.1rem"]{padding:.7rem !important}
  /* cabeçalho: não gruda na tela (libera altura para os gráficos); data e legenda visíveis */
  #dashHeader{position:static !important}
  #hdr-top{flex-wrap:wrap !important}
  #hdr-meta{order:5;flex:1 0 100%;margin:0 !important;flex-direction:row !important;align-items:center;gap:.4rem;flex-wrap:wrap}
  .upd-badge{display:inline-flex !important;font-size:.6rem;padding:2px 7px}
  .leg-wrap{display:inline-flex !important}
  .leg-btn{padding:3px 8px;font-size:.62rem}
  .leg-wrap:hover .leg-panel,.leg-wrap:focus-within .leg-panel{display:block}
  .leg-panel{position:fixed !important;left:.5rem !important;right:.5rem !important;top:auto !important;bottom:.5rem;min-width:0 !important;max-height:70vh;overflow:auto;z-index:600}
  .leg-table{font-size:.66rem}
  /* abas: todas visíveis, 4 por linha, sem rolagem lateral */
  #dash > div[style*="overflow-x"]{display:grid !important;grid-template-columns:repeat(4,minmax(0,1fr));gap:.3rem !important;overflow:visible !important;padding:.35rem !important}
  .tab-btn{padding:6px 2px !important;font-size:.63rem !important;line-height:1.2;white-space:normal !important;text-align:center}
  /* controles Top-N e títulos */
  .cf{flex-wrap:wrap}
  .cf .sec{flex:1 1 100%}
  .cf-right{flex:1 1 100%;justify-content:space-between}
  .info-tip{max-width:calc(100vw - 2.4rem) !important}
  /* heatmap e tabelas de apoio: cabem na largura da tela */
  #heatmap{overflow-x:visible !important}
  #heatmap table{min-width:0 !important;width:100%}
  #heatmap th,#heatmap td{padding:4px 2px !important;font-size:.6rem !important}
  .hcell{width:100% !important;min-width:28px;max-width:46px;height:20px;margin:0 auto;font-size:.58rem !important}
  /* tabela completa: rolagem lateral só dentro do cartão, com Col. e Jogador fixos */
  #ptable .card > div:first-child{padding:.5rem .6rem !important;gap:.4rem !important}
  #ptable #search{width:100% !important;flex:1 1 100%}
  #ptable table{font-size:.64rem;width:max-content;min-width:100%}
  #ptable th,#ptable td{padding:5px 5px;white-space:nowrap}
  #ptable th:nth-child(1),#ptable td:nth-child(1){position:sticky;left:0;z-index:3;min-width:38px;max-width:38px;width:38px;background:var(--surf);padding-left:3px;padding-right:3px}
  #ptable th:nth-child(2),#ptable td:nth-child(2){position:sticky;left:38px;z-index:3;min-width:92px;max-width:104px;overflow:hidden;text-overflow:ellipsis;background:var(--surf);box-shadow:2px 0 0 var(--border)}
  #ptable th:nth-child(1),#ptable th:nth-child(2){background:var(--surf2);z-index:4}
  /* Seleção: campo em cima, ranking embaixo, em largura total */
  .campo-wrapper{max-width:360px}
  .sel-ranking{max-height:none}
  .sel-rank-item{flex-wrap:wrap;row-gap:2px}
  /* gráficos */
  .panel canvas{max-width:100% !important}
  #pprofile .cf-right{gap:.35rem}
  #rp1,#rp2{max-width:none;flex:1 1 0;min-width:0}
  /* campos de texto: 16px evita o zoom automático do iOS ao focar */
  input,select{font-size:16px}
  #hdr-filters > *{font-size:.8rem}
}
@media (max-width:420px){
  .tab-btn{font-size:.58rem !important}
  .kpi{padding:.4rem .45rem}
  .kpi-name{font-size:.62rem}
  .campo-wrapper{max-width:100%}
}

/* ═══ JOGOS DO ANO ═══ */
body:not(.jg-admin-on) .jg-adm{display:none !important}
body.jg-admin-on .jg-pub{display:none !important}
body.jg-no-scroll{overflow:hidden}
.jg-status{font-size:.7rem;padding:3px 10px;border-radius:20px;background:var(--surf2);border:1px solid var(--border);color:var(--muted);max-width:100%}
.jg-status.ok{color:#5aa81a;border-color:#5aa81a55;background:#5aa81a14}
.jg-status.warn{color:#d97706;border-color:#d9770655;background:#d9770614}
.jg-status.err{color:#e63c41;border-color:#e63c4155;background:#e63c4114}
.jg-bar{display:flex;gap:.45rem;flex-wrap:wrap;margin:.1rem 0 .8rem}
.jg-btn{min-height:44px;padding:0 14px;border-radius:10px;border:1px solid var(--border);background:var(--surf2);color:var(--text);font-weight:700;font-size:.82rem;cursor:pointer;display:inline-flex;align-items:center;justify-content:center;gap:6px;transition:border .15s,background .15s}
.jg-btn:hover{border-color:var(--grass)}
.jg-pri{background:var(--grass) !important;border-color:var(--grass) !important;color:#fff !important}
.jg-perigo{color:#e63c41 !important;border-color:#e63c4166 !important}
.jg-grande{width:100%;min-height:52px;font-size:.95rem}
.jg-mini{min-height:38px;padding:0 10px;border-radius:8px;border:1px solid var(--border);background:var(--surf2);color:var(--text);font-weight:700;font-size:.74rem;cursor:pointer}
.jg-mini:hover{border-color:var(--grass)}
.jg-anos{display:flex;gap:.45rem;flex-wrap:wrap;margin-bottom:.9rem}
.jg-ano{min-width:76px;min-height:46px;padding:0 14px;font-size:1.05rem;font-weight:900;border-radius:10px;border:1px solid var(--border);background:var(--surf2);color:var(--muted);cursor:pointer}
.jg-ano.on{background:var(--grass);border-color:var(--grass);color:#fff}
.jg-cards{display:grid;grid-template-columns:repeat(auto-fit,minmax(108px,1fr));gap:.5rem;margin-bottom:.8rem}
.jg-card{background:var(--surf2);border:1px solid var(--border);border-radius:10px;padding:.55rem .6rem;text-align:center;min-width:0}
.jg-card-v{font-size:1.05rem;font-weight:900;overflow-wrap:anywhere}
.jg-card-l{font-size:.62rem;text-transform:uppercase;letter-spacing:.06em;color:var(--muted);margin-top:2px}
.jg-aviso{display:flex;gap:.6rem;align-items:center;justify-content:space-between;flex-wrap:wrap;padding:.6rem .8rem;border-radius:10px;font-size:.78rem;margin:.5rem 0;border:1px solid var(--border);background:var(--surf2);line-height:1.45}
.jg-aviso.ok{border-color:#5aa81a55;background:#5aa81a12}
.jg-aviso.warn{border-color:#d9770666;background:#d9770612}
.jg-aviso.err{border-color:#e63c4166;background:#e63c4112}
.jg-vazio{padding:1.4rem .8rem;text-align:center;color:var(--muted);font-size:.85rem;border:1px dashed var(--border);border-radius:10px}
.jg-sec{margin-top:1.1rem}
.jg-sec-h{display:flex;justify-content:space-between;align-items:baseline;gap:.5rem;flex-wrap:wrap;margin-bottom:.55rem}
.jg-dica{font-size:.7rem;color:var(--muted)}
.jg-ctrl{display:grid;grid-template-columns:repeat(3,minmax(0,1fr));gap:.4rem;margin-bottom:.6rem}
.jg-ctrl select{width:100%;min-height:42px}
.jg-insight{font-size:.78rem;line-height:1.5;padding:.55rem .75rem;border-radius:10px;background:#5aa81a12;border:1px solid #5aa81a40;margin:.4rem 0}
.jg-chart{position:relative;height:220px;margin:.5rem 0}
.jg-scroll{overflow-x:auto;-webkit-overflow-scrolling:touch;border:1px solid var(--border);border-radius:10px}
.jg-tab{width:max-content;min-width:100%;border-collapse:collapse;font-size:.74rem}
.jg-tab th,.jg-tab td{padding:7px 9px;border-bottom:1px solid var(--border);white-space:nowrap;text-align:center;position:static}
.jg-tab thead th{background:var(--surf2);color:var(--muted);font-size:.64rem;text-transform:uppercase;letter-spacing:.04em}
.jg-tab .jg-sticky{position:sticky;left:0;background:var(--surf);text-align:left;z-index:2;min-width:104px;max-width:150px;overflow:hidden;text-overflow:ellipsis;box-shadow:2px 0 0 var(--border)}
.jg-tab thead .jg-sticky{background:var(--surf2)}
.jg-dim{opacity:.55}
.jg-best{font-weight:900;box-shadow:inset 0 0 0 1px #5aa81a}
.jg-nd{color:var(--muted)}
.jg-mel{color:var(--muted);font-weight:700}
.jg-grupo th,.jg-grupo td{font-weight:800}
.jg-dif{white-space:normal !important;text-align:left !important;min-width:220px;font-size:.7rem;line-height:1.5}
.jg-nota{font-size:.66rem;color:var(--muted);margin-top:.45rem}
details.jg-mes{border:1px solid var(--border);border-radius:10px;margin:.5rem 0;background:var(--surf)}
details.jg-mes > summary{padding:.75rem .85rem;font-weight:800;cursor:pointer;min-height:46px;display:flex;align-items:center;gap:.6rem}
.jg-dia{padding:.65rem .85rem;border-top:1px solid var(--border)}
.jg-dia-h{display:flex;gap:.5rem;align-items:center;flex-wrap:wrap;margin-bottom:.3rem}
.jg-acoes{display:flex;gap:.4rem;margin-left:auto}
.jg-lin{font-size:.74rem;line-height:1.5;margin:.15rem 0}
.jg-p{border:1px solid var(--border);border-radius:10px;padding:.5rem .65rem;margin:.45rem 0;background:var(--surf2)}
.jg-obs{margin:.3rem 0 .1rem}
.jg-p-h{display:flex;gap:.5rem;align-items:center;flex-wrap:wrap;margin-bottom:.25rem}
.jg-res{white-space:nowrap;font-size:.66rem;font-weight:800;padding:2px 8px;border-radius:20px;border:1px solid var(--border)}
.jg-res.jr-A{color:#0ea5e9;border-color:#0ea5e988}.jg-res.jr-B{color:#f97316;border-color:#f9731688}.jg-res.jr-E{color:#a3a3a3}.jg-res.jr-N{color:#e63c41}
.jg-pl{font-weight:900;font-size:.8rem}
.jg-times{display:grid;grid-template-columns:1fr 1fr;gap:.4rem}
.jg-t{font-size:.72rem;line-height:1.45;padding:.35rem .5rem;border-radius:8px;overflow-wrap:anywhere}
.jg-tA{background:#0ea5e914;border:1px solid #0ea5e944}.jg-tB{background:#f9731614;border:1px solid #f9731644}
.jg-evs,.jg-chs{display:flex;flex-wrap:wrap;gap:2px;margin-top:.3rem}
.jg-ch{display:inline-block;padding:3px 9px;border-radius:20px;background:var(--surf2);border:1px solid var(--border);font-size:.72rem}
.jg-chev{padding:2px 4px 2px 9px}
.jg-tk{border:0;background:transparent;color:var(--text);font-size:.8rem;padding:6px 7px;min-height:36px;min-width:36px;cursor:pointer}
/* tela de lançamento (folha) */
.jg-modal{display:none;position:fixed;inset:0;z-index:10050;background:#000b;align-items:flex-end;justify-content:center}
.jg-modal.open{display:flex}
.jg-sheet{background:var(--pitch);color:var(--text);width:100%;max-width:720px;height:100vh;height:100dvh;display:flex;flex-direction:column;overflow:hidden}
@media(min-width:769px){.jg-modal{align-items:center}.jg-sheet{height:min(92vh,880px);border-radius:16px;border:1px solid var(--border)}}
.jg-sh-h{display:flex;align-items:center;gap:.6rem;padding:.7rem .9rem;border-bottom:1px solid var(--border);background:var(--surf);flex-shrink:0}
.jg-sh-h b{flex:1;font-size:.95rem}
.jg-x{min-width:44px;min-height:44px;border-radius:10px;border:1px solid var(--border);background:var(--surf2);color:var(--text);font-size:1.1rem;cursor:pointer}
.jg-sh-b{flex:1;overflow-y:auto;padding:.9rem;-webkit-overflow-scrolling:touch;overscroll-behavior:contain}
.jg-sh-f{display:flex;gap:.5rem;padding:.7rem .9rem calc(.7rem + env(safe-area-inset-bottom));border-top:1px solid var(--border);background:var(--surf);flex-shrink:0}
.jg-sh-f .jg-btn{flex:1}
.jg-lb{display:block;font-size:.7rem;font-weight:700;color:var(--muted);margin:.7rem 0 .25rem;text-transform:uppercase;letter-spacing:.05em}
.jg-in{width:100%;min-height:46px;font-size:16px !important;padding:0 12px;border-radius:10px;margin:.2rem 0}
.jg-2{display:grid;grid-template-columns:1fr 1fr;gap:.5rem}
.jg-erro{color:#e63c41;font-size:.78rem;min-height:1.1em;margin-top:.4rem;line-height:1.4}
.jg-ok{color:#5aa81a;font-size:.78rem;margin:.4rem 0;line-height:1.4}
.jg-alerta{color:#d97706;font-weight:700}
.jg-bl{border:1px solid var(--border);border-radius:12px;padding:.65rem .75rem;margin:.65rem 0;background:var(--surf)}
.jg-blA{border-left:4px solid #0ea5e9}.jg-blB{border-left:4px solid #f97316}
.jg-bl-h{display:flex;align-items:center;gap:.5rem;margin-bottom:.35rem}
.jg-bl-h b{flex:1;font-size:.82rem}
.jg-gr{font-size:.66rem;text-transform:uppercase;letter-spacing:.07em;color:var(--muted);margin:.9rem 0 .2rem;font-weight:800}
.jg-li{display:flex;align-items:center;gap:.7rem;min-height:50px;padding:0 .3rem;border-bottom:1px solid var(--border);cursor:pointer}
.jg-li input{width:22px;height:22px;accent-color:var(--grass);flex-shrink:0}
.jg-li span{flex:1;font-weight:600;font-size:.92rem}
.jg-li em{font-style:normal;font-size:.66rem;color:var(--muted);font-weight:800}
.jg-li small{font-size:.62rem;color:#d97706}
.jg-li.dis{opacity:.45;cursor:not-allowed}
.jg-novo{margin:1rem 0;border:1px dashed var(--border);border-radius:10px;padding:.5rem .7rem}
.jg-novo summary{min-height:44px;display:flex;align-items:center;font-weight:700;cursor:pointer}
.jg-lj{display:flex;align-items:center;gap:.5rem;min-height:52px;border-bottom:1px solid var(--border)}
.jg-nm{flex:1;font-weight:600;font-size:.88rem;overflow-wrap:anywhere}
.jg-sp{width:84px !important;min-height:40px !important;padding:0 6px !important}
.jg-pg{display:flex;align-items:center;gap:.3rem;font-weight:900;color:var(--grass);min-width:50px}
.jg-pg input{width:22px;height:22px;accent-color:var(--grass)}
.jg-seg{display:grid;grid-template-columns:repeat(3,1fr);gap:.4rem}
.jg-sg{min-height:50px;border-radius:10px;border:1px solid var(--border);background:var(--surf2);color:var(--text);font-weight:800;font-size:.78rem;cursor:pointer;padding:0 4px}
.jg-sg.on{background:var(--grass);border-color:var(--grass);color:#fff}
.jg-evbtn{display:grid;grid-template-columns:1fr 1fr;gap:.5rem}
.jg-eb{min-height:58px;border-radius:12px;border:1px solid var(--border);background:var(--surf2);color:var(--text);font-weight:800;font-size:.8rem;cursor:pointer;display:flex;align-items:center;justify-content:center;gap:.5rem}
.jg-eb span{font-size:1.3rem}
.jg-grid{display:grid;grid-template-columns:repeat(2,1fr);gap:.4rem;margin:.5rem 0}
.jg-pl-b{min-height:50px;border-radius:10px;border:2px solid var(--border);background:var(--surf2);color:var(--text);font-weight:700;font-size:.82rem;cursor:pointer;padding:0 6px;overflow-wrap:anywhere}
.jg-pl-b.tA{border-color:#0ea5e9}.jg-pl-b.tB{border-color:#f97316}.jg-pl-b.semast{grid-column:1 / -1;border-style:dashed}
.jg-ol{margin:.5rem 0 .3rem 1.1rem;font-size:.78rem;line-height:1.6}
@media(max-width:600px){.jg-ctrl{grid-template-columns:1fr}}
@media(max-width:768px){
  #dash > div[style*="overflow-x"]{grid-template-columns:repeat(3,minmax(0,1fr)) !important}
  .jg-chart{height:200px}
  .jg-bar .jg-btn{flex:1 1 calc(50% - .45rem)}
  .jg-bar .jg-pri,.jg-bar .jg-pub{flex-basis:100%}
  .jg-tab .jg-sticky{min-width:92px;max-width:110px}
}
.jg-trow{display:flex;align-items:center;gap:.5rem;margin-top:.5rem}
.jg-trow b{flex:1;font-size:.82rem}
.jg-letras{display:flex;gap:.4rem;margin:.2rem 0 .4rem}
.jg-lt{min-width:46px;min-height:44px;border-radius:10px;border:1px solid var(--border);background:var(--surf2);color:var(--text);font-weight:900;font-size:.95rem;cursor:pointer}
.jg-lt.on{background:var(--grass);border-color:var(--grass);color:#fff}
.jg-lt:disabled{opacity:.35;cursor:not-allowed}
.jg-emp{border-color:#d9770699;background:#d9770614}
.jg-emp small{color:#d97706;font-weight:800}

/* graficos nunca passam da largura da tela */
.jg-sec,.jg-chart,.ana-chart{min-width:0;max-width:100%}
.jg-chart,.ana-chart{overflow:hidden}
.jg-chart canvas,.ana-chart canvas{display:block;max-width:100% !important}
@media(max-width:768px){.jg-chart canvas,.ana-chart canvas{width:100% !important}canvas{max-width:100% !important}}

/* tabela de periodos no celular: rotulo curto, celulas compactas e dica de rolagem */
.jg-sm,.jg-hint{display:none}
@media(max-width:768px){
  .jg-lg{display:none}.jg-sm{display:inline}.jg-hint{display:inline;font-weight:700}
  .jg-tab th,.jg-tab td{padding:6px 4px !important}
  .jg-tab td.jg-c{font-size:.78rem !important;min-width:46px;text-align:center}
  .jg-tab thead th{font-size:.7rem !important;letter-spacing:0 !important;white-space:nowrap}
  .jg-tab .jg-sticky{max-width:88px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
  html,body{max-width:100vw;overflow-x:hidden}
  .panel{overflow-x:clip}
}

/* IA: preencher o dia pela foto */
.jg-ia{margin:.5rem 0;border-color:#5b6cff !important;background:linear-gradient(135deg,#4f63e822,#e63c4122) !important}
.jg-ia-bt{display:grid;gap:.5rem;margin:.6rem 0}
.jg-ia-bt .jg-btn{text-align:center;justify-content:center;cursor:pointer}
.jg-thumbs{display:flex;gap:.4rem;overflow-x:auto;margin-bottom:.4rem}.jg-thumbs img{height:84px;border-radius:8px;border:1px solid var(--border)}
.jg-ianm{display:grid;grid-template-columns:minmax(0,.9fr) minmax(0,1.1fr);gap:.5rem;align-items:center;margin:.3rem 0}
.jg-ianm .jg-in{margin:0}.jg-ianm-r{font-weight:700;font-size:.85rem;word-break:break-word}.jg-ianm.pend .jg-in{border-color:#e63c41}
@media(max-width:480px){.jg-ianm{grid-template-columns:1fr}}
textarea.jg-in{background:var(--surf2);color:var(--text);border:1px solid var(--border);font-family:inherit}

/* cadastro de jogadores */
.jg-fls{display:flex;flex-wrap:wrap;gap:.35rem;margin:.5rem 0}
.jg-fl{border:1px solid var(--border);background:var(--surf2);color:var(--text);border-radius:999px;padding:6px 12px;font-size:.8rem;cursor:pointer}.jg-fl.on{background:#4f63e8;border-color:#7385ff;color:#fff}
.jg-lj.jg-cad{display:flex;width:100%;justify-content:space-between;align-items:center;gap:.5rem;text-align:left;background:var(--surf2);border:1px solid var(--border);border-radius:10px;padding:10px 12px;margin:.3rem 0;color:var(--text);cursor:pointer;font:inherit}
.jg-cad-n{min-width:0;flex:1;word-break:break-word}.jg-cad-c{display:flex;align-items:center;gap:.35rem;flex-shrink:0;flex-wrap:wrap;justify-content:flex-end}
.jg-pos{font-size:.7rem;font-weight:800;border:1px solid var(--border);border-radius:6px;padding:2px 6px;color:var(--muted)}
.jg-st{font-size:.7rem;font-weight:800;border-radius:6px;padding:2px 7px}.jg-st.ad{background:#5aa81a33;color:#9be34a}.jg-st.in{background:#e63c4133;color:#ff7b7f}
.jg-seg{display:grid;grid-template-columns:1fr 1fr;gap:.4rem}.jg-seg label{display:block}.jg-seg input{position:absolute;opacity:0;pointer-events:none}
.jg-seg span{display:block;text-align:center;border:1px solid var(--border);border-radius:10px;padding:10px;background:var(--surf2);font-weight:700;cursor:pointer}
.jg-seg input:checked+span{background:#4f63e8;border-color:#7385ff;color:#fff}

/* fotos dos jogadores */
.jg-av{width:30px;height:30px;border-radius:50%;object-fit:cover;flex-shrink:0;border:1.5px solid var(--border);background:var(--surf2);display:inline-block}
.jg-av.g{width:84px;height:84px;border-width:2px}
.jg-av-i{display:inline-flex !important;align-items:center;justify-content:center;font-size:.72rem;font-weight:800;color:var(--muted);letter-spacing:.02em;line-height:1;text-transform:none}
.jg-av.g.jg-av-i{font-size:1.5rem}
.kpi-name{display:flex !important;align-items:center;gap:.4rem}
.kpi-nm{min-width:0;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
.jg-foto{display:flex;align-items:center;gap:.8rem;margin:.2rem 0 .3rem}.jg-foto-bt{display:flex;flex-wrap:wrap;gap:.4rem}
.jg-lj.jg-cad .jg-av{margin-right:.55rem}
@media(max-width:480px){.jg-av{width:24px;height:24px}.jg-av.g{width:72px;height:72px}.kpi-name{gap:.3rem}}
.jg-st.cv{background:#f59e0b33;color:#fbbf24}
.jg-seg.tres{grid-template-columns:repeat(3,1fr)}.jg-seg.tres span{padding:10px 4px;font-size:.82rem}

/* seleção em lote no cadastro */
.jg-btn.jg-on{background:#4f63e8;border-color:#7385ff;color:#fff}
.jg-multi{border:1px solid #7385ff;border-radius:12px;padding:.6rem .7rem;margin:.5rem 0}
.jg-multi .jg-bl-h{display:flex;justify-content:space-between;align-items:center;gap:.5rem;flex-wrap:wrap}
.jg-ck{width:20px;height:20px;border:2px solid var(--border);border-radius:6px;flex-shrink:0;margin-right:.55rem;display:inline-flex;align-items:center;justify-content:center;background:var(--surf)}
.jg-cad.sel{border-color:#7385ff;background:#4f63e822}.jg-cad.sel .jg-ck{background:#4f63e8;border-color:#7385ff}.jg-cad.sel .jg-ck::after{content:'✓';color:#fff;font-size:.8rem;font-weight:800;line-height:1}
.jg-bar2{display:flex;gap:.4rem}.jg-bar2 .jg-btn{flex:1}

/* linha do cadastro: ficha + bandeiras de situação */
.jg-lj.jg-cad{display:flex;flex-wrap:wrap;align-items:center;gap:.4rem .6rem;width:100%;background:var(--surf2);border:1px solid var(--border);border-radius:10px;padding:8px 10px;margin:.3rem 0}
.jg-cad-main{display:flex;align-items:center;gap:.5rem;flex:1 1 200px;min-width:0;background:none;border:0;color:var(--text);font:inherit;text-align:left;cursor:pointer;padding:2px 0}
.jg-cad-main .jg-cad-n{flex:1;min-width:0}
.jg-flags{display:inline-flex;gap:3px;flex:0 0 auto;max-width:100%}
.jg-flag{border:1px solid var(--border);background:transparent;color:var(--muted);border-radius:8px;padding:6px 8px;font-size:.7rem;font-weight:700;cursor:pointer;white-space:nowrap}
.jg-flag.on.ad{background:#5aa81a33;border-color:#5aa81a;color:#9be34a}
.jg-flag.on.in{background:#e63c4133;border-color:#e63c41;color:#ff7b7f}
.jg-flag.on.cv{background:#f59e0b33;border-color:#f59e0b;color:#fbbf24}
@media(max-width:480px){.jg-flags{width:100%}.jg-flag{flex:1;padding:7px 4px}}

/* ── modo banco de dados (Supabase): conta, acessos e convites ── */
.jg-sbb{display:none !important}
body:not(.jg-master-on) .jg-master{display:none !important}
body.jg-sb-on .jg-leg{display:none !important}
body.jg-sb-on.jg-admin-on .jg-sbb{display:inline-flex !important}
#jgContaBtn{display:none}
body.jg-sb-on #jgContaBtn{display:inline-flex;align-items:center;gap:.3rem}
.jg-codigo{font:700 1.55rem/1.3 ui-monospace,SFMono-Regular,Menlo,Consolas,monospace;letter-spacing:.14em;text-align:center;padding:.75rem .4rem;border:2px dashed var(--grass);border-radius:12px;margin:.55rem 0;user-select:all;-webkit-user-select:all}
.jg-ac{display:flex;flex-wrap:wrap;gap:.4rem .5rem;align-items:center;padding:.6rem 0;border-bottom:1px solid var(--border)}
.jg-ac b{flex:1 1 100%;word-break:break-all;font-size:.82rem}
.jg-ac .jg-dica{flex:1 1 auto;margin:0}

/* ══════════════════════════════════════════
   TIPOGRAFIA E LAYOUT v2 — leitura confortável em todas as abas
   Escala: base 18px no desktop, 16px no celular; nada abaixo de 12px
══════════════════════════════════════════ */
html{font-size:112.5%;-webkit-text-size-adjust:100%}
@media (max-width:1099px){html{font-size:106.25%}}
@media (max-width:768px){html{font-size:100%}}
body{font-family:Inter,"Segoe UI",system-ui,-apple-system,Roboto,sans-serif;line-height:1.5;font-variant-numeric:tabular-nums;-webkit-font-smoothing:antialiased;text-rendering:optimizeLegibility}
/* piso para tamanhos inline minúsculos (inclui o que o JS gera) */
[style*="font-size:.56rem"],[style*="font-size:.58rem"],[style*="font-size:.6rem"],[style*="font-size:.62rem"],[style*="font-size:.63rem"],[style*="font-size:.64rem"],[style*="font-size:.65rem"],[style*="font-size:.66rem"],[style*="font-size:.67rem"],[style*="font-size:.68rem"]{font-size:.78rem !important}
[style*="font-size:.69rem"],[style*="font-size:.7rem"],[style*="font-size:.71rem"],[style*="font-size:.72rem"],[style*="font-size:.73rem"],[style*="font-size:.74rem"]{font-size:.85rem !important}
[style*="font-size:.75rem"],[style*="font-size:.76rem"],[style*="font-size:.77rem"],[style*="font-size:.78rem"],[style*="font-size:.79rem"],[style*="font-size:.8rem"]{font-size:.92rem !important}

[style*="font-size:1.3rem"]{font-size:1.75rem !important}
/* cabeçalho */
#dashHeader{border-radius:18px;padding:.85rem 1.1rem;gap:.7rem;box-shadow:0 6px 28px rgba(0,0,0,.25)}
#hdr-logo{height:58px;width:58px;border-radius:12px}
#hdr-title{font-size:1.3rem;letter-spacing:-.025em}
#hdr-sub{font-size:.82rem;margin-top:3px}
.leg-btn,.upd-badge,.storage-badge{font-size:.82rem;padding:5px 12px}
#themeBtn{font-size:1.05rem}
#hdr-controls{flex-wrap:wrap;gap:.6rem}
#hdr-filters{flex:1 1 640px}
#hdr-filters > *{min-width:190px;white-space:nowrap;text-overflow:ellipsis}
#hdr-actions{flex-wrap:wrap}
#anoBtnLabel{white-space:nowrap}
@media (min-width:769px){#dash > div[style*="overflow-x"]{flex-wrap:wrap !important;gap:.35rem !important}.tab-btn{flex:1 1 auto;text-align:center}}
/* cards, KPIs, badges */
.card{border-radius:18px;box-shadow:0 2px 10px rgba(0,0,0,.18)}
#kpiGrid{grid-template-columns:repeat(auto-fit,minmax(172px,1fr)) !important;gap:.9rem !important}
.kpi{padding:.85rem 1rem;border-radius:16px}
@media (min-width:1100px){#kpiGrid{grid-template-columns:repeat(5,minmax(0,1fr)) !important}}
.kpi-lbl{font-size:.74rem;letter-spacing:.08em;margin-top:6px}
.kpi-name{font-size:1.12rem;margin-top:3px}
.badge{font-size:.82rem;padding:3px 11px}
.sec{font-size:1.08rem;font-weight:800}
/* navegação e controles */
.tab-btn{font-size:.92rem;padding:10px 10px;border-radius:12px}
input,select{font-size:.95rem;padding:9px 13px;border-radius:10px}
.btn{font-size:.9rem;padding:9px 16px;border-radius:10px}
.cf{gap:.7rem;margin-bottom:1rem;padding-bottom:.9rem}
.cf-label{font-size:.82rem}
.tn{font-size:.85rem;padding:5px 13px;border-radius:8px}
.info-btn{width:26px;height:26px;font-size:.85rem}
.info-tip{font-size:.9rem;width:340px;line-height:1.6}
.info-tip strong{font-size:.82rem}
/* tabelas */
table{font-size:.98rem}
th{font-size:.78rem;padding:13px 12px;letter-spacing:.06em}
td{padding:12px 12px}
.rb{width:32px;height:32px;font-size:.88rem}
.hcell{width:64px;height:32px;font-size:.88rem;border-radius:7px}
.pbar{height:7px;max-width:130px}
.row-item{padding:.6rem .7rem;gap:.7rem;font-size:.98rem}
.ano-check-item{font-size:.92rem;padding:6px 8px}
.ano-check-item input[type=checkbox]{width:17px;height:17px}
#ptable th,#ptable td{padding-left:8px;padding-right:8px}
#ptable table{font-size:.92rem}
/* legenda de scouts */
.leg-panel{min-width:560px;padding:.9rem}
.leg-table{font-size:.88rem}
.leg-table th{font-size:.76rem;padding:7px 10px}
.leg-table td{padding:6px 10px}
.leg-obs{font-size:.8rem}
/* modais */
#valHead{padding:1.2rem 1.4rem}
.val-sec-head{font-size:.9rem}
.val-row{font-size:.9rem;padding:.55rem 1rem}
.val-chip,.val-badge-e,.val-badge-w{font-size:.78rem}
.val-line{font-size:.82rem}
#pwdBox h2{font-size:1.2rem}
#pwdBox p,#pwdErr{font-size:.9rem}
#printMenu button{font-size:.95rem}
/* Seleção Perebas */
.sel-rank-item{padding:.55rem .8rem;gap:.7rem}
.sel-rank-pos{width:28px;height:28px;font-size:.8rem}
.sel-rank-nome{font-size:.98rem}
.sel-rank-score{font-size:.88rem}
.sel-rank-badge{font-size:.76rem;padding:3px 9px}
.campo-wrapper{max-width:520px}
#jZagE .jcard-avatar,#jZagC .jcard-avatar,#jZagD .jcard-avatar{width:54px !important;height:54px !important}
#jMeiE .jcard-avatar,#jMeiD .jcard-avatar{width:62px !important;height:62px !important}
#jAtaE .jcard-avatar,#jAtaD .jcard-avatar,#jGol .jcard-avatar{width:66px !important;height:66px !important}
.jcard-avatar{font-size:.66rem !important}
.jcard-num{width:22px;height:22px;font-size:.7rem}
.jcard-nome{font-size:.8rem !important;max-width:110px}
.jcard{width:max-content;display:flex;flex-direction:column;align-items:center}
.jcard-avatar{word-break:normal !important;white-space:nowrap}
.jcard-nome,.jcard-pos,.jcard-stat{display:block !important;white-space:nowrap;text-align:center}
.jcard-pos,.jcard-stat{font-size:.64rem}
/* gráficos mais altos para os rótulos maiores */
@media (min-width:769px){
  div[style*="position:relative;height:400px"]{height:450px !important}
  div[style*="position:relative;height:350px"]{height:400px !important}
}
/* ── Jogos do ano ── */
.jg-status{font-size:.82rem}
.jg-card-v{font-size:1.2rem}
.jg-card-l{font-size:.74rem}
.jg-dica{font-size:.84rem}
.jg-insight{font-size:.92rem}
.jg-tab{font-size:.9rem}
.jg-tab thead th{font-size:.76rem}
.jg-nota{font-size:.82rem;line-height:1.55}
.jg-dif{font-size:.84rem}
.jg-lin{font-size:.92rem}
.jg-t{font-size:.88rem}
.jg-ch{font-size:.86rem}
.jg-res{font-size:.78rem}
.jg-pl{font-size:1rem}
.jg-vazio{font-size:.98rem}
.jg-lb{font-size:.82rem}
.jg-gr{font-size:.78rem}
.jg-li span{font-size:1.02rem}
.jg-li em{font-size:.78rem}
.jg-li small{font-size:.76rem}
.jg-nm{font-size:1rem}
.jg-ol{font-size:.92rem}
.jg-erro,.jg-ok{font-size:.9rem}
.jg-bl-h b{font-size:.95rem}
.jg-sh-h b{font-size:1.08rem}
/* ══ celular ══ */
@media (max-width:768px){
  #hdr-filters{flex:0 0 auto}
  #hdr-filters > *{min-width:0;white-space:normal}
  #dashHeader{padding:.7rem .8rem;border-radius:14px}
  #hdr-logo{height:44px;width:44px}
  #hdr-title{font-size:1.02rem}
  #hdr-sub{font-size:.74rem}
  .upd-badge{font-size:.74rem !important;padding:3px 9px !important}
  .leg-btn{font-size:.76rem !important;padding:4px 10px !important}
  #hdr-filters > *{font-size:.9rem !important}
  #anoBtnLabel{font-size:.9rem !important}
  #hdr-actions .btn{font-size:.78rem !important;padding:8px 4px !important}
  #themeBtn{font-size:1rem !important}
  #kpiGrid{grid-template-columns:repeat(2,minmax(0,1fr)) !important;gap:.55rem !important}
  .kpi{padding:.75rem .8rem}
  .kpi-lbl{font-size:.7rem !important}
  .kpi-name{font-size:1rem !important}
  .badge{font-size:.74rem !important;padding:2px 8px !important}
  [style*="font-size:1.3rem"]{font-size:1.55rem !important}
  #dash > div[style*="overflow-x"]{grid-template-columns:repeat(3,minmax(0,1fr)) !important;gap:.35rem !important}
  .tab-btn{font-size:.82rem !important;padding:9px 4px !important;border-radius:10px}
  .tn{font-size:.78rem !important;padding:4px 9px !important}
  .cf-label{font-size:.78rem !important}
  .sec{font-size:1rem !important}
  .info-btn{width:28px;height:28px}
  table{font-size:.86rem}
  th,td{padding:8px 8px}
  th{font-size:.72rem}
  #ptable table{font-size:.84rem}
  #ptable th,#ptable td{padding:9px 7px}
  #ptable th{font-size:.7rem}
  #ptable th:nth-child(1),#ptable td:nth-child(1){min-width:44px;max-width:44px;width:44px}
  #ptable th:nth-child(2),#ptable td:nth-child(2){left:44px;min-width:120px;max-width:132px}
  #ptable #search{font-size:16px !important}
  #heatmap th,#heatmap td{font-size:.72rem !important;padding:6px 3px !important}
  .hcell{font-size:.7rem !important;height:26px;min-width:34px;max-width:52px}
  .row-item{font-size:.92rem;padding:.5rem .55rem}
  .rb{width:28px;height:28px;font-size:.8rem}
  .leg-table{font-size:.8rem}
  .leg-table th{font-size:.7rem}
  .leg-obs{font-size:.74rem}
  .info-tip{font-size:.84rem;width:250px}
  #rp1,#rp2{font-size:.86rem}
  .campo-wrapper{max-width:100%}
  #jZagE .jcard-avatar,#jZagC .jcard-avatar,#jZagD .jcard-avatar{width:44px !important;height:44px !important}
  #jMeiE .jcard-avatar,#jMeiD .jcard-avatar{width:50px !important;height:50px !important}
  #jAtaE .jcard-avatar,#jAtaD .jcard-avatar,#jGol .jcard-avatar{width:54px !important;height:54px !important}
  .jcard-avatar{font-size:.5rem !important}
  .jcard-nome{font-size:.7rem !important;max-width:84px}
  .jcard-pos{font-size:.6rem}
  .jcard-stat{display:none !important}
  .jcard-num{width:18px;height:18px;font-size:.58rem}
  .sel-rank-nome{font-size:.92rem}
  div[style*="position:relative;height:400px"]{height:300px !important}
  div[style*="position:relative;height:500px"]{height:340px !important}
  div[style*="position:relative;height:350px"]{height:280px !important}
  div[style*="position:relative;height:460px"]{height:320px !important}
  div[style*="position:relative;height:330px"]{height:260px !important}
  div[style*="position:relative;height:310px"]{height:260px !important}
  div[style*="position:relative;height:420px"]{height:300px !important}
  #cEvolWrap,#cPtsYearWrap{min-height:320px !important;height:320px !important}
  .jg-card-v{font-size:1.05rem}
  .jg-tab{font-size:.84rem}
  .jg-tab thead th{font-size:.72rem}
}
@media (max-width:420px){
  .tab-btn{font-size:.78rem !important}
  .kpi-name{font-size:.94rem !important}
  .kpi-lbl{font-size:.66rem !important}
  #hdr-title{font-size:.95rem}
  #hdr-sub{font-size:.7rem}
  table{font-size:.82rem}
  #hdr-actions .btn{font-size:.72rem !important}
}

/* ── Análise individual (aba Análise de Desempenho) ── */
.ana-ctrl{display:grid;grid-template-columns:repeat(auto-fit,minmax(200px,1fr));gap:.6rem;margin-bottom:1rem}
.ana-ctrl select{width:100%}
.ana-kpis{display:grid;grid-template-columns:repeat(4,minmax(0,1fr));gap:.75rem;margin-bottom:1rem}
.ana-sub{font-size:.82rem;color:var(--muted);margin-top:2px}
.ana-chart{margin:.4rem 0 1rem}
.ana-scroll{overflow-x:auto;border:1px solid var(--border);border-radius:12px}
.ana-tab{min-width:880px}
.ana-tab th,.ana-tab td{white-space:nowrap}
.ana-tab tr.ana-best td{background:rgba(91,108,255,.10)}
.ana-tab tr.ana-worst td{background:rgba(230,60,65,.10)}
.ana-off td{color:var(--muted)}
.ana-dim{color:#d97706;font-weight:800}
.ana-nota{font-size:.82rem;color:var(--muted);margin:.6rem 0 1rem;line-height:1.55}
.ana-com{background:var(--surf2);border:1px solid var(--border);border-radius:14px;padding:1rem 1.2rem}
.ana-com ul{margin:.6rem 0 0 1.1rem;display:flex;flex-direction:column;gap:.5rem}
.ana-com li{font-size:.95rem;line-height:1.6}
.ana-vazio{padding:1.6rem 1rem;text-align:center;color:var(--muted);border:1px dashed var(--border);border-radius:12px;font-size:.95rem;line-height:1.6}
@media (max-width:768px){
  .ana-kpis{grid-template-columns:repeat(2,minmax(0,1fr))}
  .ana-chart{height:300px !important}
  .ana-com li{font-size:.9rem}
  .ana-ctrl{grid-template-columns:1fr}
  .ana-ctrl select{font-size:16px !important}
}
.ana-tab td.ana-best{background:rgba(91,108,255,.18)}
.ana-tab td.ana-worst{background:rgba(230,60,65,.18)}
.ana-tab tr.ana-tot td{border-top:2px solid var(--border);background:var(--surf2)}
.ana-dim2{font-size:.78rem;color:var(--muted);margin-left:2px}
/* ══════════════════════════════════════════════════════════════
   TEMA PEREBAS FUTURO — cores da logomarca (azul, vermelho, verde, branco e preto)
   Azul #3F4AA8 (escudo) · Vermelho #E63C41 (listras) · Verde #4F9D16 (gramado)
   ══════════════════════════════════════════════════════════════ */
:root{
  --b-blue:#4f63e8;--b-blue-d:#3f4aa8;--b-blue-l:#7385ff;--b-red:#e63c41;--b-red-l:#ff5a5f;--b-green:#5aa81a;--b-green-l:#7ed321;
  --pitch:#050816;--surf:#0b1233;--surf2:#121b4a;--border:#26337a;--text:#eef1ff;--muted:#8d9be0;
  --grass:#4f63e8;--grass-l:#7385ff;
  --card-a:rgba(20,30,84,.86);--card-b:rgba(7,12,38,.94);--edge:rgba(115,133,255,.30);--sombra:0 10px 34px rgba(0,0,14,.5);
  --fonte-titulo:Orbitron,"DejaVu Sans","Segoe UI",system-ui,sans-serif;
  --fonte-tech:Rajdhani,"Barlow Semi Condensed","Arial Narrow",system-ui,sans-serif;
}
html:not(.dark){
  --pitch:#eaeefb;--surf:#ffffff;--surf2:#eef1fb;--border:#c9d1f3;--text:#0b1233;--muted:#2b3a8c;
  --grass:#3f4aa8;--grass-l:#5468e0;
  --card-a:#ffffff;--card-b:#f3f5ff;--edge:rgba(63,74,168,.24);--sombra:0 8px 26px rgba(40,50,120,.13);
}
html{color-scheme:dark}
html:not(.dark){color-scheme:light}
body{font-family:"Inter Variable",Inter,"Segoe UI",system-ui,-apple-system,Roboto,sans-serif;
  background-color:var(--pitch);
  background-image:
    radial-gradient(1100px 560px at 6% -8%,rgba(79,99,232,.30),transparent 62%),
    radial-gradient(900px 480px at 102% 0%,rgba(230,60,65,.17),transparent 58%),
    radial-gradient(1000px 600px at 50% 118%,rgba(79,157,22,.13),transparent 62%),
    linear-gradient(rgba(130,150,255,.05) 1px,transparent 1px),
    linear-gradient(90deg,rgba(130,150,255,.05) 1px,transparent 1px);
  background-size:auto,auto,auto,46px 46px,46px 46px;background-attachment:fixed}
html:not(.dark) body{background-image:
    radial-gradient(1000px 520px at 6% -8%,rgba(79,99,232,.16),transparent 62%),
    radial-gradient(800px 420px at 102% 0%,rgba(230,60,65,.10),transparent 58%),
    linear-gradient(rgba(63,74,168,.06) 1px,transparent 1px),linear-gradient(90deg,rgba(63,74,168,.06) 1px,transparent 1px);
  background-size:auto,auto,46px 46px,46px 46px}
*{scrollbar-width:thin;scrollbar-color:#3b4bb8 transparent}
::-webkit-scrollbar{width:10px;height:10px}
::-webkit-scrollbar-thumb{background:linear-gradient(#4f63e8,#3f4aa8);border-radius:8px;border:2px solid transparent;background-clip:padding-box}
::selection{background:rgba(230,60,65,.55);color:#fff}

/* ── cabeçalho ── */
#dashHeader{position:sticky;background:linear-gradient(180deg,var(--card-a),var(--card-b));border:1px solid var(--edge);border-radius:20px;
  box-shadow:var(--sombra),inset 0 1px 0 rgba(255,255,255,.07);backdrop-filter:blur(14px);-webkit-backdrop-filter:blur(14px)}
#dashHeader::before{content:"";position:absolute;left:26px;right:26px;top:-1px;height:3px;border-radius:0 0 4px 4px;
  background:linear-gradient(90deg,var(--b-blue) 0%,#fff 50%,var(--b-red) 100%);box-shadow:0 0 18px rgba(79,99,232,.85)}
#hdr-logo{border-radius:14px;box-shadow:0 0 0 2px rgba(255,255,255,.92),0 0 26px rgba(79,99,232,.75),0 0 54px rgba(230,60,65,.28)}
#hdr-title{font-family:var(--fonte-titulo);font-weight:900;font-size:1.12rem;letter-spacing:.09em;text-transform:uppercase;line-height:1.15;
  background:linear-gradient(90deg,#fff 0%,#b9c3ff 55%,#ff8b8f 100%);-webkit-background-clip:text;background-clip:text;color:transparent;overflow-wrap:anywhere}
html:not(.dark) #hdr-title{background:linear-gradient(90deg,#0b1233,#3f4aa8 60%,#e63c41);-webkit-background-clip:text;background-clip:text}
#hdr-sub{font-family:var(--fonte-tech);font-weight:600;letter-spacing:.14em;text-transform:uppercase;color:var(--muted);font-size:.9rem}
.leg-btn,.upd-badge,.storage-badge{font-family:var(--fonte-tech);font-weight:700;letter-spacing:.05em;border-color:var(--edge);background:rgba(79,99,232,.12)}
.upd-badge span{color:var(--b-green-l)}

/* ── cartões e indicadores ── */
.card{position:relative;background:linear-gradient(160deg,var(--card-a),var(--card-b));border:1px solid var(--edge);border-radius:20px;
  box-shadow:var(--sombra),inset 0 1px 0 rgba(255,255,255,.06);backdrop-filter:blur(10px);-webkit-backdrop-filter:blur(10px)}
.card::before{content:"";position:absolute;top:-1px;left:24px;width:72px;height:3px;border-radius:0 0 4px 4px;pointer-events:none;
  background:linear-gradient(90deg,var(--b-blue),var(--b-red));box-shadow:0 0 14px rgba(79,99,232,.85)}
.card:hover{border-color:rgba(130,148,255,.7);box-shadow:var(--sombra),0 0 0 1px rgba(115,133,255,.55),0 0 36px rgba(79,99,232,.28);transform:none}
.kpi{position:relative;overflow:hidden;background:linear-gradient(145deg,var(--card-a),var(--card-b));border:1px solid var(--edge);border-radius:18px;
  box-shadow:0 6px 22px rgba(0,0,14,.4),inset 0 1px 0 rgba(255,255,255,.06)}
html:not(.dark) .kpi{box-shadow:0 6px 18px rgba(40,50,120,.10)}
.kpi::before{content:"";position:absolute;left:0;top:16%;bottom:16%;width:4px;border-radius:0 4px 4px 0;background:linear-gradient(var(--b-blue-l),var(--b-red));box-shadow:0 0 12px rgba(115,133,255,.8)}
.kpi::after{content:"";position:absolute;right:-34px;top:-34px;width:110px;height:110px;border-radius:50%;pointer-events:none;background:radial-gradient(circle,rgba(79,99,232,.34),transparent 70%)}
.kpi>*{position:relative;z-index:1}
.kpi:hover{transform:translateY(-3px);border-color:rgba(130,148,255,.75);box-shadow:0 14px 34px rgba(0,0,14,.55),0 0 28px rgba(79,99,232,.35)}
.kpi-lbl{font-family:var(--fonte-tech);font-weight:700;letter-spacing:.16em;font-size:.82rem}
.kpi-name{font-family:var(--fonte-tech);font-weight:700;font-size:1.4rem;letter-spacing:.02em;line-height:1.15}
.badge{font-family:var(--fonte-tech);font-weight:700;letter-spacing:.05em;border:1px solid rgba(255,255,255,.12);font-size:.9rem}
.sec{font-family:var(--fonte-tech);font-weight:700;font-size:1.3rem;letter-spacing:.07em;text-transform:uppercase}
.cf{border-bottom:1px solid var(--edge)}
.cf-label{font-family:var(--fonte-tech);font-weight:700;letter-spacing:.1em;text-transform:uppercase}

/* ── navegação e controles ── */
#dash > div[style*="overflow-x"]{background:linear-gradient(180deg,var(--card-a),var(--card-b)) !important;border:1px solid var(--edge) !important;border-radius:18px !important;box-shadow:var(--sombra)}
.tab-btn{position:relative;font-family:var(--fonte-tech);font-weight:700;letter-spacing:.07em;text-transform:uppercase;font-size:1.02rem;color:var(--muted)}
.tab-btn:hover:not(.active){background:rgba(79,99,232,.18);color:var(--text)}
.tab-btn.active{color:#fff;background:linear-gradient(135deg,#5b6cff 0%,#3f4aa8 100%);box-shadow:0 0 24px rgba(79,99,232,.7),inset 0 1px 0 rgba(255,255,255,.28)}
.tab-btn.active::after{content:"";position:absolute;left:28%;right:28%;bottom:3px;height:2px;border-radius:2px;background:var(--b-red-l);box-shadow:0 0 9px var(--b-red-l)}
input,select{background:rgba(79,99,232,.10);border:1px solid var(--edge);color:var(--text);font-weight:500}
html:not(.dark) input,html:not(.dark) select{background:#fff}
input:focus,select:focus{border-color:var(--b-blue-l);box-shadow:0 0 0 3px rgba(79,99,232,.30)}
select option{background:#0b1233;color:#eef1ff}
html:not(.dark) select option{background:#fff;color:#0b1233}
.btn{font-family:var(--fonte-tech);font-weight:700;letter-spacing:.06em;text-transform:uppercase;font-size:.98rem}
.bp{background:linear-gradient(135deg,#5b6cff,#3f4aa8);color:#fff;box-shadow:0 4px 18px rgba(79,99,232,.45),inset 0 1px 0 rgba(255,255,255,.25)}
.bp:hover{background:linear-gradient(135deg,#7385ff,#4f63e8);box-shadow:0 6px 24px rgba(79,99,232,.65)}
.bg2{background:rgba(79,99,232,.12);border:1px solid var(--edge);color:var(--text)}
.bg2:hover{border-color:var(--b-blue-l);color:#fff;background:rgba(79,99,232,.28)}
#printBtn,.ana-print{background:linear-gradient(135deg,#ff5a5f,#c42a30) !important;color:#fff !important;font-weight:700 !important;border:none !important;box-shadow:0 4px 18px rgba(230,60,65,.5),inset 0 1px 0 rgba(255,255,255,.25)}
#hdr-actions .btn[onclick*="importar"],#hdr-actions .btn[style*="#5aa81a"],#hdr-actions label.btn{box-shadow:0 4px 16px rgba(79,157,22,.4)}
.tn{font-family:var(--fonte-tech);font-weight:700;letter-spacing:.04em;background:rgba(79,99,232,.12);border-color:var(--edge)}
.tn.on{background:linear-gradient(135deg,#5b6cff,#3f4aa8);border-color:transparent;box-shadow:0 0 14px rgba(79,99,232,.6);color:#fff}
.info-btn{border-color:var(--b-blue-l);color:var(--b-blue-l)}

/* ── tabelas, barras e listas ── */
th{font-family:var(--fonte-tech);font-weight:700;letter-spacing:.1em;background:rgba(18,27,74,.96);color:#aab6ff;border-bottom:2px solid var(--edge)}
html:not(.dark) th{background:#e8ecfb;color:#2b3a8c}
td{border-bottom:1px solid rgba(115,133,255,.16)}
tr:hover td{background:rgba(79,99,232,.12)}
.pfill{background:linear-gradient(90deg,var(--b-blue),var(--b-green-l));box-shadow:0 0 10px rgba(126,211,33,.35)}
.row-item:hover{background:rgba(79,99,232,.14)}
.rn{background:rgba(79,99,232,.18);color:#aab6ff}
.r1{box-shadow:0 0 14px rgba(245,158,11,.6)}

/* ── painéis auxiliares ── */
.leg-panel,.info-tip,#valBox,#pwdBox,#printMenu,.jg-sheet{background:linear-gradient(160deg,var(--card-a),var(--card-b));border:1px solid var(--edge);box-shadow:0 18px 50px rgba(0,0,14,.7),0 0 30px rgba(79,99,232,.2);backdrop-filter:blur(14px)}
html:not(.dark) .leg-panel,html:not(.dark) .info-tip,html:not(.dark) #valBox,html:not(.dark) #pwdBox{background:#fff}
.leg-cod{color:var(--b-blue-l)}
.info-tip strong{color:#aab6ff}
html:not(.dark) .info-tip strong{color:#3f4aa8}

/* ── seleção, análise e jogos do ano ── */
.campo-wrapper{box-shadow:0 14px 46px rgba(0,0,14,.7),0 0 0 2px rgba(115,133,255,.55),0 0 40px rgba(79,99,232,.35)}
.sel-rank-item{background:rgba(79,99,232,.10);border-color:var(--edge)}
.sel-rank-item:hover{background:rgba(79,99,232,.22);border-color:var(--b-blue-l)}
.sel-rank-score{color:var(--b-green-l)}
.jg-ano.on,.jg-btn.on{background:linear-gradient(135deg,#5b6cff,#3f4aa8);color:#fff;border-color:transparent;box-shadow:0 0 18px rgba(79,99,232,.55)}
.ana-com{background:linear-gradient(160deg,rgba(79,99,232,.14),rgba(230,60,65,.06));border-color:var(--edge)}
.ana-com li::marker{color:var(--b-red-l)}
.ana-tab tr.ana-tot td{background:rgba(79,99,232,.14)}
.drop-zone:hover,.drop-zone.drag{border-color:var(--b-blue-l);background:rgba(79,99,232,.10)}
#uploadScreen h1,#uploadScreen h2{font-family:var(--fonte-titulo);letter-spacing:.06em}

/* ── celular ── */
@media (max-width:768px){
  #dashHeader{border-radius:16px}
  #hdr-title{font-size:.82rem;letter-spacing:.06em}
  #hdr-sub{font-size:.68rem;letter-spacing:.03em}
  #hdr-actions{grid-template-columns:repeat(3,minmax(0,1fr)) !important}
  #hdr-actions .btn,#hdr-actions .btn *{letter-spacing:0 !important;font-size:.74rem !important;padding:8px 2px !important;min-width:0;overflow:hidden;text-overflow:ellipsis}
  #hdr-filters > *,#anoBtnLabel{letter-spacing:0 !important;text-transform:none !important;font-family:inherit !important;font-size:.84rem !important}
  #printBtn{grid-column:1 / -1;padding:10px 6px !important}
  .tab-btn{letter-spacing:.01em !important;text-transform:none !important;font-size:.84rem !important}
  .kpi-name{font-size:1.2rem !important}
  .kpi-lbl{font-size:.74rem !important;letter-spacing:.12em}
  .sec{font-size:1.12rem !important}
  .card{border-radius:16px}
  .kpi{border-radius:14px}
}
@media (prefers-reduced-motion:reduce){*{transition:none !important;animation:none !important}}
/* tabelas do torneio: cores do app, mesmo com estilos externos */
.jg-cls{display:table!important;table-layout:auto!important;width:100%!important;max-width:none!important;margin:0!important;background:transparent!important}
.jg-cls tbody{display:table-row-group!important}.jg-cls tr{display:table-row!important}
.jg-cls tbody,.jg-cls tr,.jg-cls td{background:transparent!important}
.jg-cls th{position:static!important;background:var(--surf2)!important;color:var(--muted)!important}
.jg-cls td,.jg-cls td b{color:var(--text)!important}
.jg-cls th,.jg-cls td{display:table-cell!important;border-width:0 0 1px!important;border-style:solid!important;border-color:var(--border)!important;padding:8px 2px!important;letter-spacing:0!important;vertical-align:middle!important}
.jg-cls th,.jg-cls td{text-align:center!important}
.jg-cls th:first-child,.jg-cls td:first-child{width:36%!important;padding-left:8px!important;text-align:left!important}
/* evolução por período: mesmo padrão da classificação do torneio */
.jg-scroll:has(>.jg-per){border:0;border-radius:0}
.jg-per{display:table!important;width:100%!important;min-width:100%!important;margin:0!important;background:transparent!important;font-size:.8rem}
.jg-per thead{display:table-header-group!important}.jg-per tbody{display:table-row-group!important;background:transparent!important}.jg-per tr{display:table-row!important;background:transparent!important}
.jg-per th,.jg-per td{display:table-cell!important;border-width:0 0 1px!important;border-style:solid!important;border-color:var(--border)!important;padding:8px 6px!important;text-align:center!important;vertical-align:middle!important;color:var(--text)!important}
.jg-per td{background:transparent!important}
.jg-per thead th{background:var(--surf2)!important;color:var(--muted)!important;letter-spacing:0!important}
.jg-per tbody th{background:var(--surf)!important;text-transform:none!important;letter-spacing:0!important;font-size:inherit!important;font-weight:500;box-shadow:none}
.jg-per tr.jg-grupo th{font-weight:800}
.jg-per .jg-sticky{text-align:left!important}
.jg-per td.jg-mel,.jg-per td.jg-nd{color:var(--muted)!important}
/* tabela completa: fundo azul e linhas brancas, mesmo com estilos externos */
html.dark #ptable table{background:#0f1846!important;border-collapse:collapse!important}
html.dark #ptable tbody,html.dark #ptable thead,html.dark #ptable tr{background:transparent!important}
html.dark #ptable td{background:#0f1846!important}
html.dark #ptable th{background:#1b2766!important;color:#c3ccff!important}
html.dark #ptable th,html.dark #ptable td{border:1px solid rgba(255,255,255,.6)!important}
html.dark #ptable tbody tr:hover td{background:#1a2560!important}
/* computador: ocupa a largura da janela; o celular não muda */
@media screen and (min-width:769px){
  #dash{max-width:none!important;padding-left:1.5rem!important;padding-right:1.5rem!important}
  .jg-sheet{max-width:min(1200px,94vw)!important}
}
/* computador: do notebook pequeno ao 4K */
@media screen and (min-width:769px){
  #hdr-top{flex-wrap:wrap!important}
  .panel,.panel .card{min-width:0}
}
@media screen and (min-width:2200px){html{font-size:137.5%} .jg-sheet{max-width:1600px!important} #dash div:has(>canvas){min-height:540px}}
@media screen and (min-width:3200px){html{font-size:187.5%} .jg-sheet{max-width:2200px!important} #dash div:has(>canvas){min-height:760px}}
/* computador: lançamento, sorteio e cadastro usam o monitor inteiro, com as listas em colunas */
@media screen and (min-width:1000px){
  .jg-sheet:is([data-tela="dia"],[data-tela="chegLista"],[data-tela="chegPick"],[data-tela="sorteio"],[data-tela="pick"],[data-tela="partida"],[data-tela="jog"],[data-tela="niveis"],[data-tela="acessos"],[data-tela="historico"],[data-tela="iaRev"]){max-width:96vw!important;height:94vh!important}
  .jg-sheet:is([data-tela="dia"],[data-tela="chegLista"],[data-tela="chegPick"],[data-tela="pick"],[data-tela="partida"],[data-tela="jog"],[data-tela="niveis"],[data-tela="acessos"],[data-tela="historico"]) .jg-sh-b{display:grid;align-content:start;align-items:start;grid-auto-rows:max-content;column-gap:1.5rem}
  .jg-sheet:is([data-tela="dia"],[data-tela="partida"],[data-tela="acessos"]) .jg-sh-b{grid-template-columns:repeat(2,minmax(0,1fr));align-items:stretch}
  .jg-sheet:is([data-tela="dia"],[data-tela="acessos"]) .jg-sh-b > :not(.jg-bl){grid-column:1/-1}
  .jg-sheet[data-tela="partida"] .jg-sh-b > :not(.jg-blA,.jg-blB){grid-column:1/-1}
  .jg-sheet[data-tela="chegLista"] .jg-sh-b{grid-template-columns:repeat(auto-fill,minmax(440px,1fr))}
  .jg-sheet[data-tela="chegLista"] .jg-sh-b > :not(.jg-chg-l){grid-column:1/-1}
  .jg-sheet:is([data-tela="chegPick"],[data-tela="pick"]) .jg-sh-b{grid-template-columns:repeat(auto-fill,minmax(300px,1fr))}
  .jg-sheet:is([data-tela="chegPick"],[data-tela="pick"]) .jg-sh-b > :not(.jg-li){grid-column:1/-1}
  .jg-sheet:is([data-tela="jog"],[data-tela="niveis"],[data-tela="historico"]) .jg-sh-b{grid-template-columns:repeat(auto-fill,minmax(420px,1fr))}
  .jg-sheet:is([data-tela="jog"],[data-tela="niveis"]) .jg-sh-b > :not(.jg-lj){grid-column:1/-1}
  .jg-sheet[data-tela="historico"] .jg-sh-b > :not(.jg-ac){grid-column:1/-1}
  .jg-sheet[data-tela="sorteio"] .jg-bl:has(> .jg-srt-l){display:grid;grid-auto-rows:max-content;grid-template-columns:repeat(auto-fill,minmax(420px,1fr));column-gap:1.5rem;align-content:start}
  .jg-sheet[data-tela="sorteio"] .jg-bl:has(> .jg-srt-l) > :not(.jg-srt-l){grid-column:1/-1}
  .jg-sheet[data-tela="sorteio"] .jg-srt-times{grid-template-columns:repeat(auto-fit,minmax(300px,1fr))}
  .jg-sh-f{justify-content:center}
  .jg-sh-f .jg-btn{max-width:520px}
}
/* janelas baixas ou estreitas: o cabeçalho rola com a página */
@media screen and (min-width:769px) and (max-height:650px), screen and (min-width:769px) and (max-width:900px){#dashHeader{position:static!important}}
/* celular: sem isto a legenda abre presa ao cabeçalho e perde as primeiras linhas */
@media screen and (max-width:768px){#dashHeader{backdrop-filter:none!important;-webkit-backdrop-filter:none!important}}
/* legenda dos scouts no azul das tabelas */
.leg-wrap .leg-table{display:table!important;width:100%!important;background:transparent!important;border:none!important;border-collapse:collapse!important}
.leg-wrap .leg-table tr,.leg-wrap .leg-table td{background:var(--surf)!important;border:none!important}
.leg-wrap .leg-table td{border-bottom:1px solid var(--border)!important}
.leg-wrap .leg-table th{background:var(--surf2)!important;border:none!important;border-bottom:1px solid var(--border)!important}
html.dark .leg-wrap .leg-table td,html.dark .leg-wrap .leg-table th{border-bottom:1px solid rgba(255,255,255,.55)!important}
html.dark .leg-wrap .leg-table td:not(.leg-cod):not(.leg-pts-pos):not(.leg-pts-neg):not(.leg-obs){color:#eef1ff!important}
/* estrelas e sorteio de times */
.jg-srt-g{margin:.5rem 0}.jg-srt-g .jg-lb{display:block;margin:0 0 .25rem}
.jg-stars{display:inline-flex;flex-shrink:0}
.jg-stars .jg-st{background:none!important;border:0!important;box-shadow:none!important;padding:0 2px!important;min-width:29px;min-height:34px;font-size:1.3rem;line-height:1;color:rgba(140,152,215,.4)!important;cursor:pointer}
.jg-stars .jg-st.on{color:#f5b301!important}
.jg-nv{font-size:.68rem;font-weight:800;color:#f5b301;margin-right:.3rem}
.jg-niv{display:flex;align-items:center;justify-content:space-between;flex-wrap:wrap;gap:.4rem;padding:.45rem .2rem;border-bottom:1px solid var(--border)}
.jg-niv-n{flex:1 1 130px;min-width:0;display:flex;flex-direction:column;align-items:flex-start}
.jg-niv-n b{font-size:.88rem}
jg-nota{display:inline-flex;gap:1px;line-height:1;white-space:nowrap;vertical-align:-2px;font-size:1rem}
jg-e{color:rgba(140,152,215,.4)}jg-e.c{color:#f5b301}
jg-e.m{background:linear-gradient(90deg,#f5b301 50%,rgba(140,152,215,.4) 50%);-webkit-background-clip:text;background-clip:text;color:transparent}
.jg-voto{display:flex;flex-direction:column;align-items:center}.jg-voto small{font-size:.62rem;font-weight:700;color:var(--muted)}
.jg-srt-j jg-nota{font-size:.82rem}
.jg-aj{margin-top:.25rem;max-width:100%;background:var(--surf2);color:var(--text);border:1px solid var(--border);border-radius:8px;padding:5px 8px;font-size:.76rem;font-weight:700}.jg-aj.on{border-color:#f5b301;color:#f5b301}
.jg-srt-btn{margin:.1rem 0 .4rem}
.jg-chk{display:flex;align-items:center;gap:.5rem;min-height:40px;font-size:.85rem;font-weight:700}.jg-chk input{width:20px;height:20px;flex-shrink:0}
.jg-idade{display:flex;align-items:center;gap:.35rem;margin:.25rem 0;font-size:.72rem;font-weight:800;color:var(--muted)}
.jg-idade select{min-height:34px;font-size:16px;padding:0 6px;border-radius:8px;border:1px solid var(--border);background:var(--surf2);color:var(--text)}
.jg-srt-cfg{display:grid;grid-template-columns:1fr 1fr;gap:.5rem}
.jg-srt-l{display:flex;align-items:center;gap:.5rem;padding:.4rem 0;border-bottom:1px solid var(--border)}
.jg-srt-l.fora{opacity:.6}
.jg-chg-h-d summary{font-size:.74rem;font-weight:800;cursor:pointer;min-height:32px;display:flex;align-items:center}
.jg-chg-l{display:flex;align-items:center;gap:.35rem;padding:.35rem 0;border-bottom:1px solid var(--border)}
.jg-chg-l.vaga{opacity:.45;padding:.22rem 0}
.jg-chg-n{flex:1;min-width:0;display:flex;flex-direction:column;align-items:flex-start;gap:.1rem;font-size:.86rem;word-break:break-word}
.jg-chg-s{font-size:.68rem;color:var(--muted)}.jg-chg-s.ok{color:#5aa81a;font-weight:800}.jg-chg-s.pend{color:#e63c41;font-weight:800}.jg-chg-s.conv{color:#d97706;font-weight:800}.jg-chg-s.vez{color:var(--text);font-weight:700}
input.jg-chg-h{width:auto;min-width:82px;flex:0 0 auto;min-height:36px;padding:0 4px;margin:0;font-size:16px;text-align:center;color-scheme:dark}
input.jg-chg-h::-webkit-calendar-picker-indicator{display:none}
.jg-vivo span{display:block;font-weight:800;margin-top:.15rem}.jg-chg-hm{display:flex;align-items:center;flex-wrap:wrap;gap:.5rem;margin:.1rem 0 .2rem}.jg-chg-hm label{font-size:.8rem;font-weight:800}
html:not(.dark) input.jg-chg-h{color-scheme:light}
.jg-chg-l .jg-ic{min-width:32px;padding:0}.jg-ic.on{border-color:#5aa81a;background:#5aa81a33}
button.jg-chg-p{width:100%;background:none;border:0;border-bottom:1px solid var(--border);color:var(--text);text-align:left;font-family:inherit}
.jg-ord{display:inline-flex;align-items:center;justify-content:center;width:24px;height:24px;flex-shrink:0;border-radius:50%;background:var(--surf2);border:1px solid var(--border);font-size:.68rem;font-weight:800}
.jg-ord:empty{visibility:hidden}
.jg-li span.jg-ord,.jg-li b.jg-ord{flex:0 0 24px}
.jg-ic{min-width:36px;min-height:36px;flex-shrink:0;border-radius:8px;border:1px solid var(--border);background:var(--surf2);color:var(--text);cursor:pointer}
.jg-ic:disabled{opacity:.35;cursor:default}
.jg-srt-times{display:grid;grid-template-columns:repeat(auto-fit,minmax(145px,1fr));gap:.5rem}
.jg-srt-time{min-width:0;border:1px solid var(--border);border-radius:12px;padding:.5rem;background:var(--surf)}
.jg-srt-j{display:flex;align-items:center;gap:.35rem;width:100%;min-height:44px;margin-top:4px;padding:3px 6px;border-radius:8px;border:1px solid var(--border);background:var(--surf2);color:var(--text);text-align:left;cursor:pointer}
.jg-srt-j.sel{border-color:#f5b301;box-shadow:inset 0 0 0 2px #f5b301}
.jg-srt-j em{flex:0 0 26px;font-style:normal;font-size:.6rem;font-weight:800;color:var(--muted)}
.jg-srt-j span{flex:1;min-width:0;display:flex;flex-direction:column}
.jg-srt-j b{font-size:.8rem;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
.jg-srt-j i{font-style:normal;font-size:.64rem;font-weight:800;color:#d99a00}
.jg-srt-mv{width:100%;margin-top:6px}
.jg-srt-j small{font-size:.64rem;font-weight:700;color:var(--muted)}
</style>
</head>
<body>
<div id="uploadScreen" style="min-height: 100vh; display: none; align-items: center; justify-content: center; padding: 2rem;">
  <div style="max-width:500px;width:100%;text-align:center">
    <img src="data:image/png;base64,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" alt="Perebas" style="height:72px;width:72px;object-fit:contain;border-radius:12px;margin:0 auto 1.2rem">
    <h1 style="font-size:1.5rem;font-weight:900;letter-spacing:-.02em;margin-bottom:.3rem">PEREBAS SOCIETY LAGUNA</h1>
    <p style="font-size:.85rem;color:var(--muted);margin-bottom:2rem">Dashboard de Scouts — 2024 · 2025 · 2026 · 2027</p>
    <button class="btn bp" style="padding:.7rem 1.6rem;font-size:.9rem;border-radius:10px;margin-bottom:1rem" onclick="loadEmbedded()">⚽ Carregar Dados Embutidos</button>
    <p style="font-size:.72rem;color:var(--muted);margin-bottom:1.2rem">ou importe sua base abaixo</p>
    <div class="drop-zone" id="dropZone" ondragover="event.preventDefault();this.classList.add('drag')" ondragleave="this.classList.remove('drag')" ondrop="handleDrop(event)">
      <div style="font-size:2rem;margin-bottom:.5rem">📂</div>
      <p style="font-weight:700;margin-bottom:.3rem">Arraste um arquivo aqui</p>
      <p style="font-size:.75rem;color:var(--muted);margin-bottom:.8rem">ou clique para selecionar</p>
      <label class="btn bp" style="cursor:pointer">Selecionar arquivo<input type="file" id="fi" accept=".xlsx,.xls,.csv" style="display:none" onchange="loadFile(this.files[0])"></label>
      <p style="font-size:.7rem;color:var(--muted);margin-top:.6rem">Aceita .xlsx · .xls · .csv</p>
    </div>
    <button class="btn bg2" style="margin-top:1rem;font-size:.72rem" onclick="downloadModelo()">📄 Baixar Modelo CSV</button>
  </div>
</div>

<!-- ══ PASSWORD MODAL ══ -->

<!-- ── MODAL: Importar Link da Base Online ── -->
<div id="linkImportModal" style="position:fixed;inset:0;background:#0009;z-index:10000;display:none;align-items:center;justify-content:center;padding:1rem">
  <div style="background:var(--surf);border:1px solid var(--border);border-radius:16px;width:100%;max-width:500px;max-height:90vh;overflow-y:auto;padding:1.6rem 1.4rem;display:flex;flex-direction:column;gap:.85rem;box-shadow:0 12px 40px #0008">

    <!-- Cabeçalho -->
    <div style="text-align:center">
      <div style="font-size:2rem;margin-bottom:.3rem">🔗</div>
      <p style="font-weight:800;font-size:1rem;margin:0">Vincular Planilha ao Dashboard</p>
      <p style="font-size:.74rem;color:var(--muted);margin:.25rem 0 0">Sincronização automática: altere a planilha e o dashboard atualiza sozinho</p>
    </div>

    <!-- Badge de vínculo ativo -->
    <div id="liSyncStatus" style="display:none;border-radius:10px;padding:.6rem .9rem;font-size:.74rem;line-height:1.7;border:1px solid #0ea5e940;background:rgba(14,165,233,.08);color:#0ea5e9"></div>

    <!-- ABAS: método de conexão -->
    <div style="display:flex;gap:0;border:1px solid var(--border);border-radius:10px;overflow:hidden;font-size:.75rem">
      <button id="tabDireto" onclick="setLinkTab('direto')" style="flex:1;padding:7px 4px;border:none;cursor:pointer;font-weight:700;background:#5aa81a;color:#fff;transition:.2s">
        📋 Link do Sheets
      </button>
      <button id="tabScript" onclick="setLinkTab('script')" style="flex:1;padding:7px 4px;border:none;cursor:pointer;font-weight:600;background:var(--surf2);color:var(--muted);transition:.2s">
        ⚙️ Apps Script <span style="font-size:.6rem;background:#f59e0b22;color:#f59e0b;padding:1px 4px;border-radius:4px;margin-left:2px">Recomendado</span>
      </button>
    </div>

    <!-- PAINEL: Link direto do Sheets -->
    <div id="panelDireto">
      <div style="background:var(--surf2);border:1px solid var(--border);border-radius:10px;padding:.75rem .9rem;font-size:.73rem;color:var(--muted);line-height:1.65">
        <strong style="color:var(--text);font-size:.76rem">📋 Como obter o link CSV:</strong><br>
        1. Abra a planilha no Google Sheets<br>
        2. Clique em <strong>Arquivo → Compartilhar → Publicar na web</strong><br>
        3. Selecione a aba e o formato <strong>CSV (.csv)</strong><br>
        4. Clique em <strong>"Publicar"</strong> e copie o link<br>
        <span style="color:#f59e0b">⚠️ O link deve terminar com <code style="background:#1115;padding:1px 4px;border-radius:3px">?output=csv</code></span>
      </div>
      <div style="display:flex;flex-direction:column;gap:.35rem;margin-top:.5rem">
        <label style="font-size:.76rem;font-weight:600;color:var(--text)">Link CSV da planilha:</label>
        <input id="linkImportInput" type="url" placeholder="https://docs.google.com/spreadsheets/d/e/.../pub?output=csv" style="width:100%;padding:9px 12px;border-radius:8px;border:1.5px solid var(--border);background:var(--surf2);color:var(--text);font-size:.78rem;outline:none;box-sizing:border-box" onkeydown="if(event.key==='Enter')confirmLinkImport();else if(event.key==='Escape')closeLinkImport()">
      </div>
    </div>

    <!-- PAINEL: Apps Script -->
    <div id="panelScript" style="display:none">
      <div style="background:rgba(245,158,11,.08);border:1px solid rgba(245,158,11,.3);border-radius:10px;padding:.75rem .9rem;font-size:.73rem;line-height:1.65;color:var(--muted)">
        <strong style="color:#f59e0b;font-size:.76rem">⚙️ Por que usar o Apps Script?</strong><br>
        Funciona em <strong>qualquer ambiente</strong> (browser, preview, iframe) sem erros de CORS.<br>
        É criado dentro da sua conta Google — seus dados não passam por serviços externos.<br><br>
        <strong style="color:var(--text)">Passos (feito uma vez só):</strong><br>
        1. Acesse <a href="https://script.google.com" target="_blank" style="color:#0ea5e9">script.google.com</a> → <strong>Novo projeto</strong><br>
        2. Apague o código existente e cole o código abaixo:<br>
        <div style="background:#0004;border-radius:6px;padding:.5rem .6rem;margin:.4rem 0;font-family:monospace;font-size:.68rem;color:#86efac;white-space:pre-wrap;user-select:all" onclick="this.parentNode.querySelector('span.copied-msg').style.opacity=1;setTimeout(()=&gt;this.parentNode.querySelector('span.copied-msg').style.opacity=0,1500);navigator.clipboard.writeText(this.textContent)">function doGet(e){
  var cb=e.parameter.callback||'cb';
  var id='COLE_O_ID_DA_PLANILHA_AQUI';
  var ss=SpreadsheetApp.openById(id);
  var sh=ss.getSheets()[0];
  var data=sh.getDataRange().getValues();
  var headers=data[0].map(function(h){return String(h).trim();});
  var rows=data.slice(1).map(function(r){
    var obj={};
    headers.forEach(function(h,i){obj[h]=r[i];});
    return obj;
  });
  var out=ContentService.createTextOutput(cb+'('+JSON.stringify(rows)+')');
  out.setMimeType(ContentService.MimeType.JAVASCRIPT);
  return out;
}</div>
        <span class="copied-msg" style="font-size:.68rem;color:#5aa81a;opacity:0;transition:.3s">✅ Copiado!</span>
        3. Substitua <code>COLE_O_ID_DA_PLANILHA_AQUI</code> pelo ID da sua planilha<br>
        <span style="color:var(--muted);font-size:.7rem">(O ID fica entre /d/ e /edit na URL da planilha)</span><br>
        4. Clique em <strong>Implantar → Nova implantação → App da Web</strong><br>
        5. Em "Quem tem acesso", selecione <strong>Qualquer pessoa</strong> → <strong>Implantar</strong><br>
        6. Copie a <strong>URL do app</strong> e cole abaixo:
      </div>
      <div style="display:flex;flex-direction:column;gap:.35rem;margin-top:.5rem">
        <label style="font-size:.76rem;font-weight:600;color:var(--text)">URL do Apps Script:</label>
        <input id="scriptImportInput" type="url" placeholder="https://script.google.com/macros/s/.../exec" style="width:100%;padding:9px 12px;border-radius:8px;border:1.5px solid var(--border);background:var(--surf2);color:var(--text);font-size:.78rem;outline:none;box-sizing:border-box" onkeydown="if(event.key==='Enter')confirmLinkImport();else if(event.key==='Escape')closeLinkImport()">
      </div>
    </div>

    <!-- Intervalo de atualização automática -->
    <div style="background:var(--surf2);border:1px solid var(--border);border-radius:10px;padding:.65rem .9rem;display:flex;align-items:center;gap:.75rem;flex-wrap:wrap">
      <span style="font-size:.74rem;font-weight:700;color:var(--text);white-space:nowrap">🔄 Sincronizar a cada:</span>
      <select id="syncIntervalSelect" style="font-size:.74rem;padding:4px 8px;border-radius:6px;border:1px solid var(--border);background:var(--surf);color:var(--text);flex:1;min-width:130px">
        <option value="0">Somente agora (manual)</option>
        <option value="5">5 minutos</option>
        <option value="10" selected="">10 minutos</option>
        <option value="15">15 minutos</option>
        <option value="30">30 minutos</option>
        <option value="60">1 hora</option>
      </select>
    </div>

    <!-- Status/Erro -->
    <div id="linkImportStatus" style="font-size:.75rem;min-height:20px;border-radius:7px;padding:0 .4rem;line-height:1.6"></div>

    <!-- Progresso -->
    <div id="linkImportProgress" style="display:none;height:5px;background:var(--surf2);border-radius:3px;overflow:hidden">
      <div id="linkImportBar" style="height:100%;width:0%;background:#0ea5e9;transition:width .4s;border-radius:3px"></div>
    </div>

    <!-- Botões -->
    <div style="display:flex;gap:.5rem;flex-wrap:wrap">
      <button class="btn bg2" style="flex:1;min-width:100px" onclick="closeLinkImport()">Fechar</button>
      <button id="liDesvinculaBtn" class="btn" style="flex:1;min-width:100px;display:none;background:#e63c4115;color:#e63c41;border:1px solid #e63c4130" onclick="desvincularLink()">🗑️ Desvincular</button>
      <button id="linkImportBtn" class="btn" style="flex:2;min-width:140px;background:#5aa81a;color:#fff;font-weight:700" onclick="confirmLinkImport()">🔗 Vincular e Importar</button>
    </div>
  </div>
</div>


<!-- ── MODAL: Menu Imprimir Relatório ── -->
<div id="printOverlay" onclick="closePrintMenu()"></div>
<div id="printMenu">
  <div style="padding:.4rem .9rem .3rem;font-size:.7rem;font-weight:800;color:var(--muted);text-transform:uppercase;letter-spacing:.05em">Escolha o formato</div>
  <button onclick="gerarPDF('comentado')">
    <span style="font-size:1.1rem">📝</span>
    <div>
      <div style="font-weight:700">Relatório Comentado</div>
      <div style="font-size:.7rem;color:var(--muted);font-weight:400">Gráficos + análise do Top 5</div>
    </div>
  </button>
  <button onclick="gerarPDF('graficos')">
    <span style="font-size:1.1rem">📊</span>
    <div>
      <div style="font-weight:700">Somente Gráficos</div>
      <div style="font-size:.7rem;color:var(--muted);font-weight:400">Todos os gráficos sem texto</div>
    </div>
  </button>
</div>

<div id="pwdModal" style="position: fixed; inset: 0px; background: rgba(0, 0, 0, 0.6); z-index: 10000; display: none; align-items: center; justify-content: center; padding: 1rem;">
  <div id="pwdBox" style="background:var(--surf);border:1px solid var(--border);border-radius:16px;width:100%;max-width:320px;padding:1.6rem 1.4rem;display:flex;flex-direction:column;gap:.9rem;box-shadow:0 12px 40px #0008">
    <div style="text-align:center">
      <div style="font-size:2rem;margin-bottom:.4rem">🔒</div>
      <p style="font-weight:800;font-size:1rem">Área Protegida</p>
      <p style="font-size:.76rem;color:var(--muted);margin-top:.25rem">Digite a senha para importar uma base de dados</p>
    </div>
    <input id="pwdInput" type="password" placeholder="••••••••" maxlength="30" style="width: 100%; padding: 9px 12px; border-radius: 8px; border-top-style: ; border-top-width: ; border-right-style: ; border-right-width: ; border-bottom-style: ; border-bottom-width: ; border-left-style: ; border-left-width: ; border-image-source: ; border-image-slice: ; border-image-width: ; border-image-outset: ; border-image-repeat: ; background: var(--surf2); color: var(--text); font-size: 0.95rem; outline: none; text-align: center; letter-spacing: 0.15em; box-sizing: border-box; border-color: rgb(239, 68, 68); animation: 0.3s ease 0s 1 normal none running pwdShake;" onkeydown="if(event.key==='Enter')checkPwd();else if(event.key==='Escape')closePwd()">
    <div id="pwdErr" style="font-size:.74rem;color:#e63c41;text-align:center;min-height:18px">❌ Senha incorreta. Tente novamente.</div>
    <div style="display:flex;gap:.5rem">
      <button class="btn bg2" style="flex:1" onclick="closePwd()">Cancelar</button>
      <button class="btn" style="flex:1;background:#5aa81a;color:#fff;font-weight:700" onclick="checkPwd()">✅ Confirmar</button>
    </div>
  </div>
</div>
<div id="valModal" class="">
  <div id="valBox">
    <div id="valHead">
      <span id="valIcon" style="font-size:1.8rem;flex-shrink:0">⚠️</span>
      <div style="flex:1"><p id="valTitle" style="font-weight:800;font-size:1rem">Avisos na base</p><p id="valSub" style="font-size:.75rem;color:var(--muted);margin-top:2px">100 aviso(s) · 101 registros válidos — 28112026 parebas_base_importacao rev01.xlsx</p></div>
      <button onclick="closeVal()" class="btn bg2" style="padding:4px 10px;font-size:.8rem">✕</button>
    </div>
    <div id="valBody"><div class="val-section">
      <div class="val-sec-head val-sec-ok">✅ Registros válidos</div>
      <div class="val-row" style="flex-direction:column;gap:.3rem">
        <span><b>101</b> linhas processadas com sucesso</span>
        <span style="color:var(--muted);font-size:.74rem">📅 Anos: 2024, 2025, 2026 &nbsp;|&nbsp; 👤 56 jogador(es) distintos</span>
      </div>
    </div><div class="val-section">
      <div class="val-sec-head val-sec-warn">⚠️ Avisos (100) — registros mantidos, mas confira</div><div class="val-row"><span class="val-chip val-badge-w">aprov</span><span style="flex:1">"Álvaro" — Aproveitamento declarado (59.85%) difere do calculado (40.4%)</span><span class="val-line">linha 2</span></div><div class="val-row"><span class="val-chip val-badge-w">aprov</span><span style="flex:1">"Bruno Marcel" — Aproveitamento declarado (60.63%) difere do calculado (40.9%)</span><span class="val-line">linha 3</span></div><div class="val-row"><span class="val-chip val-badge-w">aprov</span><span style="flex:1">"Carluxo" — Aproveitamento declarado (50.76%) difere do calculado (24.2%)</span><span class="val-line">linha 4</span></div><div class="val-row"><span class="val-chip val-badge-w">aprov</span><span style="flex:1">"Chico Gol" — Aproveitamento declarado (60.23%) difere do calculado (40.9%)</span><span class="val-line">linha 5</span></div><div class="val-row"><span class="val-chip val-badge-w">aprov</span><span style="flex:1">"Dênio" — Aproveitamento declarado (56.73%) difere do calculado (34.6%)</span><span class="val-line">linha 6</span></div><div class="val-row"><span class="val-chip val-badge-w">aprov</span><span style="flex:1">"Diogo Leão" — Aproveitamento declarado (64.13%) difere do calculado (47.8%)</span><span class="val-line">linha 7</span></div><div class="val-row"><span class="val-chip val-badge-w">aprov</span><span style="flex:1">"Eduardo" — Aproveitamento declarado (57.89%) difere do calculado (37.9%)</span><span class="val-line">linha 8</span></div><div class="val-row"><span class="val-chip val-badge-w">aprov</span><span style="flex:1">"Elvis" — Aproveitamento declarado (63.65%) difere do calculado (45.4%)</span><span class="val-line">linha 9</span></div><div class="val-row"><span class="val-chip val-badge-w">aprov</span><span style="flex:1">"Emanuel" — Aproveitamento declarado (66.42%) difere do calculado (46.3%)</span><span class="val-line">linha 10</span></div><div class="val-row"><span class="val-chip val-badge-w">aprov</span><span style="flex:1">"Flávio Augusto" — Aproveitamento declarado (55.92%) difere do calculado (36.8%)</span><span class="val-line">linha 11</span></div><div class="val-row"><span class="val-chip val-badge-w">aprov</span><span style="flex:1">"Floriano" — Aproveitamento declarado (65.62%) difere do calculado (43.8%)</span><span class="val-line">linha 12</span></div><div class="val-row"><span class="val-chip val-badge-w">aprov</span><span style="flex:1">"Gabriel Neves" — Aproveitamento declarado (61.11%) difere do calculado (44.4%)</span><span class="val-line">linha 13</span></div><div class="val-row"><span class="val-chip val-badge-w">aprov</span><span style="flex:1">"Geromel" — Aproveitamento declarado (61.67%) difere do calculado (41.5%)</span><span class="val-line">linha 14</span></div><div class="val-row"><span class="val-chip val-badge-w">aprov</span><span style="flex:1">"Goleiro - Alan" — Aproveitamento declarado (62.08%) difere do calculado (40.0%)</span><span class="val-line">linha 15</span></div><div class="val-row"><span class="val-chip val-badge-w">aprov</span><span style="flex:1">"Goleiro - Berg" — Aproveitamento declarado (100%) difere do calculado (75.0%)</span><span class="val-line">linha 16</span></div><div class="val-row"><span class="val-chip val-badge-w">aprov</span><span style="flex:1">"Goleiro - Bruno" — Aproveitamento declarado (60.71%) difere do calculado (42.9%)</span><span class="val-line">linha 17</span></div><div class="val-row"><span class="val-chip val-badge-w">aprov</span><span style="flex:1">"Goleiro - Douglas Irmão Ricardo" — Aproveitamento declarado (62.5%) difere do calculado (50.0%)</span><span class="val-line">linha 18</span></div><div class="val-row"><span class="val-chip val-badge-w">aprov</span><span style="flex:1">"Goleiro - Muralha" — Aproveitamento declarado (58.08%) difere do calculado (35.4%)</span><span class="val-line">linha 19</span></div><div class="val-row"><span class="val-chip val-badge-w">aprov</span><span style="flex:1">"Goleiro - Nubank" — Aproveitamento declarado (58.7%) difere do calculado (34.8%)</span><span class="val-line">linha 20</span></div><div class="val-row"><span class="val-chip val-badge-w">aprov</span><span style="flex:1">"Goleiro - Wesley" — Aproveitamento declarado (60.59%) difere do calculado (41.5%)</span><span class="val-line">linha 21</span></div><div class="val-row"><span class="val-chip val-badge-w">aprov</span><span style="flex:1">"Goleiro - Zé Cabeleira" — Aproveitamento declarado (57.5%) difere do calculado (40.0%)</span><span class="val-line">linha 22</span></div><div class="val-row"><span class="val-chip val-badge-w">aprov</span><span style="flex:1">"Guedes" — Aproveitamento declarado (56.85%) difere do calculado (37.0%)</span><span class="val-line">linha 23</span></div><div class="val-row"><span class="val-chip val-badge-w">aprov</span><span style="flex:1">"Jubrant" — Aproveitamento declarado (60.92%) difere do calculado (42.3%)</span><span class="val-line">linha 24</span></div><div class="val-row"><span class="val-chip val-badge-w">aprov</span><span style="flex:1">"Juliano" — Aproveitamento declarado (57.73%) difere do calculado (36.4%)</span><span class="val-line">linha 25</span></div><div class="val-row"><span class="val-chip val-badge-w">aprov</span><span style="flex:1">"Leandro Miranda" — Aproveitamento declarado (60.58%) difere do calculado (42.3%)</span><span class="val-line">linha 26</span></div><div class="val-row"><span class="val-chip val-badge-w">aprov</span><span style="flex:1">"Leandro Sampaio" — Aproveitamento declarado (56.67%) difere do calculado (46.7%)</span><span class="val-line">linha 27</span></div><div class="val-row"><span class="val-chip val-badge-w">aprov</span><span style="flex:1">"Leilton" — Aproveitamento declarado (59.72%) difere do calculado (44.4%)</span><span class="val-line">linha 28</span></div><div class="val-row"><span class="val-chip val-badge-w">aprov</span><span style="flex:1">"Marcos Correia" — Aproveitamento declarado (61.4%) difere do calculado (38.6%)</span><span class="val-line">linha 29</span></div><div class="val-row"><span class="val-chip val-badge-w">aprov</span><span style="flex:1">"Marcos SR" — Aproveitamento declarado (51.19%) difere do calculado (30.2%)</span><span class="val-line">linha 30</span></div><div class="val-row"><span class="val-chip val-badge-w">aprov</span><span style="flex:1">"Mauricinho" — Aproveitamento declarado (53.39%) difere do calculado (28.8%)</span><span class="val-line">linha 31</span></div><div class="val-row"><span class="val-chip val-badge-w">aprov</span><span style="flex:1">"MM" — Aproveitamento declarado (52.83%) difere do calculado (30.2%)</span><span class="val-line">linha 32</span></div><div class="val-row"><span class="val-chip val-badge-w">aprov</span><span style="flex:1">"Nestor" — Aproveitamento declarado (59.34%) difere do calculado (37.4%)</span><span class="val-line">linha 33</span></div><div class="val-row"><span class="val-chip val-badge-w">aprov</span><span style="flex:1">"Régis" — Aproveitamento declarado (61.11%) difere do calculado (48.1%)</span><span class="val-line">linha 34</span></div><div class="val-row"><span class="val-chip val-badge-w">aprov</span><span style="flex:1">"Ronaldo" — Aproveitamento declarado (58.45%) difere do calculado (41.9%)</span><span class="val-line">linha 35</span></div><div class="val-row"><span class="val-chip val-badge-w">aprov</span><span style="flex:1">"Sérgio Ludmer" — Aproveitamento declarado (55.77%) difere do calculado (26.9%)</span><span class="val-line">linha 36</span></div><div class="val-row"><span class="val-chip val-badge-w">aprov</span><span style="flex:1">"Sodré" — Aproveitamento declarado (57.03%) difere do calculado (35.9%)</span><span class="val-line">linha 37</span></div><div class="val-row"><span class="val-chip val-badge-w">aprov</span><span style="flex:1">"Theo" — Aproveitamento declarado (61.36%) difere do calculado (42.1%)</span><span class="val-line">linha 38</span></div><div class="val-row"><span class="val-chip val-badge-w">aprov</span><span style="flex:1">"Ugo" — Aproveitamento declarado (62.5%) difere do calculado (40.6%)</span><span class="val-line">linha 39</span></div><div class="val-row"><span class="val-chip val-badge-w">aprov</span><span style="flex:1">"Victor Uchôa" — Aproveitamento declarado (54.94%) difere do calculado (34.6%)</span><span class="val-line">linha 40</span></div><div class="val-row"><span class="val-chip val-badge-w">aprov</span><span style="flex:1">"Vinicius" — Aproveitamento declarado (48.33%) difere do calculado (26.7%)</span><span class="val-line">linha 41</span></div><div class="val-row"><span class="val-chip val-badge-w">aprov</span><span style="flex:1">"Alberlan" — Aproveitamento declarado (57.47%) difere do calculado (33.8%)</span><span class="val-line">linha 42</span></div><div class="val-row"><span class="val-chip val-badge-w">aprov</span><span style="flex:1">"Aldo" — Aproveitamento declarado (58.47%) difere do calculado (39.0%)</span><span class="val-line">linha 43</span></div><div class="val-row"><span class="val-chip val-badge-w">aprov</span><span style="flex:1">"Álvaro" — Aproveitamento declarado (51.62%) difere do calculado (27.3%)</span><span class="val-line">linha 44</span></div><div class="val-row"><span class="val-chip val-badge-w">aprov</span><span style="flex:1">"Bruno Marcel" — Aproveitamento declarado (55.66%) difere do calculado (32.1%)</span><span class="val-line">linha 45</span></div><div class="val-row"><span class="val-chip val-badge-w">aprov</span><span style="flex:1">"Carluxo" — Aproveitamento declarado (59.09%) difere do calculado (36.4%)</span><span class="val-line">linha 46</span></div><div class="val-row"><span class="val-chip val-badge-w">aprov</span><span style="flex:1">"Chico Gol" — Aproveitamento declarado (52.63%) difere do calculado (29.5%)</span><span class="val-line">linha 47</span></div><div class="val-row"><span class="val-chip val-badge-w">aprov</span><span style="flex:1">"David Pereira" — Aproveitamento declarado (65%) difere do calculado (48.0%)</span><span class="val-line">linha 48</span></div><div class="val-row"><span class="val-chip val-badge-w">aprov</span><span style="flex:1">"Dênio" — Aproveitamento declarado (59.62%) difere do calculado (23.1%)</span><span class="val-line">linha 49</span></div><div class="val-row"><span class="val-chip val-badge-w">aprov</span><span style="flex:1">"Diogo Leão" — Aproveitamento declarado (55.61%) difere do calculado (30.6%)</span><span class="val-line">linha 50</span></div><div class="val-row"><span class="val-chip val-badge-w">aprov</span><span style="flex:1">"Eduardo" — Aproveitamento declarado (58.56%) difere do calculado (36.0%)</span><span class="val-line">linha 51</span></div><div class="val-row"><span class="val-chip val-badge-w">aprov</span><span style="flex:1">"Elvis" — Aproveitamento declarado (66.67%) difere do calculado (47.2%)</span><span class="val-line">linha 52</span></div><div class="val-row"><span class="val-chip val-badge-w">aprov</span><span style="flex:1">"Emanuel" — Aproveitamento declarado (61.84%) difere do calculado (39.5%)</span><span class="val-line">linha 53</span></div><div class="val-row"><span class="val-chip val-badge-w">aprov</span><span style="flex:1">"Flávio Augusto" — Aproveitamento declarado (57.5%) difere do calculado (30.0%)</span><span class="val-line">linha 54</span></div><div class="val-row"><span class="val-chip val-badge-w">aprov</span><span style="flex:1">"Geromel" — Aproveitamento declarado (64.36%) difere do calculado (41.6%)</span><span class="val-line">linha 55</span></div><div class="val-row"><span class="val-chip val-badge-w">aprov</span><span style="flex:1">"Guedes" — Aproveitamento declarado (55.12%) difere do calculado (31.3%)</span><span class="val-line">linha 56</span></div><div class="val-row"><span class="val-chip val-badge-w">aprov</span><span style="flex:1">"Gutemberg" — Aproveitamento declarado (65.79%) difere do calculado (47.4%)</span><span class="val-line">linha 57</span></div><div class="val-row"><span class="val-chip val-badge-w">aprov</span><span style="flex:1">"Jorge" — Aproveitamento declarado (55.68%) difere do calculado (31.8%)</span><span class="val-line">linha 58</span></div><div class="val-row"><span class="val-chip val-badge-w">aprov</span><span style="flex:1">"Jubrant" — Aproveitamento declarado (62.8%) difere do calculado (43.3%)</span><span class="val-line">linha 60</span></div><div class="val-row"><span class="val-chip val-badge-w">aprov</span><span style="flex:1">"Juliano" — Aproveitamento declarado (57.79%) difere do calculado (36.1%)</span><span class="val-line">linha 61</span></div><div class="val-row"><span class="val-chip val-badge-w">aprov</span><span style="flex:1">"Júnior" — Aproveitamento declarado (54.55%) difere do calculado (24.2%)</span><span class="val-line">linha 62</span></div><div class="val-row"><span class="val-chip val-badge-w">aprov</span><span style="flex:1">"Leandro Miranda" — Aproveitamento declarado (54.17%) difere do calculado (20.8%)</span><span class="val-line">linha 63</span></div><div class="val-row"><span class="val-chip val-badge-w">aprov</span><span style="flex:1">"Leandro Sampaio" — Aproveitamento declarado (58.89%) difere do calculado (37.8%)</span><span class="val-line">linha 64</span></div><div class="val-row"><span class="val-chip val-badge-w">aprov</span><span style="flex:1">"Leudes" — Aproveitamento declarado (70.83%) difere do calculado (53.3%)</span><span class="val-line">linha 65</span></div><div class="val-row"><span class="val-chip val-badge-w">aprov</span><span style="flex:1">"Marcos SR" — Aproveitamento declarado (55%) difere do calculado (29.2%)</span><span class="val-line">linha 66</span></div><div class="val-row"><span class="val-chip val-badge-w">aprov</span><span style="flex:1">"Mauricinho" — Aproveitamento declarado (61.02%) difere do calculado (35.6%)</span><span class="val-line">linha 67</span></div><div class="val-row"><span class="val-chip val-badge-w">aprov</span><span style="flex:1">"MM" — Aproveitamento declarado (64.17%) difere do calculado (41.1%)</span><span class="val-line">linha 68</span></div><div class="val-row"><span class="val-chip val-badge-w">aprov</span><span style="flex:1">"Nestor" — Aproveitamento declarado (59.67%) difere do calculado (37.3%)</span><span class="val-line">linha 69</span></div><div class="val-row"><span class="val-chip val-badge-w">aprov</span><span style="flex:1">"Netinho" — Aproveitamento declarado (62.21%) difere do calculado (41.9%)</span><span class="val-line">linha 70</span></div><div class="val-row"><span class="val-chip val-badge-w">aprov</span><span style="flex:1">"Neto" — Aproveitamento declarado (60.96%) difere do calculado (39.5%)</span><span class="val-line">linha 71</span></div><div class="val-row"><span class="val-chip val-badge-w">aprov</span><span style="flex:1">"Pedro" — Aproveitamento declarado (55.71%) difere do calculado (28.6%)</span><span class="val-line">linha 72</span></div><div class="val-row"><span class="val-chip val-badge-w">aprov</span><span style="flex:1">"Régis" — Aproveitamento declarado (60.94%) difere do calculado (35.4%)</span><span class="val-line">linha 73</span></div><div class="val-row"><span class="val-chip val-badge-w">aprov</span><span style="flex:1">"Reims" — Aproveitamento declarado (55.6%) difere do calculado (34.5%)</span><span class="val-line">linha 74</span></div><div class="val-row"><span class="val-chip val-badge-w">aprov</span><span style="flex:1">"Sodré" — Aproveitamento declarado (65%) difere do calculado (44.3%)</span><span class="val-line">linha 75</span></div><div class="val-row"><span class="val-chip val-badge-w">aprov</span><span style="flex:1">"Theo" — Aproveitamento declarado (58.58%) difere do calculado (37.3%)</span><span class="val-line">linha 76</span></div><div class="val-row"><span class="val-chip val-badge-w">aprov</span><span style="flex:1">"Ugo" — Aproveitamento declarado (66.96%) difere do calculado (42.9%)</span><span class="val-line">linha 77</span></div><div class="val-row"><span class="val-chip val-badge-w">aprov</span><span style="flex:1">"Vagner Paes" — Aproveitamento declarado (60.81%) difere do calculado (36.5%)</span><span class="val-line">linha 78</span></div><div class="val-row"><span class="val-chip val-badge-w">aprov</span><span style="flex:1">"Victor Uchôa" — Aproveitamento declarado (54.84%) difere do calculado (32.3%)</span><span class="val-line">linha 79</span></div><div class="val-row"><span class="val-chip val-badge-w">aprov</span><span style="flex:1">"Vinicius" — Aproveitamento declarado (58.93%) difere do calculado (35.7%)</span><span class="val-line">linha 80</span></div><div class="val-row"><span class="val-chip val-badge-w">aprov</span><span style="flex:1">"Wagner Melo" — Aproveitamento declarado (74.36%) difere do calculado (53.8%)</span><span class="val-line">linha 81</span></div><div class="val-row"><span class="val-chip val-badge-w">aprov</span><span style="flex:1">"Bruno Marcel" — Aproveitamento declarado (0.6351851851851852%) difere do calculado (45.9%)</span><span class="val-line">linha 82</span></div><div class="val-row"><span class="val-chip val-badge-w">aprov</span><span style="flex:1">"Elvis" — Aproveitamento declarado (0.6079545454545454%) difere do calculado (43.2%)</span><span class="val-line">linha 83</span></div><div class="val-row"><span class="val-chip val-badge-w">aprov</span><span style="flex:1">"Theo" — Aproveitamento declarado (0.6415094339622641%) difere do calculado (45.3%)</span><span class="val-line">linha 84</span></div><div class="val-row"><span class="val-chip val-badge-w">aprov</span><span style="flex:1">"Geromel" — Aproveitamento declarado (0.6694444444444444%) difere do calculado (47.8%)</span><span class="val-line">linha 85</span></div><div class="val-row"><span class="val-chip val-badge-w">aprov</span><span style="flex:1">"Jubrant" — Aproveitamento declarado (0.5789473684210527%) difere do calculado (40.0%)</span><span class="val-line">linha 86</span></div><div class="val-row"><span class="val-chip val-badge-w">aprov</span><span style="flex:1">"MM" — Aproveitamento declarado (0.5656565656565656%) difere do calculado (35.4%)</span><span class="val-line">linha 87</span></div><div class="val-row"><span class="val-chip val-badge-w">aprov</span><span style="flex:1">"Nestor" — Aproveitamento declarado (0.5911764705882353%) difere do calculado (38.8%)</span><span class="val-line">linha 88</span></div><div class="val-row"><span class="val-chip val-badge-w">aprov</span><span style="flex:1">"Júnior" — Aproveitamento declarado (0.5791139240506329%) difere do calculado (38.0%)</span><span class="val-line">linha 89</span></div><div class="val-row"><span class="val-chip val-badge-w">aprov</span><span style="flex:1">"Carluxo" — Aproveitamento declarado (0.6354166666666666%) difere do calculado (45.8%)</span><span class="val-line">linha 90</span></div><div class="val-row"><span class="val-chip val-badge-w">aprov</span><span style="flex:1">"Juliano" — Aproveitamento declarado (0.7098214285714286%) difere do calculado (53.6%)</span><span class="val-line">linha 91</span></div><div class="val-row"><span class="val-chip val-badge-w">aprov</span><span style="flex:1">"Álvaro" — Aproveitamento declarado (0.527027027027027%) difere do calculado (32.4%)</span><span class="val-line">linha 92</span></div><div class="val-row"><span class="val-chip val-badge-w">aprov</span><span style="flex:1">"Marcos SR" — Aproveitamento declarado (0.6111111111111112%) difere do calculado (42.6%)</span><span class="val-line">linha 93</span></div><div class="val-row"><span class="val-chip val-badge-w">aprov</span><span style="flex:1">"Aldo" — Aproveitamento declarado (0.5848214285714286%) difere do calculado (37.5%)</span><span class="val-line">linha 94</span></div><div class="val-row"><span class="val-chip val-badge-w">aprov</span><span style="flex:1">"Chico Gol" — Aproveitamento declarado (0.6105769230769231%) difere do calculado (42.3%)</span><span class="val-line">linha 95</span></div><div class="val-row"><span class="val-chip val-badge-w">aprov</span><span style="flex:1">"Vagner Paes" — Aproveitamento declarado (0.5740740740740741%) difere do calculado (37.0%)</span><span class="val-line">linha 96</span></div><div class="val-row"><span class="val-chip val-badge-w">aprov</span><span style="flex:1">"Denilson" — Aproveitamento declarado (0.5277777777777778%) difere do calculado (33.3%)</span><span class="val-line">linha 97</span></div><div class="val-row"><span class="val-chip val-badge-w">aprov</span><span style="flex:1">"Marcelo" — Aproveitamento declarado (0.5697674418604651%) difere do calculado (41.9%)</span><span class="val-line">linha 98</span></div><div class="val-row"><span class="val-chip val-badge-w">aprov</span><span style="flex:1">"Leandro Sampaio" — Aproveitamento declarado (0.6166666666666667%) difere do calculado (43.3%)</span><span class="val-line">linha 99</span></div><div class="val-row"><span class="val-chip val-badge-w">aprov</span><span style="flex:1">"Flávio Augusto" — Aproveitamento declarado (0.5078125%) difere do calculado (28.1%)</span><span class="val-line">linha 100</span></div><div class="val-row"><span class="val-chip val-badge-w">aprov</span><span style="flex:1">"Pedro" — Aproveitamento declarado (0.6785714285714286%) difere do calculado (52.4%)</span><span class="val-line">linha 101</span></div><div class="val-row"><span class="val-chip val-badge-w">aprov</span><span style="flex:1">"Régis" — Aproveitamento declarado (0.5441176470588235%) difere do calculado (29.4%)</span><span class="val-line">linha 102</span></div></div></div>
    <div id="valFoot">
      <button class="btn bg2" onclick="closeVal()">Cancelar</button>
      <button class="btn" id="valImportBtn" onclick="confirmImport()" style="background:#5aa81a;color:#fff;font-weight:700;display:none">✅ Importar mesmo assim</button>
      <button class="btn" id="valOkBtn" onclick="confirmImport()" style="background: rgb(22, 163, 74); color: rgb(255, 255, 255); font-weight: 700; display: inline-flex;">✅ Importar base</button>
    </div>
  </div>
</div>
<div id="dash" style="display: block; max-width: 1600px; margin: 0px auto; padding: 1.1rem 1rem 3rem;">
  <header id="dashHeader">
    <!-- LINHA 1: Logo + Título + Legenda -->
    <div id="hdr-top">
      <div id="hdr-brand">
        <img src="data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAIAAAACACAYAAADDPmHLAABZGElEQVR42u39eZwdVZ3/jz/POVV36707nXSWzk5WkkASEAjIJqviBsx8ZhTGD86oKAgqijjuMsow4OjICC6jggsqosgmEBYNSwIBEkIgGwkJSTpJZ+m9771Vdc75/nGqqm9ngQ72PH6/zwzl40qSu9Ry3ue9vt6vtyA+rLWSt47/NYcQwgz6+1uP5H/n4VlrhRCCZcuWfWf06NHztNaREOItbfA/8LDWWqWU6ujo2HzUUUd9DCh78Xsqm82ePn78+CPfekz/848gCNqBDFD2lFIWkGEY9gE6fqm3HtP/yMMYY2QURd2J2fcqnAJZsfBvCcD/UN9PSlm5zrxl6/+XH28JwP/2KOD/QU82+RMgEGLoEawd/H+H0pLpf8RhX5dNf0M4u/qWAPw3JDAOSF1YC0FQxhiD53kopeL3bfpJIWJhEUNPe1hrsXZA2AY8KU0Yhggh8P0MSsn4usT/LA1gjEVKwdIVu/jdA69QlfMw2mIrdlCyINKCsCClACHcHpACCQip4n+vWAhAYgCTnAwLaGvQxqC1xugIbTRWa6S0SGvRYT8d+7azdct6dm7fgp+JaG1tYsa0qcyfP59jFs6nubkZz/cPWJBIQ6kYEQSaKNLoSGOMuxepBJ6n8H33yuY8PCXiTTzwO6Eu093RxerVL/Ps8ytZs/YVtry2lY7OgJq6FsaNn87Y0dOoqW3GkwUiDZGJMICVsVYQAiEsAouUIKQAaRFCIoVASomUEiHd34WUqfBa4X5IILBWgLVYYzHaYN1Z6OkJOOnYFs58+9h0DQ+l6oakAfZ2FFm1Zi91VT5RZAYJgKwQAGlBSokVIISM71UgpUIp4W40Fg4hBdJqhI1S9WytJbKW0Bh0GCJ0hBQCo3vp7trMK2tfZMvGF9DBXqZOaeGkExdy9jlnsXDBAiaMn4hQGQD6ihFtOzrYuWMf29v28tqOHtrbO+nq7KWvt0S5FKK1RGuLMSCQIAS+b/F9ged7VFXlaGioZfTIKsaMbaRldC0jR9XT1FxLU/NITj51JCefejK79+xk3fo1/PkvT/Dnx57g/j8+xr69msb68UyZehwTJs8lX9tAJDOUNNh40aUQICxCRSilkCiEwGmv9Jm5jaOkcs8O4YTIyPh5CayxYCxaRxjrhKqzo8S0yXXDZwKUEuSykmxW4nvioGpZIpDWIoW7OOKd7iQ4XnApnGBgQUikewaphbbWoq0mh8GrAhOUeO3VDax+4Snad65h7OgmPvwPZ3Dh+89j0aK3kS3UO+URwdo1baxdv43Va9vYvKmNjr1l+noN/cWIUMQ7SiikVAghwXqpgGqtY0GWWAzWBhhTxNg9eFoipcHPaqqqJfWNBSZPqGPatLFMPWIMU6eM5cQTTuPEE07ji9dAW9tGHnv4ce6/91GWLX+Il9beyYiR05k26+2MGz8XP1vAGIiMjxESPI2UEZ6w8TW6He+0gBrQBvG1JhrAWIG1YI3FaoNREhsLQD6n8JT86wXAVthYrQ06MqnKrFQkQggswn1BuoUktbkS7EC4ITDxdwwWHZuBxN4KPN8SlrtZt2EFK55+kGJvGye8bT5f+/y1nPfecxjR3AxAR1eZZUvW8Nzzm3lhZRs7d/ZQLIUYI5DCx/NyeDJLviDJyURrJTY9NlFCE+kyI1tq6e/voVzMIEUWhFOlCIs0fiqc3T0RHZ2ajRt3sfjRreSzhvo6nylTRnP00dOYM6eVmbOm8IGLp/CBiz9E2/bX+OM99/K7O+/l6SU/YKn1mTbreKbNPJnauvGEJovWkTODSsXPMN7pVsTPxGKMGTABFZvFCQAY49bFGoPAoo3BWjO8TqC1FisG7L84iCNtkotLP+P+LIQE465eSEniAQjAXbJB2BBfWLasfYEnl9xBKWjjXeeezsc++m1OO/VEIIsFlj77Kn9e8jKrVr7Krh29lErge1Uov4pM1kMhEDLCaBkvdgn3LGQsgBYhLVaAtHmM2cE/feQcHl38LMue3EYhPwJjFVDG0I+xeSzKCYMnUb5CiALGCIwts7ejn11P7uSppW3U1Apax9dw1FHjWbRoNnNmjefSj32cSz/2MZ599il++5vfcsfvHuLOFX9m+sxjOOb488gWxhNa311PHHrE4kkaV1i7XyRjYvUPxlqMtamwWCzaDvbThi8KEGCFsznY2LvGOUrJKW1sBhjYcwhr3QLE35HCOT0GA1ZgrKSQlby67kkevPunnP/+E/n0Z7/NscecAsDO9l6WPPY8Ty17idUv76avmCHjV+OrEVRXxSGYNVjrnK0o7EKKgtvNmHjx3SOVCvqL3ZhIUe7rY8HbRnHmqVNQYT+PP/oCvZEGUSCXLSC8aiCKXwMapBx048sapBRIT+GragwepWLAmtVlXnzhOf7w++eYNX08bztmOotOmsbChSeycOGJfOYzO/jd7/7IV7/xLRY/sI+z33MlSjW6y1TxzhLaaU6UU+tCpGGmQMS7nQotYTDWpJ8xmOGJAg6qBYx1EmkZuDDDoHjcCptEwu7zMhEQ57UaQGgDMkJYQUb4lHraeXjxTznl9Jn84lc/xfNybNnSxQMPLeexR1ezY4tBKEUm30xN3nPLYQxGJ/tCIoSHNmVax7fQ0xPQuVeTyeTQpgzWmaRIF1mwYDpHTK5FCsOJJ05FYjhp0Uw+/Zl3saO9i1Ixw9PLttPRAVJZrA0QVqKkwkQRs6aNZ/u2DsolgRUCbQMMFqEEWVlNnlp0OeL55b0898zj/PaOJzh+0SROPnkeRy+YxCcu+xgTJk/gPe/5ACuf/SPHnXgh5bCAkCre7bGZxP092VjO1DpTaWL1kKxJIgjspzGGJROYqpNK1SIGvz9I5SQXlrxi+2SswcQhXqQjtBFYG6HYy5JHfklNIeA7//5veF6Ol1/axlWf+Qm3/fQF2ttz5GrqyRSqMCLC0I+1xYFdSXLzmmJ3F2e8YzYfvuRkgtIOyqW9IMsgNBaBNYJIB7z/wvl8/OOnM3fuaLARubzHhReewCc/cQ4TJzbRX9oHXh/GSKTIYnWZ7q6tTJ1SzVWfOZfamiJhucdpOwFWBhhRQsteIvpAWbI1ilxdga5en3vu3sBnr/odP/jBw0Ra865zz+GzV32E5564k+1bniOf1UirkfgIvEFLU6ninb03g/8e735b4ZMNrwawsaNhZaxuneo3VsfxvnRSJ/bP1jHoJoSrRqThozE+2azh5dWLWb9mMf/1kx8ye9Y8rLX0Fct0dPRTXTMBLSJC2x/bRoGIwUtWhAOJHiVRlJkwzjLnyBrmzZ2CL9+F5xV44pk2Hn14Fb6sQ8ksK59/hU9/so3Pfe59zJs3JtZmIeU+zQ++/xB33bUWmW1AZDVB1EdjUzUXffA8hG1n2rSRHHFEjgULxtGxdzMaZ4Oh4JSvKCOFASK0dbkNqfIUaqro6e5kx64OpFJoE/HFL3yOZU8uZfH9t/N/PjSFQmEckfEw0sPaCJHsaBHH+/FzNbH3L5Dpv9uK9w9DAQxNA4jYZZMYpDAIYdxOFAakQaDjHRZhbIQWRYwIwIIyAk+70EoTYLVx9k5rMqJM9+5XeHzx3fz9357Ph/7h/xJGLsMmVQalchgbYk2IsAqsAiuxKCwSiwR8rIGqKsnHLj2bn/78KubNbSWKypx11nzGjq3jxVUbEVaRwFyqq5p4bWsv6zdtQykP5XlI5VOODM+uWIf06lCqBmMVvp9jT3sPmzdt5N3vOo4Z08YQRT1c+en38b1bPsL8BRMIdYTEoixI44H1nHdklfu7AW0iUJDxMkjAWk11TSP/8Z3/IKu6WfLYrxCqDy1CrHHaQIgQIeJciY0w1hBZgTAGaQxWa7S1sU/gkkEmjgDMEKMAOVTbD+6HrR3IOCES5V/xntUYa9FYIisIrKRsJZGRRNojMhJtDEZYjNnHnx++nfFjm7jh3/4NIQSmIp+eODkVgduAShIGKzTWCqT06Ost8vs7H+TPS55DG4HyXMXzvvsf57XNu8hkcm5XCYiiiJo6xey5R9DdW+bWW+/l6aVrqa8rMGPOFALTBaoPRCl2Wj3uvudhNmzaDuRQqsDOtg5+ceuDvLhyK56oAjSCKHWM04gj0VBIlwq07j0lFVEYMXf+PL517ZfYsGoJa158kmzGPUNtQBuFNorIeETaJ4oUNhJYLUGDsRpr9aAI4L+pFmDjE6mBBRGiwi+o1BUWjIcRAiUjVMZDSJDWQ1oX+imhyWTh+acfpb1tFXfecRujW91O8qQ6VHnmIKpJg4iwSDyR55X1u7n/3lWcc84xrN20hUKmhlNOOZ3Fj+4hDCKkcDG91pqmES08s6yN7zx+J+tf2kFV4UVOP3ceSjah5FaX1rYKITVBWObkU06geVQLz7+wkTlHTmLTlr08+MBqqqrHIZV2Aflh1gKkkmht+KeP/CNPPvEkv/ztLxg3bhIjxsygpGUcCQiEBWMEURgSlUMMHhaJSTeeSB1A8d8hAEIIlJIoTxFnblMBELbipGKgAJNTGh3tYduGtezeuQ1rYn/BCpQwRLqfDS8u4ZOXX8L73vdejInwlYdxbv0BCakDbsyKOG5KtJPE96qprZvAAw+9ws23/BxMFXPmzKVQyLOv2AfSAwxK+XTu0/z81sewkUehahqR7efuP7xMLldLxq/HRMk9lvC8LMW+PP98zc95+aX1nH7GPI6cfTR1DfVoHYKI4kS/GrpDnfhBgJAe37ruWpYuO5vf/eJbTJtzHKVQItEuO2kFVYUqJk2dRdPIIyhHGTRZFwlg00KUiLOuwyYAomJdpXRK2KV6LeKAz4j0QjyhKfXv4vFHbqfcvZVZ0yfiKYO2IK2PwBKGJY4+/1188Z+/FIdo8g2vY3/rJayHQ7A5m+fnPFavfpXnnl9DUGpBCo+//Pkl/JyH7+eRQsWhVoS1JbI5i9EQ6H0Iv5+8X+3S2TJAWLdYGoWQWZ5dvglDiVxmKosfbGPZUx1YMlgrQVeBjAYKW4ejBYTAaMOY1gn85/f+la9/4xtY2sj6EmwQbxjFnp27+cOyP3DsqR9gxtGnoaPYpBinhYWIDY89PD0wxChAYLUALcAIRPxoiGNS4vy+i0eh2oelK+6GnvXc/fs/csIpx73+iTSg0qTwkDWAtBIrtctQCgNC0NsfIWUOL6MQSlEjRyB0P2HYSU9xN/3FPfT17SUqdRIEJcIoivelQSgP3y+QzVSTz9VRyNdRKLSQzdVTqMkTUU2oBcor0NtvkGTiMDDRAslVJuVoncb0AzdqB/6cqHgE2lrOOPfdnHHuu9NbDOJfUha6uzv452uu4fs/vJXmkWOpGzWPsnaGQBiZBuJCusqqsMMgAOmlak25XMb3NNq4Eq4TgNiPrIw7hKA3LLL5lRf5xN+ex9tPOY7i3t30bViHL0SayxbCCbjO11B75Ey0ysQKdIjSK2IhtMpFCHH4I5WPp0KE7aavdw8dHdto37Wajq52hAjRpgQ2RIioQh07EXOFFgHCcyVXKcn6OfL5RmpqJ1FXP5X6+laymQas56G1xtoQIcIKd+/wD6Ogv6eD0tr1VIcaG6vxyDfoSKIKddTMmc1HrryS237+e7Zt2UR142zKJYMSFhk/OWMNUgrK5TJRFA2fBjDWEOoQY2QaZiQiJtJkzIC3qwkwYYma6iqMMexbvZq2r36TUZEhEgluQFKMIrqOPIJjbvgXRLaZJMs8tMcYZ8usBxY8YRBeSMm0sXvXFrZvfYE9u9chKDJlUiszZ0/ihZUvEAQBCNKcxqBcewoYiVLx11Ef3Z176e3ezvatzyLIMq71aEaPnkZt7WiMqSEMqkEFTgscJsrOWosSAv3iel770nWM6e8h9AzCCrSS9AYWPX8Bc797HTXaI5uRWBMgKx6WiTdjgl2xxhw0F/NXpYJFhYQnZcdBVSHrBEUI4XSWlWjjFjofRTSGATV6IEsthCBfjrBhBNam7pMd4iZKMuMKQ8aP0FE727evZtPm5fT17qRlVDMf/r/v48wzT+ecc9/Lb++4gz//5R+RQjlhFQ45pKREyLi0ai0Yk2YXXTkWrImwFFl0wlwyWZ+lTz3OplcfZ/TomUyYeDy1NVMweGgNQthDGa1DKTIQoDDUhiVytp+MBl8LjIFc2bJXFhEeRMpiTYCS4DAkA3WYSt1p3xD29qYhYfZ1IoUBIJ0QEoUHyk/BIkrHF1whUjIuG2O8tJposK/jS5vU7FjrgBJS9tO+ew0bXvkLXV1rmDd7Dh/44GWcf/75TD5iEgB79u3l4cceYcLECVRVFejv76e/r0hPTy/FYm/6637Gx/OcRtHaUir1ucRRdRUjm0dSXd3Eu897D8ctPJXnV63kiaeWseyZDbROmMH41hOpyo8nCuNoQMb2fz+JPpRYSO0QUloOIKYEBt9EcYiZbj9XQ00TPYOhcU6rmeGuBhqn3pyHQVzsi09qDgBsRhiyUqbawXoxcCFewoFkiXbPCS8u5xxi5wjiBJGOkyseGeVRLu9i48YlbH1tCa3jRvCFz3+TD//TP9HU1ATAjh07efLJJ2hvb+fjH72Um2/6PhZLuVSmWCyyc+cONm16lVWrVrF8+XJWrXqBvXv3IaWkUChw+umnccYZZ3DCCScwZcoUMpksO3fuZMOGDYyfMpZp0yfx2GOPsW79c3Ts3srUyacxcuQCtPGIKMeAl0zFxlGIQ6g4I50jm4kyaGkwaKwQBEqD9V3UI0GLTPycNVZKtMBtpAoM6oAWGsZagDUu5WjsYHVjrN1Pui1CCrLZDHI/VIqtVPHi8DSPsBJhqhGE+Jk+9nSsZvWLiyn2tXHRP/wfvvblLzFpstvxQRDw8MMPs2nTJo4//njOP//8gxZIJk2axPHHn8AHPvABoijipZde4kc/+hGPP/44119/PWeeeeYB36utrWHatCMoFou8+upmpk2bxgMPPMCyZ1aw8sW7aR33GkdMPxlPjMDopKgjY9F//YVxeIsBA2KHYBKttYPSvhIRr8kwCsDAz9nBDtN+65gWI4xFeR7qjZISaZ5UvIGJceeVGHyvzPatz/LCS/fTPErxn9//Dv/34kvSK9mxYwd/+MMfmDBhAh/5yEfIZDIx5tQMLlmnhRMbw94U8+bN46abbuKHP/whxx13nCsfR1EK1ar8bj6fZ9asmcyaNZNjjz2W23/1C+6654+8uvkp+kudzJ7xTnL50bgo04tXMkmjJ/csDu0vpFW9gTKvrSgKVWZkRYILSJS/NUNOCh8eIqjixAfi9AcH7UophqfJ2DmUQmik2sOrm5eyZt2DHD13Krf8+BaOPeZ4wjDA9zOsfmk1ix9azNlnn83MmTPThU9wdQeHlw8cYRjieR5TpkxhyZIlnHfeea/73USojjrqKKZOmcK0qUfwo5/+hBdWvcLKF3/L7CPPpqpqKjrxC95kmHigRz8AF0swGTb9nKiAs7+xHpBDvIJBoINE7aR1aJtg0JyEC2HxPFmxsV8nRraHyvsNuDICgyfLbNr8JGvW3cs7TlvIfff+kWOPOZ5ysYzvZ3j22eU8+OADfOhDH2LmzJkY43bN/ov3urvB8xBCMGfOHHbu3Jk+4EM+vFgzGGOorq7hwx/5KF/+0tc45pi5BMEWXnjhXnp7X8X3A1dLeT0BECKprw36lLASmSxTxarauKJobeT8ARvFuRkd50eGuxpodaxaBlf/nFNmHdiTCGsDQKM8lealrT2EircDN2UZHAcaqTHShbqe18f2bU+zYd2jnHLaCfziV79idOtEtNZk81leeuklnnzyKT720UtpaGhId/2bbToZMWIExhj27t1bAcfidQXB4sAZ5557Nl/7ypdZMO9ohN3Dy6vvp9S/HaViPEUS4+xv3K0r9CfgNazLuiorUCmeMZGTGDwqNIYAm8LWIixhLAzDKABg491uBiN94lq0e5kKLWHxPT9dhMNSfHHkIJEIDRll2du+npdeeoT584/ktttuZdSosQAUi0WWLl3KAw88wEUXXURVVdWbXvyBZhj3/ZaWFnbs2HFIgMtBofFSorXm1FNP5ctf+QrjWpvp7t7M2rVLsLYDD4m0PsNxJM++shRsKtZnmCFhBqwe4kU5yfN8b0B9DqFtav93rbF40lAqbmH16gcZ05Ljjt/eRuvYCTzxxON86lOf4eSTT+b0009n5MiRNDY2pg7bcByjRo2is7PzsL+nlCKKIs444ww+8bGPkfED9u5bzaaNT+DLvrQR5rC2hR1QGpaBZpwBczCABTApTGxYooDYo7MM3v2VEmQr44QBiVRSDb7Qw1bHYG0fa9c9jJS7+K9b7qS/p4/3vPudPPrnJfT29KKUSusUb2SvD9cM1NbWsnHjxlSgD08IXJr5kg99hHvuuo+HHn2Eth3Lyfp1eP60NxEGDw6aBjnkwg4CjhKjhoeKC5NDVzcGYzTWaKh4GRO5l41fOnQNH0ru9/P2EHd08CfhSUN7+wra21/g+OOPYfPWLZxy6mncfc/9RGFEoaqKfD6PEILOzs5hWfzEBBhjaGpqGqRRXOHHDlGInAAUqqu44IILUdLD6D42bX6CcrAtBsoe7Hs29fAG8gECIyv9Ixm72vH1mBgWbgbgYC4DORw+gB0QAG0MRmuM1q7YEL+MDTE2cph8k/xZx/FqYgLMobtyxcHTvUGxj/XrH+eoeTOYcsR0Pnb5pfQU+ygUCnGRJkoXZcuWLYcM7Q7n0FrH/XiSNWvW8Lvf/Y6lS5cipYzDWtdGNlRNYq3lyKPm0NDQiLVQLLaxve2l+D15wCYVwsZdSWBjtDEWtNzPQbaayGowFqFxa5O+dKqth9UJtLHcDUQAg/FoiTPodlEco745JQzAXX+8k1K5h5NPOZklf/kLSim82L5WwqIB1q9ff9gh3/673lqLUorXXnuNK664ggsuuIDbb7+ds846i3e9613ceeedqY03Q6y2CSEYO2as0yZhGc/zePTRx9iyZXNqJoYCfdl/U7oQ3Kbh+EBkZofstB6mE5hko5IulAht3CuVvFjlmPhzaZPo62Qj0pjXUlHPVrS1tfFfP/kBRx91NG1t21m7dj2+7x9Q404WbdWqVbz66qtOUx2Gqk52fSI4t956K6effjr/8R//QU9PD/l8nnK5zH333ceFF17Iu9/9bp566qlBZuGNzGZVVTX5fA5tArJZyaZX1/ODH/zwAMMo7P7Pyr7OwxNYY1zrfLzZDujFGN48gHHqPbH3RmNs/DKDQ0GjY+nEDuzIoZZ444X7/e9/z65dOzhyzgyWLVuK72cOuqjWWjKZDDt37uTRRx+NsYtqkCkwxgxqpjiYym9vb+dDH/oQl1xyCZs3b6aqqipNAwshyOfz5PN57rnnHs4991y+/vWvUywWU20w2E8aSEBJKclms5TLJVf0tBFKSe655x46Ojpc/sDaN+2nOG3g4OBa67Tpxpihp4KH7gTqKHYAI+cA6uQVIkyE1BoijdAgI4MVgigRa3MwtZTkwGUKK1HKo1gs8uMf/5jJkyeRz+fZ0bYT3/cO+H6CQUxs9u23387GjRtpa2ujs7OTUqk0aCEq8/laa6LI9eU//fTTnHPOOdx2221ks1l83ycMw0HqVGuN1ppCoUCxWOQrX/kKF154Ia+99lq6iKKC2CGKItrb21m5ciU333wz27dvd1lGBJlMlrVr1/LII4/E4a45hHZ096crW+iFdcQS1iBshDVh/IrNceykGx2BsW9Ywj+MWkBcjKnINQsqEEF2ADQiAGUFVrqLH2pwY7BIBC++uJrVq1dzwQUX8MorG4l0RAb/oELpeR5BEJDJZJg/fz4bN24kCALCMKRUKqWL3NjYSEtLC2PHjqW5uTmmkIE77riDyy67jPb2dmpqaiiXy6+7CRKNUFVVxf333895553HbbfdxuzZs3nttdfYtm0bbW1tRFFEVVUVuVyOM844g3K5zDe+8Y3UhygWi9x1111ccMEFaafUwZ6KxTVVs18F1kmEHmi8talz4LgYzNCjgCEJgBSgJAhpYwTqQAVL2gqCJOHOK4RLVgw9D5BCGnl8yeMYa5k5cyY/+9nPkFIeyEkQP8ggCKipqeG73/0uF1100aD3y+UyPT097N27lz179rB582ZWrlyJ1ppx48axfv16vvCFL1AsFqmqqiIMwyGbKa01VVVVrFq1ir/5m7/hE5/4BE1NTYwcOZJ58+Yxbtw4ampq0u9MnjyZ9vZ2brrpJgqFAlJKnnrqKXbv3k1zzHdweC5yRVMotqJKaxMOmeHGA1inWox2sK9KO2oqE0bW0a4k4Z8drK5fLzmRFDyWLPkLo0aOpKmpid27dw+ys5W5d601dXV1/PSnP+W8885LP5OcK5vNks1mGTFiBNOnT0+/u3fvXrZs2cKnP/1p+vr6yOfzQ178/aOGbDbLtm3bWLhwISeccMIhq6d9fX184hOf4JlnnuGZZ54hl8uxbds2nn/+ec4666zDSwjGJWLna+HMASbFArpNGA1vGGiMwUThgI0xGq0jx0tjBv6btI0luYKhSqG1rlja1dHJ88+v4IhpRyCEoL+//6Cl2KQM+73vfY/zzjsv9eQPVrffv6O2qamJ+fPnc/75578pB2z/8nFTUxPjxo0bFIFU+gRKKcIwpK6ujo9//OP4vp9+9+WXXx5SyXZwDGgcY0vq8Dmbb3QYL3zsCwx3MSgtMcat3jEAjQTJ5wQhRJvQNYtWgB+MsBzol4o0vLRxN9DWrVvY3raNWTNnUVtbm6r6/Uu2QRBw9dVX83d/93epnT9UHF7pnCWJHGst73znO6mvr0/p3t5MytgYw6hRoxgxYkR6nkoWtEQIhRD09fVx0kknsWjRIodMBjZs2DDI3lcWRKW1SG1jPJGoMJQ2drpDsGW0DdFWo63GJP+LhWAo0jVEATADO91GrjScaoNoUDo4lUBrDsP+u8+2tW3HWsvEiRPZunVr+vA8z0uFob+/n5NPPpnPf/7zb6rylyzS/PnzOeaYY/4qAQCYNm0ahULhAMTR/ubCGEOhUOCcc85JP7dz584h5f4H/YtwZWMTP/uBXIxOoxWtXX5gWMNAB2gwaB3F5A7JS8d1ABeKuIsyQypG7J8dbm9vB+CFF15gwYIFfO5zn6Ovr49isZhCu2pqavja175GPp9/U9m/RAv4vs+555472Ec5jN9IPr9o0aLXzb5V5gbCMOSoo46ioaEh9UfCWBsMtUAm0rBcDwhX/PzTekzcSj68iSCr0YmNsfsXgWLbH/sGxmjsG+qfmEmMgYJQd083AM3NzZx11ln867/+K7fddhtz586lWCxSLBZ53/vex8knn/xX1f2TxXvf+95Ha2vrm9ICURRRW1vLcccd97p1iDAMUx/FGENjYyPvfOc7OeKII9ixY8dA6HnIDSP2M5si9jeSDKyuaM1Pkl5D71MceirYRJhExRg9KOVYKRTWxs6grUQCvYEeiO+9p8dh9N/73vdirSUIAi666CL+/Oc/84Mf/IDjjjuOiy666LBBDwczA8YYJkyYwFlnnXXYOAIpJWEYMm3atDTCOJQABEEw6FqNMcyYMYOmpiaKxWLaDW0PXYs7qEA4Z9s4jkATYkyI1mGasR3mMNABQizhgGNnEzyASzokLVaOpSJC4TgBXN7CxO3TmsGNDHHFMCVN8NLdlWT5tNbU19fz4Q9/mBEjRtDU1HTYKvv10s7vf//7ufXWW/dj43pjAbDWctZZZ1FVVZWmlA92VCaXEvOT4Bfc7wysqzGu5V1YgxEGKy3C6hT3bywgMmgMYdSPiTQoBw2zJu4QsgJrArTRwycAWgf0l7rIZQ1am5QaDlwTiMGmLcqR1kQ6E4MV7RCqXAPv1dU7etPu7q5BCZ+k6NLc3MzWrVs56qijhgX4Ya3llFNOYd68eaxYsYJsNnvIAk/arRPXCJqamvj7v//71939URRRLBYHfbdcLqO1plQqUV1dTcb3D50GPKjPpDGmTBj1EUYGaeJ/izOCRknCqBery8MhAEk+PMTYXgTScQRVcKlbQZoWllIihY61eqUdGtpubWoc4aKB7W0H9dxbW1vT0Gk4BMAYQz6f5+KLL+bZZ58lCIIDkk6VEPBK7XDBBRcwY8aM10UiBUGA1jrd+UIIurq6EELQ29tLS0sL2VxuCFiGij5MEQIByotQfogQ1pF1JTkPJNCPIBw+DSCVJZPVyFwQN08OZPVkhQ13S61RykNIEwvBwQOagymBUaNGAbDp1VcPuggtLS0opejr66OqquqvFoDkd4877jiOPPJIwjCkv79/kOeexPe5XI7a2toUe3jGGWekGclDqf/e3t5UQJLf6enpoa6ujs7OTubPn49UhzOdx4KIEFIjVYT0AhAGldDGxmZFZULwhrE9XEiL9CLwdKzqkw5hAdrGDB/Om1faIj0TgwXFG7o0lQs8ZswYqqqqWL9+fVrrr3SefN8nl8uxefNmZs+e/VdFAknc3t/fz1NPPcWf/vQnqqur6evrG7TbE18kk8lQU1NDNpslDEN++tOfsnbtWmbMmHHQ6wjDkN7e3gFktBCpRsjlcnR0dDB58uSD7HR7EDtQoW6NQHgGVAQyQkqb4jRs3HYvMxHCs8OpAQwqE6GUAe2qUDKWaisSCU9YQS34MQtYXMUTWNfPfgDPtPuekA48MnbcWKZOPYI1a9bQ2dlJQ0PDASp20qRJLFu2jNmzZ/9VGiAZLnHXXXdx9NFHM27cOADq6+vf0Hn0PI/zzjuPX/7yl4wePZra2toDrrO7uxtjTFrLUErR1dVFuVymq6sLYwyzZs0a/DTE4PZZ5zgPYCuFkQjjOWq+bOBK8VbE7CQ4HiapnHZIBoOK4cgEprz2Gqk0nmfJZB2zt1RRrI40XtbiZSzKS6hPhl7hirBksllOPPFEtm7dmtr6ZCcmO2nOnDlEUURXV9dfBajwPI+lS5dSKpV4+9vfThRFB9QO9mflTBZZa83o0aM55ZRTuPfeew+IHsIwpKenJ72+pHC0ceNGlFK8/PLLKKXenDMrDEJalA+eb1GeRiqDVBqpbPxfE2uGYcsDRCDLCBUiZOyAeBFShfhZTSZvyGQNfibCz0YoFXMKi8EFn9cTx+Sdk9/+drTW/OUvSw7IsBljyGQyTJkyhWefffZ1M3Cvt/hSStra2nj66ae58MILU3Ozf+2gsoZQ6TN4nocxhoULF9Lf38/KlSvT3AJAR0dHCl9LvhdFEZs2baS5uZlHHnmEefPmMWPGjIoEkK3Afb+eM6gRUiNkgJBlpBeivBDlRXh+hFAhUpVjtpI3LgYMjSlUGKQMQJSR8YmQAVaUkCpAqQBj+zC2Hyv6gWTky9Ax9Ym+OPbYY6mvr+eee+4mDMNBuzzZafPnz2f16tWUSqXDSgolO7i/v59f//rXvOtd70rr9oebV0g+f9555/HUU0+luYve3l56enrS98MwJJfL8cILL1BVVcO+fftoa2vjvPPOI5PJoCN90JzfwfwnmzQPMrDrkQFCOi2MCBAyxArHjTxsGkBIi5cFL6tQGYGRFiM0KMdPE+oSVhhHwyccmUQYVYZUhwIpDPybwA1jGj9hPGeffQ5Lly5l+TPL03CtUgAaGxuZMmUKjz/+OEqptBR7KOzf/gJw++23c+yxxzJ16tQ0PHuzYWRLSwvNzc2sWrUKIQTt7e0HFICkVLz44iqOOXYB9913H7lsnne/+90HrLMd1ER7CDComxmDtSGWACE1VmqMiLBSIz3wMsKBd/5qAUhxHRpDGSM1WmgiEWKVQfg4PiAJQrmqnvQEyJAg6DuQvFhYBrMN2LSRQeAADUII/vEfL0HriJ/+7GcH7M5ECE499VReeuklnnnmmbTuXqmyE4Bk8krSvXfeeSdNTU2ceOKJqXP214SSSRj55JNPsnfvXseJlM9TW1tLVVUVW7du5Ytf/Gfq6xsol0rcfffdnHji25k7d24ctonBAmDlYKj0ICmJqWaFjRlbIsfPLCJQBi8rwbfYNDoYtjAQhIywlF3cGc/+caGURcYX7DiWLMZEBGG5gvXTMBTiOhcTGxYtOo6TTjqJO+74LZ/61JXMmjUrtd3J4lZVVbFjxw7e/va3c84553DmmWcyf/58pk6dSlNT00HDwyVLltDV1cUll1zyVzeRVmqB1tZWampqWLZsGePGjWP79u288sorLFv2NI88+gjtu3Zx9tln8/Of/4ZyucxHPvpPeDHNnHpTKW0TO4M6zsg6OH2CEzS2hGE48wDCxN5+iCYCKVGehy9c/7YO44lVUuBJkNJSLhfRJkw910NpmMp5ewLQOiKXq+YTH7+Sv/0/F3D99Tfws5/9ZBAzhpSSzs5OHnzwQcrlMnfddRd33XUX1dXVjBs3jqlTpzJ+/HhaW1sZMWIEhUKBffv2YYzh0ksvHZbFrzQrQRCwe/duvvCFL5DL5di7dy/d3d1xKtujeWQTGzdu5Ne338FJJ57Be9/7nvQ+qPBvUm1gD+YdkTZSuOJbAJRjEo4wheEJIRBedOhn/qaKQQlJlAzxJM4JiZ+fiTkDPSXSv1sM5SCs8AEODQ8zVu+XSXS/M3vmPMaPm8Vvfv07/u7v/pazzjprUJ7++eefZ926deRyudTTDoKADRs2sHbt2kHnSOoJ3/3ud9MGk+EQAGstPT09bN++nV/96lfs2LEjhXzl83mUzFAs9dHSMpIHH3qQzq59nHD8ifi+NyCEqZk0bwjkTSYJCSlQCiwhQkqUMAxU1QXS08PkAyQnVgLhu4SQ57mXsWVCU3RFn3hWgJQGKQ1a9WNCgUrWy3opkjhJGkkskRJ4QYDVxcH2BlB+nqmTTiKKqrnmmqvZu2d3nHqNYgFYQalUShMtiRfu+z75fJ5CoZA2dORyOaSU3H///SmE7M2Wkyv7Bdrb2ymXy9x7772sWrWKQqGQ+iLaOL/D9zzat7exfNlKRo18G40jphw06rDasXtEUmOEcYM4cYO3ImkrIBTCqX4vAhVhZBSHhW7RPV+QyQjkELf2YSSCXDTgmkFDEMape2WQaoC/X3gG65Udr3AaBrqmCDdQkoFplwK8YhkblAb8nvi5KN+nsXEa06adzIoVL3LNNZ9DCMhk3A57ZeOmipLywKKkI2ni5tHkz57nsWTJEp588slBkcWbsftRFKVgjs2bN/OjH/0orpoOoHQcTN9N/ejsLJLLjmbSpEVkcgeHgetSGWk1Rul45lKs8S1pf0WKCZQG4UXuWQsdD+DSBFGRUJcJoxLGhMOoAWITIMQAD5AL90zMcKjxfIHybXxBuBBRpMzAg/hxkgYS30ooh9hgYHpo8qlM1kMojzFjFtIyZhE//skvue766+js6sRay57du4ccviWJnmKxyHe/+9009HszWqCvr49t27ZRLBaRUnLdddexceNGMpkD29ektGihQI1i6hEnk8uNJOPnBtn55Lnovn5EZNygKNSh+YRsokUtyoNMRuJnQHkG5Vk3YUTqeK2GLROoncMho1gQIoQIMQQYAlAhRpZBhggZIpSLR8th3J6lMum8wARMbKzFR6CKEbq/WOEpODtXU5vBy3pEtoZpM06jtn4m11z9dT50yYf44x//wK4dOw6LFEJrTT6f59577+UPf/hDWskb6hEEAe3t7ezYsYMwDKmpqeGWW27h7rvvpqqq6uC9iwiMqWbS1JNpGnUkgbZU1+QG+3nx5euubpSOUBZMPBInCaH9GBQbBmEsvMQIrIAw6kebEn7G4vkWZAgyGOZEkLBImTBSJXlmg6dA+QKkRhMS6DJGRHhZDz/r09nlgB1+roBUg/v7LK6FjFJAqad30EMDTVW1T21DjnIQkc2NYfbsM6mum8jiBx9ld/tOvva1L1NbW0u5XD6sWF5rzVe/+lV27NiRhmKvpwmShd+6dWva0NnY2MjPfvYzrr/++oPu/NTBjXwmjF/AuNZjKYd5UGXqG7MHTfSUu7uQxsaMK2JAALDkYgBsUA6IoohMxndTWBT4GYcICsMSxjiCrv8WkiiEiSdnCoTDe7mpWHG/oJRxccK3WGkoZBTtO3vdQhcyBLlqhBZ4xmKkS/hkrSKgn3DPrgFwiXAjUDLKZ1RTLdgAoxW1hUkceeR7MKKFT37qM2zYuJ4bb7yRfD5PqVQik8m8oWevtSabdaxin//85wfVAPavF/T19dHe3s6uXbsol8tpcsfzPP793/+dL3/5y+n3XCHJAyFRCjyVwZhaWltP5YgjTnbjXYwhm5W0jKzf77m6qIrdHVQHlkCa2BcwKCtceFfn0tV7eroItUVlLYZiOndRyQFORhULxlDTC0PzFUXM2hfDj52znoyMcZk95UuUEm7GhmfJFTza2/dSNJpcXQ2muga7b98AFDzlmg0pbd1WIZHC8QQIwZjRDcAmJBIdKepqJzB//nm8uPJuPvaxy7jqqqv4zne+ww033MCaNWtSb//1HLwkiXTbbbcxbtw4Lr74Ypqbm6murk7xegkCOQxDisUiHR0daY/hb37zGx5//HGy2Wy6+EkMJqVCRyFRJJl6xPFMnnQSWmfdlDNjqasr0DKqfiAKiL16Xeyn2LaDJiEpCoFnDTqesh5Jiaxz39nVvosgKpPN+6iMxUdC6CaFynTqqJvkxrAKQIxEQTrUb4IFEEA2m3E1qihyth0DlPFrfPbu3UNPRyeFuhpMTY4Ag49Kk4KRFGS1IHytDcoRNusNgkePbR0R8+sZhBREWpDzJ/G+8y5j1+4nueGGGzj77LP53Oc+x8MPP8ydd95JqVQim80OEoTKSl4QBJTLZebOncukSZNYsmQJHR0dZDIZcrksUroQMQxDyuVy2n08ZswYjjjiiBQEmtQfUiickvT3dTNyZDPve++lvLatQBjksUIiRB4TlRnRUGDEiOoK4+9q/+HOvdC+G3w3Fk9aV2OxSMqZDIURjvy6fUcb1mpq6vJIvx+0JmENMlYjpBsY4fmWoaY5hoQJdAzhGiECpDQoJfF8L1a5IVEYgJRYK+O5wRH5hizbNnewd2c7o2ZORzbVEpoIoVR8gxBJyGlBuG0npqsLRjYNOufYcSMoVHlEkZtLiBSUerOMHjuam26+lH/91xn8y7/8C08//TSXX3451113HQ899BB/+ctf6Ovri2cdKbQeSESNGzeO97znPXzoQx+itbU1BW729/enoWOCAvJ8n6pCFblcNo0arr/+epqbm7nnnnvJ53MpwKNU6uXo+Ufx/e/fhJeZxKev+gW+l3PlWxRal2htHUUhr+KBG8INfxQQbN5GZl8HVol4FI7zsYwRhPkcuZEjAdi6dTP4IH1DKezHigjlCawweEKgDU5Li6BiosuwpILdcFDpgdXGqXvPdaEaEyI9ga8UQRA3KYiAqtos/cV97Ni2nVmzZ5JvGeV63SuOSFgyQhLtaqe4bw/ZkU0D8DJCxoxppK6+wK72CN93pBNS5SgFfVTVZLj22ms58cQT+ed//me+/vWvs2DBAj74wYs499xzeWn1yzzxxBPs69jLiBEjGDt2DPPmHcU555zDEVOnUg6CtGwrhKC2thYpHcMXcfNl0vPgsH1unkBz8yi+/vVv0NfXx2uvbeH551dQVVXF5Zd9jKuv+RTNI0by2ONr3IaIO6KFMFhTZurUloHchRgYwdG7aTN+fz82m4yJc/UVi4Xqagoto7DAK+s3kK9WeDlBqAyZjMKEjrwDAcpzQyasiE3CsAmAB3jWFaqkAGXQooQRGpXxUVKhTYCREVIpZKZIzYgmIltiw6aXON2ejjd1FkVxHxJLICUZoyl5lpzO4O/rpnf9i1TNmI6xxGpY0DxCMXlCA23bduL7eYTJACWULGC0AGE4++yzWbRoET/4wQ+48cZ/51OfupK5c2dz8Qf+ibctPJEt29bxf//pw2S8DAIISgG93T2YOCOZpGTDMMCIMsL6KOvmF0kR4eU8aqoLaCvZvWcfS55Yyu9+/Qfuv/93eL7k7LPewzX/fBXHH3fCAHZReHjaxN5YBKZMVTbLzJmTBjIh1uUIZH+ZYP3L+CoiVBk8HRBKD6Ul/SbAjB5FduxI9vb0sGHtqzSPaiKT1wQKtJYYHSKliS2nxFM+uWw2IXAcPg2gfJecidtC8H0/niEk0qpfNu88cWNDCjUSryBZ/tzzfEwI6o+YRrm+Ad21B0+6B+RJF/R5OmT3ilWMeud7sNJP418pYeHCI3jiiS0ICnG9PB4WExdPtNbU1NRw1VVX8YEPfICf/+Kn3HzL97nq6isZMWIs9Q0ZentDTjn5FCZPbKWmqor62jqsioc+p4SLrilDWunm9eiAcqmbHds7WLFyFU89/STLnn6KdRvWkZENXPg3f8c/feQfOP3Us9wgBx3GdQc/rXinM5TCflpb65gyeXRMph0PtRdQ3tlGz6ubaFbO/xHWZUilVWgrqZowEarrWLPsaTa9tol5p0/CiDKRDsG46MsK40bIyNivEHpQmfmvB4VK8DNgKSEkeJ7zdo2xMQTczd0xxhJFIcYG1NdpmsdW8/iTT9Pd00ftlPEwfhzFF3aRxUcZRUY70sOcB2LNBvSOnYhxre5BxOeeO3c8NTWCstYHjVmTvL4xhtGjR/O5z36Bk08+l8s+fi1tuzrYuv1V/u2Gb/Od79zElMmtTJ40lrFjWmgc2UJdXT01NTVpLF8slujs7KCjcx87d+5gy5bNbHzlNfbs6QLyNDSMZ8LY07nw/HO5/sYrUzdJa+3yHPFGEPF0NIUbllkO+5g5exJ19T7aaqSQaGvxgeLLa5A7dpKRHsIMwLis8Oj3ctRMnw7WsvyZZyiFRRrH5rBeyfkJkUEJg8r6MaDGNeVKlbC4DBsqGLI5yGTjZm7jOoQdIXQi8CYmOnSxtcoUGTuxhpUPbeGFlS9w0kknkJ81g75Vz5CpQLeUpcEThuotu+hfvZ7qca3ODAgBhEyc0MT0aWNYvnIfVfmqQ+bnXcXPOXu53AhGjXobTc01lMLd9HVvoWPfTnbt2c7GV1ej9TMY03XICqVQGbAFCvlmauqnMmvuOOpqx1FX10p/v6KhISGECPC8TJqIOuDXrGuF8zzNwmMmxpVxl0eRQiC0pfeZ56jvLyIz+ZQ2z0ooaUNxZCNjjzoSIwRLn1pKVY2kulEQ0u8cPyUg0qm6MTZyLWI2RMhhLAdbXLePnxFE2oUu2WzGVQm0TiFfQkh8T4EnKUadtIwfRWS28+gjf+akk06g5ui59N5XS1AOkcpN/9bSkjVQ01Ni99JnqD7z7YTCIwsY7bJeJ5x0JM+seMSVOIXBioPToLmMpSIymiCCSPsofyRNTWMZ0WQQskRvzy7mzGnlgx88io6OPXR3d1Mul5FSUlWoorm5hde2d/PjHz5ENjMW4dVikURWExooRr1E0cA43UOk6+OyrSQsl5g4sYVjjpkeI59cL4WnJP1bXqNr5QtMNJLIWJQVMTuYpDPS1MyeRX7qZDbu2cfyZU8zbmIDhQZJl9EoIR1jGxFR5NbEAXQknl85eGpYEkFxNVBYpIw5AbWOqV38OMtmBmageQLtB/iNIfWtBe6/7x4+fc1VFI6aRzBxKsWXV5NVFhk5WxggUFlJ1/NLKa5fQ3bGXFeztxmstLzt+ImM+KWlp6eMEZZIhvHEVDuogJR2xxBrEGHRVmO1Rtg8nqwFSjQ1j+X444895O2ufHk7ZFYQiHoI3BwEYhurjBvZmkzlGOD3len5tbBxBJAlCNs57oTjqKnJYkyEtIpACDJA55OPkdnZhlQQSk2AIBspDIK+bI4RC+djpccj9y9my5ZNnPL2aZRUJ6Zs4wpsBBmBQMUE3ZJcJk9oe4ecCRxiLUBiDESRIYo0URhircPW+1mF8gTEk66M0I7Hxgi8PEya2czzK59jxdLlqKZ66s46ASMyFCKFB2SsRXvgZT2adnTQ+6clKK1RnkD6Lk07YUw9Z515FCYs4ZPFczkw5whWQLaTtK6v3KRyz2bxbA6rBFYajAwwokRk+w9RNXTl46A/RBrnECI9kBmEyCBEFsgglUnh447BTLgEmXQ5BF/6KDxsFDFyZDVnn7sgxcVoAaES6M5dRA8+QVNkMb4ga8ETAukJIhPiTRxL46ITEMD9d/yefJ1P/fg6ykGZfCHnWNiUwPc9pBQxoMQQ6chxErxO2/nhmwBjMcYNW9Q6itPAFmsjQuNq4EiLlwAzBQiVAxEyeU4jLz72Grf+8CccueBI5JzZ7Bk7lt62XUhPYm1E2fPwpSKrPXY9s4qGXbsp1efpL0dkjUIqwduOmcRD9y2nY18HNnBTRnt7ewjDaKABw1g836Orcy/C7nNZUaGxys349aSbVxuW+unq6nak1pXt6iaioXEEOigho26k50KRAUZ8AfRRKmfo7uoik1PkstWuKikhDAL6iyV6uzpRopOw3MPR82ZSVyvo6NxGQ/04sFCwIXv//Dh641b6clVs9y2ekYRCoFD0WUHz0fMo1dez/PHHWfLIg0w5pgVRXUKHEWFoQbiqYBSVU01krCXSgdPYDGMewFqIQggDg+/nMDokMiF+RiA9Px4nZ9ISqw00QWgoehEjGgvMWjCehx57hDVnnUsmivDa95Lt6yfyLVHcUxhJS8ZY6rraaP3s1azp2EHnvk58FFYIrFG07ytRKml6eqr5yCUr2LpjS9ohlMTXSkCpFLBvr8DaDFaWyVaNoKm+FbTH3r1buPuuh3liyQ8ZxKJhIZvJcMS0iWzZvI8Nr+xCKoMVA6VZ4vTvHXcIHnnsRzQ01HP++z/IJR++iA3rX+ErX/4Kr23dQV+/pbMjwNqIjrsW8+BD/4G1ASee8Ha++NWvUlsqs/5Pj7GseyurevrYGYSUfechZCJBIAXml7ch7r6L3v5uZI1m/MwaPK8XayWRjpw5VjYOhU0c9sULn4a1w5gHyGQgl89QKhfROkIqQRCESGvwMxmUFRRLJaw1ZIWH54FVlt6eHor9AfUjxjGiuhZjoDRyBAEWz0LOgLSSKMYPvLD2FZYtfpCaEQ1Mbh3vuG+ERBhLXVMe5Sm2bNrK/Q/cS0NTA62trRW4AJddq6mNaGnJgpCEppd1619ix85NKLL4PkyY2IKbPloJGPHYvm079957PzU19cyaPR3pR/FItgpcPhZrPMKwnzVr1vLpT3+KIOhnw/p13H//Q8w+chajW+oYM0YghCbSBikytO9s50c//jFvmz+P02tHcueSx1m8dytdI0YyfeIc8liMEPhakJGS0GpsuUjbzk5GjW+mbkSOINqDMfGkdmvQkUUq6RBCQsSleomflXieHEYnMK4uh1ERa0OXFhYu1alDTRT2I4Qk43so5WENhKafnMziUUf3vlc5c9GR/NdPf+py7QnOKCadFFKko+dvu/VWvv71r7Ho+BP4/i23DAyqtBBFbqzb17/+dW6++WZOPPFEvve97x1ADl3ZP2Ct5Wc/+xk33HADke5hwsTJ/OpXv6GmpibtEI6iCN/3uemmm7juuuuYOGkSt/7ip9TV1mOMTiFk6biWWGD+8uc/c8WVV/CfN30PKSUjmhu58YZ/45i3vY0wCJzvZF072y9/8Qs+/bmrefquP5CxVTzVuQfbMIb/vOHbnPGOd7iR7/F5jHURVRiGXPIPF/HMqqUU+2qRBYm1uoJwIuYh1A6AK4XEoClHcaKI4RoblySDPB+ESJnBsW5ApOf5+BnfhT1hQFAO0FE8u04IpPSQSuH7vmPwzOXI5rIOsJnPk83myGQy5At5zj33XGqqa4giTcb3yWUy5DIZstkMVVVVZLNZ3v72t6cLnM1myWQy6SuXy5HL5chms+RyOfL5PBdccAFNTSPiVjNFLpdLryWTyVAoFPB9n9NOO41CoUAURRTyBTIZP/2tfD5PIQaY5vJ5/IzPySefTOu41rQdbNLESRxz7LEopdx95dw1KKWYM2cOdQ11rHlxLTt37qXfaMZPn8I5Z55FNpMhm8uRyWbJpYDWHLW1NRxzzLH094f0dLlIBsGgcrKOw3ARdxLHA96GOjHmcEbHkk4Gk0qS8f2YkcK1S4uYOMklYyRKeUSRQYQGwUCIZCvGxK1YsQIdRY4oIXbkBiDbA/OJbIw7eOGFFygWi+zduzet3w9CGcWfCcOQBQsWpL6BQwLLA9g+EtOxbt069uzZQ1dXF3V1dYMYPxMtsW7dOvbu3cvChQtTLECpnEDe3LXX1dXy3LPPceScI8kXCulAJ4ApU6cyflwru9ato70+JFAeRkqCMCCncoOuZdeuXUilyMQQds/z6Ozsoh4vXXhr3UwGB8MXGAs2MnjKx/f94c0DWCAMiClU4ny15zgCdBShjcXzVKwRFDZyVDK+8vGUH7c0kfIFC+EGHnz5S1+it7eXP/3pT+koGCEHhgtXfj6KIr75zW/y9NNPU1tbm5ZtE02Q3PBXvvIV+vv7uf/++9MM3f6In+R7SSHoRz/6EbfffjsNDQ309fUdQEQlpeSWW27hgQceYPHixYwfPz79dwAT4w1XrFjJZz/7We666y4KVVXY2DG21lJbW8u8OXO44+WVrO3vQEiFH4GVoqJqKLj55pu58847qa6pxRiNNAbfl+TyFqlCTGgqKooVA7njid7WCMpBNDDHYLjyAEh3w57nYu0wCAmjKDUHWmuiZGchCIKIcjkmjax4mIMmju3H7Zsmc/b7ZEKOGEVRSgd/aFMlU2bRITdaGUMQBAdQulUeCUCkEm2UsqTjsnelcpkpU6dQ31A/yBNPvnP0UUehpcfGqEQgBCrFR+93LWFAGEagwcvAzKNHM2pSFf26N50Z4Psu4+d5pCxuUliUdA9xqLD3Ic8N9LIgPYXnqxh14uF7HpmM77D6lpS9MuY0Hui8PcjoWCFECr0afK6BkbH7L+yIESMYM2ZMOh7+YEepVKK/v/+wmjvr6+sZO3Yso0aNOmTTSENDA6NHjx4kXJlMdgCvLxwaas7cuQgpY0dODDrP7COPpKGqnn06InRsLyjEoEWor6+npaWFUSNHgoVyWCRTZYlkkdBG8RyApOJn8HyB74l4oIdDbLmaghxGHyDemWHgSCC1MeSUolwO0cYhhLDgexmnyqREuyfivPtDSOP8+fMPyQi+/5+VUnzrW99CCMHLL7/MBz7wgYNOETnqqKMGUbNVdvMcSgCuuOIKPv7xj9PR0cEHP/jBQcyhiQr/7Gc/yxVXXEFjxWjaZcuWsqNtJxnf9fkX8gWOPebYQ57niKlTGdc6jk0bN8UT80TqZyQ+x1VXXcUnPvEJPM/nsUce5Ytfupr1L21m9tgmvIyHNnE5OXTaRyqJiQbawioHRw9jHsAtsOcpymWNFIIgdBhAgcREblAkxnUHR2GAke5CgiBgMJHYwK647rrr0sVJWrsOxbYthGDECEcjN3bs2EE7tfLz3/rWtwaFgZUs3ocShoQXqLq6+gDzkfxGJXeQjlz3zn333sfuPbtpaGigWCoxZuwYps8YzByanC+ZbzBv3jzWrlmL7/sEQYBSg6eT19XVUVfn+BIv/NsLueO3v+WpF/+EDRRkXe+l5ymM0SjPQfAcB6fLDQjpk8nIIWcCh8wVHEWuFiClJZP1yPgenieRViCMwGrQgSEqR47HNoZcJ9pBVCr5Ct4f9xmF53lp907S87f/Qrz66qts2LCBdevWHdLGVQpQcp7Ozk56e3sPqd63b9/OunXrePHFFwmC4KDw8m3btrFmzZpYO7jzfPKKTzJ58mTKQZkwDNLWdLuf+q8U0Dlz5qYDLdavX893v/OdtKF127ZtAyP4Yt5fKTNIk8EGYMKBtrfE7wrDAZ/IWreRwsgwVFjwEMNAEc9+FBgjCcoaJSXaONJiKYSrEmobl0gFwouLMtIHYQdZ9YRo6elly+js7HS7zjpa1d/89jf09fUdsAhaa6655hqee+45ClUFTKTxhRrUUqa1JggCchXkiz09PVx77bV0d3cf8JsJQcRNN93Er3/9a+rq6ujo6EhZvxIhklJy4403snjxYv70pz/R2trq/ILGRqprqtFtTuCPOvro9N6UUmzbto3u7u5BbGDTp08nl8uhjUPtfO97N3Hbz39Ob18fZ555JjfffHNFv0CMgBKOAMp1AxlE0s9gJVIKpCJlBxfWIizx5NZhEgAlFUrF6l2bClo4VyJ16rZCn1hLGBqIIqQ2BzBeOIpzy3XXXcczTz+TtlY5ZI3Ez2QOusOjKKJUKrk4t7K1wFpUzP2zdOlSzjjjjFQAXAzdOdCPf5AjQQYnFPSH+kzC8VsplCYe3lgoFFgwf/4gzfPcc8+xfPlyrr322vRaZ8yYTktLC9u2bSObzVIo+JTLAaVSaVB049hYRczC6optypMYbWOTJuP4T4J1WUA3R9AcSDDy15qAJGXrKFgcEMJog1SSbDYTT/HQlErG8ddKmdYiTDxi9oATC4HvZ8jmsum4tqSt+1BeTKL+Ih0d9P48z2Px4sXs3Lkz3Yn5fJ6zzz479TFe73dfL7xMPlMpAIkJi6KI0aNHM23atEH2P2kysdYi4zb2+oYGjj3mGII4pEymm4VheMBgzMoNkyR+hBDouCQfRvFwCAbG1QgpY+LpaPgEQBtDGDrnJ9lVQrpdr7V1uP0Y5CgrqNaiSKOjKCaEFAex08nkqwrNUDF4cf+H0NzczPjx42kZ1RInkwb3GiZ29amnnhq0E8844wxGjhxJEAQHFYL6+nomTpxIa2trSvCw/9HY2Ehra+sgJzGx9UEQMGHCBJqbm9MIwVrLeeedx7XXXnvASNf5C+aDgLq62vi84xg/fnw6Qczu538leYhSuezsvx2g6x1oSQcv7r/UmorewGGYGyjSwY4KE1OiJFSx2rhOoUxGud71WF0G2qBiuvh0rF0FB+8bJSoqhSH57ze/+U2EEKxcuZJL/uFD8ZAKZ38RDmodRRFLlizh/PPPT7XA5MmTWbhwIXfddddAwaXity+//HIuvfRSdu3axUUXXZTu9Eq2r6uuuorLL7+chvqGQe3lSZYyYS6tHEBdaVIqf2vatOkIITjhhBP4yle/RhC655nL5dLr0tYghUIpL000KaWIwiDtA5RSxGnuDEJYgjCMhWC4ewNxtPRWSwKr8XJgQrBRnHkiyeELhBIOeCFAhxoTGWTko6Sfsnil7VQH616wgLEoMTg8UkqlYWBnVyfdfb14OdcCVqkrCoUCTzzxBN3d3engKYDTTjuNP/7xjwgh0h7CyiQPwLq1a9m7ezcjGpvIxe1lyecORiHrex5BqUxNVTWnn3b6oM/v2bOH5559FqPdYIpZR85O35s9ZzbjJ05k/SsbaGhseF3lHAQRIIlEBJ7BRxBGztQqKTHWJb9kxqngjJ9ByZjTewjVgCELgDYQhgbhOX2QEQpps0hRINQGE0Z4GR9P+IhIkxEBXtZHZavx/X309nayfv36tNijtXbevlJpWJUifD1FT08P69etc2PqcXzCiXp9ePHDjnu3u5s1a9YMyu1HUcT27du54447OPnkk9PO4cbGRhobG+nr6+PFF1+kuro63W1JOfi+e+8jDN3ImxdXvejy+XExKCFjTiDfUggeevBBXn11E6NHt1AulVi3bh1RFJHP57n99tv5/n/+JwI4/vjj+ca1/5LkDPE8n7Fjx/Lcc8/x0EMPMWnSpDgnoAY0izQ8+ugDrHrxaZpH1pFTPuWyjzV5Cn4m1gIKYQVRuUQUlMCP0KElCisF4PVNgIibKDPLly9/YuHChce4XmWUW/QIJT3+uOxmvn3Xx8nKGiwBUlgyUS3Bvgx7XrWU+nQKHEnm3RbqMkg0xX2a/t0KafOoeAZwOmM3jFxTKS50sYn/ED8EBy8TSE8RJU5ObHMTNZv0+Fd66zbNQajUgUrIoSpj9P3bw6MgjB1e58N4fkxtE9swraO4xO20VLFUIpvLOm0V+0UJu2kYhmATn8iV0rUxMcWLTJ1EKWVavUvMhBQO5NHb3YtSPlUNHqOn59Cynz3bu51WVR5Y5/mrakvLlGpkbR/CC+ktdfPBd3yWj517vXt/QNMaQK5du/bVmTNnHg10DUkDRNrQ3weFegnCQ5Q8iu15NjzTjd/XQGNdU2rnpBR0lUrs2NaLEoKGupE01uXjmfdRmuwpFosIBHU1NXi+77CGQqYhWXV1dcru1dvXR6GqkC5oTU0N/f39lEqldJZvpYMppaSrqwvP81zMrTXFYjEVlKqqKvy4nN3f3x9nK50PUVNdg+/7qYZK7H0yXCKx01K6cDUIAoy1hIELEStNhcT5IL29vWhjqCpUIT1JpDV9/f00NDSkgyV7e3spFApkMhnCKKS/t8ioUeMdJV73PtY/u4+s7yFLNVRVV+N5GTceRkja23cSBT20HpXFEsZzvYdzeLS1RBrCUGN1SCYssG+bRnfV88Uvf4n3vvddRFrj+x6ZbJbH//IEl370Y1x99ee48G//FmMjPD+b1tb37dvHRz/6UaZOmcpXv/oVPKUQ8VCGZUuX8S/f/Ca33Px9Ro5qYcvmV7n8k1dww403cMQRRxAEAVVVVdx9991ceeWVfPazn+XSSy9NOXuShbr22muprq7msssuw1rL97//fb7//e8za9YsfvSjH1FXV0dbWxv/+I//SEdHB55ShDrg69/4OscddzxBucwnP/lJnn/++XQM7Q9/+EOOmD6NcrFELp/j1ltv48Ybb6Cutg4Thnz+ms/znve8J2UjV1JSLBa5+OKLKRWL/Oxnt1LfUM/La9bwhS98gVtuuYWWlpb0Oq6//nqOPPJIurq62LdvL+NbxyCkYuu2bXzuM59hzZq1zD3qKP7rR/+Fn8k6rEQk+OTln+WJl+9kTH/eNYjuxzP4VwuA0UAAut/GmSaPsATZjODYt82neZRrX967dy9BEDC2dTQjRjVxzPFvY2SLmwLS0bEvHbjQ3NzMuHHjmDV7FuPirFpXV5cDlFiD8hQtY8bQ2NhIOSghpGDUqFFpmNTV1cX48eNTzmCA0aNHp2q9u7ubyZMns2bNmtRxPPbYY/nud7/Lcccdx9SpUwF45umn2bVjJ1VVVY7YWgiaR46keaQ7TzaXw2AJdUTjiCZGjxmd/h7ACYtO4OZbqgh1RC6fY9GiRYwcOfAsSuUy+UKB8RMnsH7desaNbyWXyzFq3z6UUoyJ7zHRWs3NzYwYMYIRI0bQ0tJCLpdFKY+RI0czaco0nl/5IjNmzqK5ZRQZP5Nex4JjZvKXZQrVX8CrCSmV46akYesLsC7XH5Yt5bJFR9ahfDCU45CwVCxx5ZVXctppp3HppR+nWCoRBGHKpHnllZ/i4YcfHsTHH0WRc/LiHXrqqadyzTXXYIwhDJPvhimxQ6KyL7nkEi6//HKy2SzXXnstF110UZrt2759OxdeeCHf+9732LBhA319jrN4xowZjBo1imOPPTb1C554/IkDyKIHzhuk4/GSIdE3/+AHKXlEMuF05MiRhHECJ0n69Pf3c8UVV3D22Wfzzne+k6VPLU2pbJLvV97T/v/t7e3lIx/5CE89tTTFQYRhSHV1NYsfWsyf7v/ToM8vPOZosn6Bjt39lPo0pR6IykPLAwwtERQJyv2gI4XREEaugU3ESJ9E0xSLRXp7e1MmrcTB8jwvJlEopdJe4YWms3V37dqVDlXavzJY+edisUhPTw9a65S+pZJHePfu3fT19bF582Y2btyIEILRo0ezaNEiZsyY4Sjje/t4+eWX8f3B5FWVMwP2r13MmD59UHWxubmZCRMmEMXl4+R+Eyrb7du309bWNgi6frB7OtgrIaGsRD0lwjB27NhB55s5azYtLePp3FMm6vexAejh1ABRoAlLYI1HFApKxRCnMRXZbDZl6Pz2t7/N4sWLueiii9LFrkzTvh6lm+d5+L5/yExc8l3f9/nJT37CbbfdllLBJGNlKxFB2WyW3jjkS6KAiy++mLFjxwLwysZXeOWVV8hksq/LEpZorJqaGubOnTsoNZxM/dh/8mipVOLoo4/m17/+Nb/97W/5/Oc/f8g076EO3/cPEMIgCBg3blxFytlRx48cOZJJE6dT6rGIMIfSAmvkkHwA+YZgwBhxFJUhKBqiIKYxkZYgLLFq1Sq6urro6+tj/PjxTJkyhVNPPfWgo9zfKPNX+Xq9o6GxgaamJlTCtbvf5xOmTqsNL7/0UnodJ510Uoo9XP70M3R2daI89QZoaEkQBDQ2NjJx4sQ0KZUsznHHHUculzugSNTY2Mg73vEOjj32WBYuXHhYnIYHe15SSsrlMgsWLEgxkVKK2OH0mTF9GuV+CPsUphwH88PmAyBAgy4Zwn4o9pWprs2QzXtcf/31nHHGGSm4I8HX7b+QlQ/tUDu8MpN2qAcShiEfvuTDXHzxxZRLZWSCqhsoKLi+QSzZjM/KFSvp7OwcNLzJWsuyZ56JBYiU6q7SXKYj2JQiCAKmT5+eQtES5C646eGjR48epAUSk5GMoNsfoXSwWsdQBEIpxcKFC1MhW7VqVZwphGMWzkGYHD0dEBSdnzZsPoAxgqgEUVkTBRCWBMW+EImip6eX1S+tpq2t7QD0TeXFJyRMhzqCIKC3t/cAjODBjk0bN/LqplcdJFocXLsYa8nmcqzfsJ73v//9fO1rX0srgm3bt/Pii6tel+Qx8TWSXMBJJ52U/vvixYtZt24d4KaZTp06NbXXyf0mCaGDCXXyPA6HqjZBFM2cOTN9Xn/4wx/oisk4588/mnGjR1PsCZBGYCI7lPUf4ujY0BCWwORdPcBan849/VTLZo6cP5PeYi/Tpk0blDRJdkHi0U+fPp36+voDikBaO4zbmDFjOP744ymVSoPGv6Tw5oroYf6CBdTU1NK2fXuKrUvHxZhY/RtXacz4GVasWMGcOXPSYU/PPf88u3btIpfLD5SqY4BB8jtaa2bOnEl/fz87duxgzpw5aabugx/8ILlcjigMkUoxd+5cnnjiiUF9BGPHjj1g8lhyX77vM2fOnFQrHWxaWZJYS94Pw5CWlhbGj5+QlrmvuOIKR1sXRYwcNYppU6ezbMUuZC6HicQw1gJsDD7QzhfAKDxyKOFz4403MnHyxAMcmGRAYjJ188Ybb9zfrsQwMLc7LrvsMi677DKWL1/O1VdfTaGq4EgbqqrSbJ+Ukurqam666Saef+45PvD3f5/2D1TH71dVVw1qikh2ztlnn53CzFasWEEYRhTyYsBUxrvRzfhx1/ytb32LF154gauvvprZsweKOf39/YRRRHOcE1i0aBE/+clPUsetsbGRiy++OL3VbNY5mtXV7hqnT5/Oj3/84/T9xIeovMekmphoEK01R88/mrq62lQ79fb14nk+1dUuE7pwwQKeXLoEUcowxNnRQ+8MElaB8cCESGHIVvn07O7h97//A8cvOj5VgVJK7rn7XrCCO3/3e/r7inHfmgOWKKXo6Ojk1Vc2UeovcfTR82OWMU0mk+Gll16iXCrz2KOPMWrkKLZvbyMMQ5584gm2TZhAuRyQzxd46MEHKZdDfD9DEIQ88sij1NbVsnPnTkIdpd1Kjhm0mvb23Tz55FMEQcDTTz9DNpfBCkM5LOPFnIAKxfLlzxIEIaVSiXw+z4MPPIi1sHz5s/i+zysbNvCd73yHsaPHcPknP0lNTTXbXtuK7/n86pe/5Nxzzo3zAm6iqvI87r77Htq27+Dnt/2SmTNmEEUhQsg0Oln+7HK6O7t5Ztkz7Nu7j77ePop9RVY8txIpFFEY0dvdR+vYVp56cikCuO+++/j1b37LO889l7/5mwsRUhFpSzabo1jsRJghTgJ43WKQjlDK4we/+Daf+OJnaKwD7UgpyMk6+js9dNmk4AwRL7K0knyuQLFUTMEgNiaNJ86P+74fZ9lszAcUs31YyPi+G6cmkocoiaIgzq5LENKp92wGGdfj04KQcJlErQ29vb1UV1XheRmiSMfgCoHnKazQdPd00V8s4ytJfUMDGZUjCh3gImnBMtbi+46sMhmZ6wkVN7OaAdh6RhLEjqAlHoBF0q/nfqNcDlBSoGRlx7FFG4Of8WOVb+OwWA3CECS1C60dXU9SsDImQmCwIgcSMnlNb7Sbj3/8cv7l8/+x/2zjwysGJTc3bvQE3nHiImqrCxjtJlX7ooAnqrFxX8DAAzMoofA9P0aoRi7Xj4qHSpmBfjpE7APIipjTphW4RGyIx9BIoZwAGYPRJvUfhJApXM0YTRhGlEpFyqUyuXyefK6Q5iHcQ9aUyiX6i/1p+1kmkyWfL+Apb1CFMO0hlCIGxjisgonxgDLubBaeiAm0EsykjOccxc8xRTCZGEcp084iB7Rxi59UVK11gzjc40pYSEzMBuL+nsn4RFGIGyMniYzBywj2de9gysRpaYX2TZuABLDxztPP552nn89bx/97hzw0Zagdsg/wZufrvHX8//YYSuLJG64feuv4f1RDvPUI3hKAt47/xYdXoebjVA/6zY5Ue+v4//vDSCmtlDJNE3laaxEvfhWg9u3bpw6XYOGt4/+NQ2ut4nR87f5RgN62bduD7e3t20ulkn7LNPzP1QCe5ykp5ZZZs2aVX3755QFH/61n8780VKyI9d/a9f+7cgQG4P8D1H2Fvg49cVYAAAAASUVORK5CYII=" alt="Perebas" id="hdr-logo">
        <div>
          <h1 id="hdr-title">PEREBAS SOCIETY LAGUNA</h1>
          <p id="hdr-sub">Dashboard de Scouts — 2024 · 2025 · 2026 · 2027</p>
        </div>
      </div>
      <div id="hdr-meta">
        <div class="leg-wrap">
          <button class="leg-btn">📋 Legenda ▾</button>
          <div class="leg-panel">
            <p style="font-size:.72rem;font-weight:800;color:var(--grass);margin-bottom:.5rem;padding-bottom:.4rem;border-bottom:1px solid var(--border)">📋 Legenda — Scouts Perebas Society Laguna</p>
            <table class="leg-table">
              <thead><tr><th>Scout</th><th>Descrição</th><th style="text-align:center">Pts</th><th>Observação</th></tr></thead>
              <tbody>
                <tr><td class="leg-cod">G</td><td>Gols</td><td class="leg-pts">—</td><td class="leg-obs">Não soma para melhor jogador</td></tr>
                <tr><td class="leg-cod">AS</td><td>Assistência</td><td class="leg-pts">—</td><td class="leg-obs">Não soma para melhor jogador</td></tr>
                <tr><td class="leg-cod">G+AS</td><td>Gols + Assistências</td><td class="leg-pts">—</td><td class="leg-obs">Critério para melhor atacante</td></tr>
                <tr><td class="leg-cod">V</td><td>Vitória</td><td class="leg-pts leg-pts-pos">+4</td><td class="leg-obs"></td></tr>
                <tr><td class="leg-cod">E</td><td>Empate</td><td class="leg-pts leg-pts-pos">+2</td><td class="leg-obs"></td></tr>
                <tr><td class="leg-cod">D</td><td>Derrota</td><td class="leg-pts leg-pts-pos">+1</td><td class="leg-obs"></td></tr>
                <tr><td class="leg-cod">ZMV</td><td>Zaga menos vazada</td><td class="leg-pts leg-pts-pos">+1</td><td class="leg-obs"></td></tr>
                <tr><td class="leg-cod">7h15</td><td>Chegar antes das 7h15</td><td class="leg-pts leg-pts-pos">+1</td><td class="leg-obs"></td></tr>
                <tr><td class="leg-cod">PJ</td><td>Partidas Jogadas</td><td class="leg-pts">—</td><td class="leg-obs">Não soma para melhor jogador</td></tr>
                <tr><td class="leg-cod">PG</td><td>Partidas Ganhas</td><td class="leg-pts">—</td><td class="leg-obs">Não soma para melhor jogador</td></tr>
                <tr><td class="leg-cod">%</td><td>Aproveitamento</td><td class="leg-pts">—</td><td class="leg-obs">Não soma; frequência é caráter decisivo</td></tr>
                <tr><td class="leg-cod">MEN</td><td>Marcou e não foi</td><td class="leg-pts leg-pts-neg">−3</td><td class="leg-obs">Deverá avisar até 23h59 do dia anterior</td></tr>
                <tr><td class="leg-cod">CAM</td><td>Cartão Amarelo</td><td class="leg-pts leg-pts-neg">−1</td><td class="leg-obs"></td></tr>
                <tr><td class="leg-cod">CAZ</td><td>Cartão Azul</td><td class="leg-pts leg-pts-neg">−2</td><td class="leg-obs"></td></tr>
                <tr><td class="leg-cod">CAV</td><td>Cartão Vermelho</td><td class="leg-pts leg-pts-neg">−3</td><td class="leg-obs"></td></tr>
              </tbody>
            </table>
          </div>
        </div>
        <div class="upd-badge" id="updBadge" style="display: inline-flex;">🕐 <span id="updDate">08/12/2026 20:17</span></div>
      </div>
      <button class="btn bg2" onclick="toggleTheme()" id="themeBtn" style="margin-left:auto">🌙</button>
    </div>
    <!-- LINHA 2: Controles de filtro e ações -->
    <div id="hdr-controls">
      <!-- Filtros -->
      <div id="hdr-filters">
        <div id="anoDropdown" style="position:relative">
          <button id="anoBtnLabel" onclick="toggleAnoDropdown(event)" class="btn bg2" style="width:100%;justify-content:space-between;gap:4px">
            <span id="anoLabel">📅 Todos os anos</span><span style="font-size:.6rem;opacity:.7">▼</span>
          </button>
          <div id="anoPanel" style="display:none;position:absolute;top:calc(100% + 4px);left:0;z-index:400;background:var(--surf);border:1px solid var(--border);border-radius:10px;padding:.5rem;min-width:160px;box-shadow:0 8px 24px #0006">
            <div id="anoList" style="display:flex;flex-direction:column;gap:3px">
    <label class="ano-check-item">
      <input type="checkbox" value="2024" checked="" onchange="onAnoChange()">
      <span>2024</span>
    </label>
  
    <label class="ano-check-item">
      <input type="checkbox" value="2025" checked="" onchange="onAnoChange()">
      <span>2025</span>
    </label>
  
    <label class="ano-check-item">
      <input type="checkbox" value="2026" checked="" onchange="onAnoChange()">
      <span>2026</span>
    </label>
  </div>
            <div style="border-top:1px solid var(--border);margin-top:.4rem;padding-top:.4rem;display:flex;gap:.3rem">
              <button onclick="setAllAnos(true)" class="btn bg2" style="font-size:.68rem;padding:3px 8px;flex:1">Todos</button>
              <button onclick="setAllAnos(false)" class="btn bg2" style="font-size:.68rem;padding:3px 8px;flex:1">Nenhum</button>
            </div>
          </div>
        </div>
        <select id="fJog" onchange="applyFilters()" style="width:100%"><option value="">👤 Todos os jogadores</option><option>Alberlan</option><option>Aldo</option><option>Bruno Marcel</option><option>Carluxo</option><option>Chico Gol</option><option>David Pereira</option><option>Denilson</option><option>Diogo Leão</option><option>Dênio</option><option>Eduardo</option><option>Elvis</option><option>Emanuel</option><option>Floriano</option><option>Flávio Augusto</option><option>Gabriel Neves</option><option>Geromel</option><option>Goleiro - Alan</option><option>Goleiro - Berg</option><option>Goleiro - Bruno</option><option>Goleiro - Douglas Irmão Ricardo</option><option>Goleiro - Muralha</option><option>Goleiro - Nubank</option><option>Goleiro - Wesley</option><option>Goleiro - Zé Cabeleira</option><option>Guedes</option><option>Gutemberg</option><option>Jorge</option><option>José Augusto - Guto</option><option>Jubrant</option><option>Juliano</option><option>Júnior</option><option>Leandro Miranda</option><option>Leandro Sampaio</option><option>Leilton</option><option>Leudes</option><option>MM</option><option>Marcelo</option><option>Marcos Correia</option><option>Marcos SR</option><option>Mauricinho</option><option>Nestor</option><option>Netinho</option><option>Neto</option><option>Pedro</option><option>Reims</option><option>Ronaldo</option><option>Régis</option><option>Sodré</option><option>Sérgio Ludmer</option><option>Theo</option><option>Ugo</option><option>Vagner Paes</option><option>Victor Uchôa</option><option>Vinicius</option><option>Wagner Melo</option><option>Álvaro</option></select><select id="fPago" onchange="applyFilters()" style="width:100%" disabled title="Importe a planilha com a coluna $ para habilitar este filtro"><option value="">$ Situação: sem dados</option></select>
      </div>
      <!-- Ações -->
      <div id="hdr-actions">
        <button class="btn" id="jgContaBtn" data-jg="conta" style="background:#1B4E8C;color:#fff;font-weight:700;border:none" title="Entrar no sistema">👤 Entrar</button>
        
        <input type="file" id="importFileInput" accept=".csv,.xlsx,.xls" style="display:none" onchange="importCSV(this)">
        <button class="btn" style="background:#7c3aed;color:#fff;font-weight:700;border:none;position:relative" onclick="openPrintMenu(event)" id="printBtn" title="Imprimir Relatório em PDF">🖨️ Imprimir Relatório ▾</button>
      </div>
    </div>
  </header>
  <div id="kpiGrid" style="display:grid;grid-template-columns:repeat(auto-fit,minmax(130px,1fr));gap:.75rem;margin-bottom:1.1rem"><div class="kpi"><div style="display:flex;align-items:flex-start;justify-content:space-between;gap:3px"><span style="font-size:1.3rem">🏆</span><span class="badge" style="background:#f59e0b22;color:#f59e0b">1049 pts</span></div><p class="kpi-lbl" style="margin-top:5px">Líder</p><p class="kpi-name" style="color:#f59e0b">Elvis</p></div><div class="kpi"><div style="display:flex;align-items:flex-start;justify-content:space-between;gap:3px"><span style="font-size:1.3rem">⚽</span><span class="badge" style="background:#5aa81a22;color:#5aa81a">240 gols</span></div><p class="kpi-lbl" style="margin-top:5px">Artilheiro</p><p class="kpi-name" style="color:#5aa81a">Elvis</p></div><div class="kpi"><div style="display:flex;align-items:flex-start;justify-content:space-between;gap:3px"><span style="font-size:1.3rem">🎯</span><span class="badge" style="background:#60a5fa22;color:#60a5fa">168 assists</span></div><p class="kpi-lbl" style="margin-top:5px">Assistências</p><p class="kpi-name" style="color:#60a5fa">Elvis</p></div><div class="kpi"><div style="display:flex;align-items:flex-start;justify-content:space-between;gap:3px"><span style="font-size:1.3rem">🔥</span><span class="badge" style="background:#f9731622;color:#f97316">408 partic.</span></div><p class="kpi-lbl" style="margin-top:5px">Melhor G+AS</p><p class="kpi-name" style="color:#f97316">Elvis</p></div><div class="kpi"><div style="display:flex;align-items:flex-start;justify-content:space-between;gap:3px"><span style="font-size:1.3rem">🛡️</span><span class="badge" style="background:#22d3ee22;color:#22d3ee">76 jogos</span></div><p class="kpi-lbl" style="margin-top:5px">Melhor ZMV</p><p class="kpi-name" style="color:#22d3ee">Geromel</p></div><div class="kpi"><div style="display:flex;align-items:flex-start;justify-content:space-between;gap:3px"><span style="font-size:1.3rem">📈</span><span class="badge" style="background:#a855f722;color:#a855f7">64%</span></div><p class="kpi-lbl" style="margin-top:5px">Aproveitamento</p><p class="kpi-name" style="color:#a855f7">Geromel</p></div><div class="kpi"><div style="display:flex;align-items:flex-start;justify-content:space-between;gap:3px"><span style="font-size:1.3rem">⭐</span><span class="badge" style="background:#ec489922;color:#ec4899">0.62/j</span></div><p class="kpi-lbl" style="margin-top:5px">Gols/Jogo</p><p class="kpi-name" style="color:#ec4899">Elvis</p></div><div class="kpi"><div style="display:flex;align-items:flex-start;justify-content:space-between;gap:3px"><span style="font-size:1.3rem">👏</span><span class="badge" style="background:#14b8a622;color:#14b8a6">76 pts</span></div><p class="kpi-lbl" style="margin-top:5px">Presença</p><p class="kpi-name" style="color:#14b8a6">Jubrant</p></div><div class="kpi"><div style="display:flex;align-items:flex-start;justify-content:space-between;gap:3px"><span style="font-size:1.3rem">🤝</span><span class="badge" style="background:#84cc1622;color:#84cc16">Zero</span></div><p class="kpi-lbl" style="margin-top:5px">Fair Play</p><p class="kpi-name" style="color:#84cc16">Neto</p></div><div class="kpi"><div style="display:flex;align-items:flex-start;justify-content:space-between;gap:3px"><span style="font-size:1.3rem">🎖️</span><span class="badge" style="background:#f59e0b22;color:#f59e0b">IEG 79</span></div><p class="kpi-lbl" style="margin-top:5px">MVP / IEG</p><p class="kpi-name" style="color:#f59e0b">Elvis</p></div></div>
  <div style="display:flex;gap:.35rem;flex-wrap:wrap;margin-bottom:1rem;background:var(--surf);border:1px solid var(--border);border-radius:10px;padding:.4rem .55rem;overflow-x:auto;-webkit-overflow-scrolling:touch">
    <button class="tab-btn active" onclick="switchTab('overview',this)">📊 Visão Geral</button>
    <button class="tab-btn" onclick="switchTab('attack',this)">⚽ Ataque</button>
    <button class="tab-btn" onclick="switchTab('defense',this)">🛡️ Defesa</button>
    <button class="tab-btn" onclick="switchTab('discipline',this)">🟨 Disciplina</button>
    <button class="tab-btn" onclick="switchTab('evolution',this)">📈 Evolução</button>
    <button class="tab-btn" onclick="switchTab('profile',this)">👤 Análise de Desempenho</button>
    <button class="tab-btn" onclick="switchTab('table',this)">📋 Tabela</button>
    <button class="tab-btn" onclick="switchTab('selecao',this)">🏆 Seleção</button>
    <button class="tab-btn" onclick="switchTab('jogos',this)">🗓️ Jogos do ano</button>
  </div>
  <div id="poverview" class="panel active" style="display:grid;gap:1.1rem">
    <div id="ov-row1" style="display:grid;grid-template-columns:repeat(auto-fit,minmax(330px,1fr));gap:1.1rem">
      <div class="card" style="padding:1.1rem"><div class="cf"><p class="sec">🏆 Ranking de Pontuação</p><div class="cf-right"><div class="info-wrap"><button class="info-btn" tabindex="0">!</button><div class="info-tip"><strong>Ranking de Pontuação</strong><p>Soma total de pontos acumulados por jogador no(s) ano(s) selecionado(s).</p><p><b>Fórmula:</b> Vitória × 4 + Empate × 2 + Derrota × 1 + Gols × 2 + Assist. × 1 + Presença 7h15 × 1 − Cartão Amarelo × 1 − Cartão Azul × 2 − Cartão Vermelho × 2 − Menção × 1.</p><p>Quanto maior, melhor. Jogadores com mais temporadas acumulam mais pontos quando o filtro abrange múltiplos anos.</p><p></p></div></div><span class="cf-label">Top</span><div class="tn-group" id="tnRanking"><button class="tn" data-key="Ranking" data-n="5" onclick="setTop('Ranking',5,this)">5</button><button class="tn" data-key="Ranking" data-n="8" onclick="setTop('Ranking',8,this)">8</button><button class="tn on" data-key="Ranking" data-n="10" onclick="setTop('Ranking',10,this)">10</button><button class="tn" data-key="Ranking" data-n="15" onclick="setTop('Ranking',15,this)">15</button><button class="tn" data-key="Ranking" data-n="20" onclick="setTop('Ranking',20,this)">20</button><button class="tn" data-key="Ranking" data-n="0" onclick="setTop('Ranking',0,this)">Todos</button></div></div></div><div style="position:relative;height:400px"><canvas id="cRanking" style="box-sizing: border-box; display: block; height: 400px; width: 738px;" width="738" height="400"></canvas></div></div>
      <div class="card" style="padding:1.1rem"><div class="cf"><p class="sec">📉 Aproveitamento (%)</p><div class="cf-right"><div class="info-wrap"><button class="info-btn" tabindex="0">!</button><div class="info-tip"><strong>Aproveitamento (%)</strong><p>Mede o rendimento com base nos pontos de resultado obtidos.</p><p><b>Fórmula:</b> (V×4 + E×2 + D×1) ÷ (PJ×4) × 100.</p><p>O divisor PJ×4 representa o máximo possível (ganhar todas). Cor: 🟢 ≥ 75% · 🟡 ≥ 55% · 🔴 &lt;55%. Filtro: ≥ 50% de presença no ano.</p><p></p></div></div><span class="cf-label">Top</span><div class="tn-group" id="tnAprov"><button class="tn" data-key="Aprov" data-n="5" onclick="setTop('Aprov',5,this)">5</button><button class="tn" data-key="Aprov" data-n="8" onclick="setTop('Aprov',8,this)">8</button><button class="tn on" data-key="Aprov" data-n="10" onclick="setTop('Aprov',10,this)">10</button><button class="tn" data-key="Aprov" data-n="15" onclick="setTop('Aprov',15,this)">15</button><button class="tn" data-key="Aprov" data-n="20" onclick="setTop('Aprov',20,this)">20</button><button class="tn" data-key="Aprov" data-n="0" onclick="setTop('Aprov',0,this)">Todos</button></div></div></div><div style="position:relative;height:400px"><canvas id="cAprov" style="box-sizing: border-box; display: block; height: 400px; width: 738px;" width="738" height="400"></canvas></div></div>
    </div>
    <div id="ov-row2" style="display:grid;grid-template-columns:repeat(auto-fit,minmax(330px,1fr));gap:1.1rem">
      <div class="card" style="padding:1.1rem"><div class="cf"><p class="sec">📊 Origem dos Pontos</p><div class="cf-right"><div class="info-wrap"><button class="info-btn" tabindex="0">!</button><div class="info-tip"><strong>Origem dos Pontos</strong><p>Decomposição da pontuação de cada jogador em suas origens positivas e negativas.</p><p><b>Positivo:</b> Vitórias (V×4), Empates (E×2), Derrotas (D×1), Presença 7h15, Gols (valor bruto ×2).</p><p><b>Negativo (barra à esquerda):</b> Punições = CAM×1 + CAZ×2 + CAV×3 + MEN×2 (2024 e 2025) ou MEN×3 (2026 em diante).</p><p></p></div></div><span class="cf-label">Top</span><div class="tn-group" id="tnDist"><button class="tn" data-key="Dist" data-n="5" onclick="setTop('Dist',5,this)">5</button><button class="tn" data-key="Dist" data-n="8" onclick="setTop('Dist',8,this)">8</button><button class="tn on" data-key="Dist" data-n="10" onclick="setTop('Dist',10,this)">10</button><button class="tn" data-key="Dist" data-n="15" onclick="setTop('Dist',15,this)">15</button><button class="tn" data-key="Dist" data-n="20" onclick="setTop('Dist',20,this)">20</button><button class="tn" data-key="Dist" data-n="0" onclick="setTop('Dist',0,this)">Todos</button></div></div></div><div style="position:relative;height:500px"><canvas id="cDist" style="box-sizing: border-box; display: block; height: 500px; width: 1530px;" width="1530" height="500"></canvas></div></div>
    </div>
    <div id="ov-row3" style="display:grid;grid-template-columns:repeat(auto-fit,minmax(330px,1fr));gap:1.1rem">
      <div class="card" style="padding:1.1rem"><div class="cf"><p class="sec">⭐ Índice de Eficiência (IEG)</p><div class="cf-right"><div class="info-wrap"><button class="info-btn" tabindex="0">!</button><div class="info-tip"><strong>IEG — Índice de Eficiência Geral</strong><p>Nota de 0 a 100 que combina múltiplos aspectos do desempenho.</p><p><b>Fórmula:</b> (Pontos/Máx × 30%) + (G+AS/Máx × 20%) + (Aprov/100 × 20%) + (ZMV/Máx × 10%) + (1 − Punição/Máx × 10%) + (7h15/Máx × 10%).</p><p>Funciona como um MVP ponderado que equilibra ataque, defesa, presença e disciplina.</p><p></p></div></div><span class="cf-label">Top</span><div class="tn-group" id="tnIEG"><button class="tn" data-key="IEG" data-n="5" onclick="setTop('IEG',5,this)">5</button><button class="tn" data-key="IEG" data-n="8" onclick="setTop('IEG',8,this)">8</button><button class="tn on" data-key="IEG" data-n="10" onclick="setTop('IEG',10,this)">10</button><button class="tn" data-key="IEG" data-n="15" onclick="setTop('IEG',15,this)">15</button><button class="tn" data-key="IEG" data-n="20" onclick="setTop('IEG',20,this)">20</button><button class="tn" data-key="IEG" data-n="0" onclick="setTop('IEG',0,this)">Todos</button></div></div></div><div id="iegList" style="display:flex;flex-direction:column;gap:.55rem"><div class="row-item"><div class="rb r1">1</div><span style="font-size:.8rem;font-weight:700;flex:1">Elvis</span><span style="font-size:.73rem;font-weight:800;color:var(--grass)">79/100</span><div class="pbar"><div class="pfill" style="width:79%"></div></div></div><div class="row-item"><div class="rb r2">2</div><span style="font-size:.8rem;font-weight:700;flex:1">Bruno Marcel</span><span style="font-size:.73rem;font-weight:800;color:var(--grass)">70/100</span><div class="pbar"><div class="pfill" style="width:70%"></div></div></div><div class="row-item"><div class="rb r3">3</div><span style="font-size:.8rem;font-weight:700;flex:1">Theo</span><span style="font-size:.73rem;font-weight:800;color:var(--grass)">68/100</span><div class="pbar"><div class="pfill" style="width:68%"></div></div></div><div class="row-item"><div class="rb rn">4</div><span style="font-size:.8rem;font-weight:700;flex:1">Jubrant</span><span style="font-size:.73rem;font-weight:800;color:var(--grass)">67/100</span><div class="pbar"><div class="pfill" style="width:67%"></div></div></div><div class="row-item"><div class="rb rn">5</div><span style="font-size:.8rem;font-weight:700;flex:1">Geromel</span><span style="font-size:.73rem;font-weight:800;color:var(--grass)">61/100</span><div class="pbar"><div class="pfill" style="width:61%"></div></div></div><div class="row-item"><div class="rb rn">6</div><span style="font-size:.8rem;font-weight:700;flex:1">Chico Gol</span><span style="font-size:.73rem;font-weight:800;color:var(--grass)">61/100</span><div class="pbar"><div class="pfill" style="width:61%"></div></div></div><div class="row-item"><div class="rb rn">7</div><span style="font-size:.8rem;font-weight:700;flex:1">Nestor</span><span style="font-size:.73rem;font-weight:800;color:var(--grass)">51/100</span><div class="pbar"><div class="pfill" style="width:51%"></div></div></div><div class="row-item"><div class="rb rn">8</div><span style="font-size:.8rem;font-weight:700;flex:1">MM</span><span style="font-size:.73rem;font-weight:800;color:var(--grass)">47/100</span><div class="pbar"><div class="pfill" style="width:47%"></div></div></div><div class="row-item"><div class="rb rn">9</div><span style="font-size:.8rem;font-weight:700;flex:1">Eduardo</span><span style="font-size:.73rem;font-weight:800;color:var(--grass)">46/100</span><div class="pbar"><div class="pfill" style="width:46%"></div></div></div><div class="row-item"><div class="rb rn">10</div><span style="font-size:.8rem;font-weight:700;flex:1">Marcos SR</span><span style="font-size:.73rem;font-weight:800;color:var(--grass)">43/100</span><div class="pbar"><div class="pfill" style="width:43%"></div></div></div></div></div>
    </div>
  </div>
  <div id="pattack" class="panel" style="display:flex;flex-direction:column;gap:1.1rem">
    <div id="at-row1" style="display:grid;grid-template-columns:repeat(auto-fit,minmax(330px,1fr));gap:1.1rem">
      <div class="card" style="padding:1.1rem"><div class="cf"><p class="sec">⚽ Participação Ofensiva (G+AS)</p><div class="cf-right"><div class="info-wrap"><button class="info-btn" tabindex="0">!</button><div class="info-tip"><strong>Participação Ofensiva — G+AS</strong><p>Gols + Assistências acumulados no(s) período(s) selecionado(s).</p><p>A barra empilhada mostra a proporção entre gols (verde) e assistências (azul). Jogadores com barras maiores têm maior participação direta em gols.</p><p></p></div></div><span class="cf-label">Top</span><div class="tn-group" id="tnOff"><button class="tn" data-key="Off" data-n="5" onclick="setTop('Off',5,this)">5</button><button class="tn" data-key="Off" data-n="8" onclick="setTop('Off',8,this)">8</button><button class="tn on" data-key="Off" data-n="10" onclick="setTop('Off',10,this)">10</button><button class="tn" data-key="Off" data-n="15" onclick="setTop('Off',15,this)">15</button><button class="tn" data-key="Off" data-n="20" onclick="setTop('Off',20,this)">20</button><button class="tn" data-key="Off" data-n="0" onclick="setTop('Off',0,this)">Todos</button></div></div></div><div style="position:relative;height:500px"><canvas id="cOff" style="box-sizing: border-box; display: block; height: 500px; width: 738px;" width="738" height="500"></canvas></div></div>
      <div class="card" style="padding:1.1rem"><div class="cf"><p class="sec">🎯 Eficiência Ofensiva (G+AS/Jogo)</p><div class="cf-right"><div class="info-wrap"><button class="info-btn" tabindex="0">!</button><div class="info-tip"><strong>Eficiência Ofensiva — G+AS por Jogo</strong><p>Participações ofensivas (gols + assist.) divididas pelo nº de partidas jogadas.</p><p><b>Fórmula:</b> (G + AS) ÷ PJ.</p><p>Filtro mínimo de 3 jogos. Mede a consistência ofensiva independente do volume de jogos.</p><p></p></div></div><span class="cf-label">Top</span><div class="tn-group" id="tnEff"><button class="tn" data-key="Eff" data-n="5" onclick="setTop('Eff',5,this)">5</button><button class="tn" data-key="Eff" data-n="8" onclick="setTop('Eff',8,this)">8</button><button class="tn on" data-key="Eff" data-n="10" onclick="setTop('Eff',10,this)">10</button><button class="tn" data-key="Eff" data-n="15" onclick="setTop('Eff',15,this)">15</button><button class="tn" data-key="Eff" data-n="20" onclick="setTop('Eff',20,this)">20</button><button class="tn" data-key="Eff" data-n="0" onclick="setTop('Eff',0,this)">Todos</button></div></div></div><div style="position:relative;height:500px"><canvas id="cEff" style="box-sizing: border-box; display: block; height: 500px; width: 738px;" width="738" height="500"></canvas></div></div>
    </div>
    <div class="card" style="padding:1.1rem"><div class="cf"><p class="sec">📈 Artilharia por Ano</p><div class="cf-right"><div class="info-wrap"><button class="info-btn" tabindex="0">!</button><div class="info-tip"><strong>Artilharia por Ano</strong><p>Gols marcados por jogador em cada temporada, agrupados lado a lado para facilitar a comparação de evolução.</p><p>Cada cor representa um ano diferente. Útil para identificar picos de artilharia e queda de produção ao longo das temporadas.</p><p></p></div></div><span class="cf-label">Top</span><div class="tn-group" id="tnGoalYear"><button class="tn" data-key="GoalYear" data-n="5" onclick="setTop('GoalYear',5,this)">5</button><button class="tn" data-key="GoalYear" data-n="8" onclick="setTop('GoalYear',8,this)">8</button><button class="tn on" data-key="GoalYear" data-n="10" onclick="setTop('GoalYear',10,this)">10</button><button class="tn" data-key="GoalYear" data-n="15" onclick="setTop('GoalYear',15,this)">15</button><button class="tn" data-key="GoalYear" data-n="20" onclick="setTop('GoalYear',20,this)">20</button><button class="tn" data-key="GoalYear" data-n="0" onclick="setTop('GoalYear',0,this)">Todos</button></div></div></div><div style="position:relative;height:330px"><canvas id="cGoalYear" style="box-sizing: border-box; display: block; height: 330px; width: 1530px;" width="1530" height="330"></canvas></div></div>
  </div>
  <div id="pdefense" class="panel" style="display:flex;flex-direction:column;gap:1.1rem">
    <div id="df-row1" style="display:grid;grid-template-columns:repeat(auto-fit,minmax(330px,1fr));gap:1.1rem">
      <div class="card" style="padding:1.1rem"><div class="cf"><p class="sec">🛡️ Ranking ZMV</p><div class="cf-right"><div class="info-wrap"><button class="info-btn" tabindex="0">!</button><div class="info-tip"><strong>Ranking ZMV — Zero, Muro, Venceu</strong><p>Número de jogos em que o time do jogador não sofreu gols e saiu vitorioso.</p><p>É um indicador defensivo coletivo atribuído individualmente. Jogadores que jogam em equipes mais sólidas defensivamente tendem a acumular mais ZMV.</p><p></p></div></div><span class="cf-label">Top</span><div class="tn-group" id="tnZMV"><button class="tn" data-key="ZMV" data-n="5" onclick="setTop('ZMV',5,this)">5</button><button class="tn" data-key="ZMV" data-n="8" onclick="setTop('ZMV',8,this)">8</button><button class="tn on" data-key="ZMV" data-n="10" onclick="setTop('ZMV',10,this)">10</button><button class="tn" data-key="ZMV" data-n="15" onclick="setTop('ZMV',15,this)">15</button><button class="tn" data-key="ZMV" data-n="20" onclick="setTop('ZMV',20,this)">20</button><button class="tn" data-key="ZMV" data-n="0" onclick="setTop('ZMV',0,this)">Todos</button></div></div></div><div style="position:relative;height:460px"><canvas id="cZMV" style="box-sizing: border-box; display: block; height: 460px; width: 738px;" width="738" height="460"></canvas></div></div>
      <div class="card" style="padding:1.1rem"><div class="cf"><p class="sec">📊 Regularidade (Desvio Padrão)</p><div class="cf-right"><div class="info-wrap"><button class="info-btn" tabindex="0">!</button><div class="info-tip"><strong>Regularidade — Desvio Padrão de Pontos</strong><p>Mede a consistência de pontuação entre as temporadas disponíveis.</p><p><b>Fórmula:</b> Desvio padrão (σ) da pontuação anual de cada jogador.</p><p>σ baixo = desempenho consistente entre anos. σ alto = oscilação grande.</p><p>Cor: 🟢 σ &lt; 20 (consistente) · 🟡 σ &lt; 50 · 🔴 σ ≥ 50 (oscilante). Requer ≥ 2 temporadas.</p><p></p></div></div><span class="cf-label">Top</span><div class="tn-group" id="tnReg"><button class="tn" data-key="Reg" data-n="5" onclick="setTop('Reg',5,this)">5</button><button class="tn" data-key="Reg" data-n="8" onclick="setTop('Reg',8,this)">8</button><button class="tn on" data-key="Reg" data-n="10" onclick="setTop('Reg',10,this)">10</button><button class="tn" data-key="Reg" data-n="15" onclick="setTop('Reg',15,this)">15</button><button class="tn" data-key="Reg" data-n="20" onclick="setTop('Reg',20,this)">20</button><button class="tn" data-key="Reg" data-n="0" onclick="setTop('Reg',0,this)">Todos</button></div></div></div><div id="regList" style="display:flex;flex-direction:column;gap:.55rem;max-height:430px;overflow-y:auto"><div class="row-item"><div class="rb r1">1</div><span style="font-size:.79rem;font-weight:700;flex:1">Neto</span><span style="font-size:.7rem;color:var(--muted)">Média 309pts</span><span class="badge" style="background:#5aa81a22;color:#5aa81a">σ 0</span><div class="pbar"><div style="height:100%;border-radius:3px;background:#5aa81a;width:100%"></div></div></div><div class="row-item"><div class="rb r2">2</div><span style="font-size:.79rem;font-weight:700;flex:1">Goleiro - Wesley</span><span style="font-size:.7rem;color:var(--muted)">Média 305pts</span><span class="badge" style="background:#5aa81a22;color:#5aa81a">σ 0</span><div class="pbar"><div style="height:100%;border-radius:3px;background:#5aa81a;width:100%"></div></div></div><div class="row-item"><div class="rb r3">3</div><span style="font-size:.79rem;font-weight:700;flex:1">Goleiro - Muralha</span><span style="font-size:.7rem;color:var(--muted)">Média 247pts</span><span class="badge" style="background:#5aa81a22;color:#5aa81a">σ 0</span><div class="pbar"><div style="height:100%;border-radius:3px;background:#5aa81a;width:100%"></div></div></div><div class="row-item"><div class="rb rn">4</div><span style="font-size:.79rem;font-weight:700;flex:1">Alberlan</span><span style="font-size:.7rem;color:var(--muted)">Média 195pts</span><span class="badge" style="background:#5aa81a22;color:#5aa81a">σ 0</span><div class="pbar"><div style="height:100%;border-radius:3px;background:#5aa81a;width:100%"></div></div></div><div class="row-item"><div class="rb rn">5</div><span style="font-size:.79rem;font-weight:700;flex:1">Ronaldo</span><span style="font-size:.7rem;color:var(--muted)">Média 190pts</span><span class="badge" style="background:#5aa81a22;color:#5aa81a">σ 0</span><div class="pbar"><div style="height:100%;border-radius:3px;background:#5aa81a;width:100%"></div></div></div><div class="row-item"><div class="rb rn">6</div><span style="font-size:.79rem;font-weight:700;flex:1">Leudes</span><span style="font-size:.7rem;color:var(--muted)">Média 178pts</span><span class="badge" style="background:#5aa81a22;color:#5aa81a">σ 0</span><div class="pbar"><div style="height:100%;border-radius:3px;background:#5aa81a;width:100%"></div></div></div><div class="row-item"><div class="rb rn">7</div><span style="font-size:.79rem;font-weight:700;flex:1">Goleiro - Alan</span><span style="font-size:.7rem;color:var(--muted)">Média 158pts</span><span class="badge" style="background:#5aa81a22;color:#5aa81a">σ 0</span><div class="pbar"><div style="height:100%;border-radius:3px;background:#5aa81a;width:100%"></div></div></div><div class="row-item"><div class="rb rn">8</div><span style="font-size:.79rem;font-weight:700;flex:1">Marcos Correia</span><span style="font-size:.7rem;color:var(--muted)">Média 143pts</span><span class="badge" style="background:#5aa81a22;color:#5aa81a">σ 0</span><div class="pbar"><div style="height:100%;border-radius:3px;background:#5aa81a;width:100%"></div></div></div><div class="row-item"><div class="rb rn">9</div><span style="font-size:.79rem;font-weight:700;flex:1">Reims</span><span style="font-size:.7rem;color:var(--muted)">Média 136pts</span><span class="badge" style="background:#5aa81a22;color:#5aa81a">σ 0</span><div class="pbar"><div style="height:100%;border-radius:3px;background:#5aa81a;width:100%"></div></div></div><div class="row-item"><div class="rb rn">10</div><span style="font-size:.79rem;font-weight:700;flex:1">Wagner Melo</span><span style="font-size:.7rem;color:var(--muted)">Média 122pts</span><span class="badge" style="background:#5aa81a22;color:#5aa81a">σ 0</span><div class="pbar"><div style="height:100%;border-radius:3px;background:#5aa81a;width:100%"></div></div></div></div></div>
    </div>
  </div>
  <div id="pdiscipline" class="panel" style="display:flex;flex-direction:column;gap:1.1rem">
    <div id="di-row1" style="display:grid;grid-template-columns:repeat(auto-fit,minmax(330px,1fr));gap:1.1rem">
      <div class="card" style="padding:1.1rem"><div class="cf"><p class="sec">🟨 Cartões por Jogador</p><div class="cf-right"><div class="info-wrap"><button class="info-btn" tabindex="0">!</button><div class="info-tip"><strong>Cartões por Jogador</strong><p>Volume de infrações disciplinares acumuladas, separadas por tipo.</p><p>🟨 Amarelo (−1 pt) · 🔵 Azul (−2 pts) · 🔴 Vermelho (−3 pts) · 🟣 MEN (−2 pts em 2024 e 2025; −3 pts a partir de 2026).</p><p>A barra mostra o total de ocorrências; o impacto em pontos está no gráfico "Impacto das Punições".</p><p></p></div></div><span class="cf-label">Top</span><div class="tn-group" id="tnDisc"><button class="tn" data-key="Disc" data-n="5" onclick="setTop('Disc',5,this)">5</button><button class="tn" data-key="Disc" data-n="8" onclick="setTop('Disc',8,this)">8</button><button class="tn on" data-key="Disc" data-n="10" onclick="setTop('Disc',10,this)">10</button><button class="tn" data-key="Disc" data-n="15" onclick="setTop('Disc',15,this)">15</button><button class="tn" data-key="Disc" data-n="20" onclick="setTop('Disc',20,this)">20</button><button class="tn" data-key="Disc" data-n="0" onclick="setTop('Disc',0,this)">Todos</button></div></div></div><div style="position:relative;height:460px"><canvas id="cDisc" style="box-sizing: border-box; display: block; height: 460px; width: 738px;" width="738" height="460"></canvas></div></div>
      <div class="card" style="padding:1.1rem"><div class="cf"><p class="sec">🚨 Impacto das Punições</p><div class="cf-right"><div class="info-wrap"><button class="info-btn" tabindex="0">!</button><div class="info-tip"><strong>Impacto das Punições — Pontos Perdidos</strong><p>Total de pontos descontados por infrações disciplinares.</p><p><b>Fórmula:</b> CAM×1 + CAZ×2 + CAV×3 + MEN×2 (2024 e 2025) ou MEN×3 (2026 em diante).</p><p>Cor: 🟢 0–3 pts (leve) · 🟡 4–8 pts (moderado) · 🔴 &gt;8 pts (alto impacto).</p><p></p></div></div><span class="cf-label">Top</span><div class="tn-group" id="tnDiscImp"><button class="tn" data-key="DiscImp" data-n="5" onclick="setTop('DiscImp',5,this)">5</button><button class="tn" data-key="DiscImp" data-n="8" onclick="setTop('DiscImp',8,this)">8</button><button class="tn on" data-key="DiscImp" data-n="10" onclick="setTop('DiscImp',10,this)">10</button><button class="tn" data-key="DiscImp" data-n="15" onclick="setTop('DiscImp',15,this)">15</button><button class="tn" data-key="DiscImp" data-n="20" onclick="setTop('DiscImp',20,this)">20</button><button class="tn" data-key="DiscImp" data-n="0" onclick="setTop('DiscImp',0,this)">Todos</button></div></div></div><div style="position:relative;height:460px"><canvas id="cDiscImp" style="box-sizing: border-box; display: block; height: 460px; width: 738px;" width="738" height="460"></canvas></div></div>
    </div>
    <div class="card" style="padding:1.1rem"><div class="cf"><p class="sec">🙃 Gols contra</p><div class="cf-right"><div class="info-wrap"><button class="info-btn" tabindex="0">!</button><div class="info-tip"><strong>Gols contra</strong><p>Quantidade de gols contra por jogador, a partir das partidas lançadas na aba Jogos do ano (2027 em diante).</p><p>Regra do racha: o gol contra não desconta pontos do jogador; tira 1 gol do time dele na partida e soma 1 ao adversário.</p><p></p></div></div><span class="cf-label">Top</span><div class="tn-group" id="tnGC"></div></div></div><div id="gcWrap" style="position:relative;height:220px"><canvas id="cGC"></canvas></div><div id="gcNota" class="jg-nota" style="display:none">Nenhum gol contra registrado no período filtrado. O registro de gol contra começa nas partidas lançadas em 2027.</div></div>
    <div class="card" style="padding:1.1rem"><div class="cf"><p class="sec">🤝 Fair Play</p><div class="cf-right"><div class="info-wrap"><button class="info-btn" tabindex="0">!</button><div class="info-tip"><strong>Fair Play — Ranking de Disciplina</strong><p>Classifica os jogadores do menos punido ao mais punido (melhor no topo).</p><p>Usa a mesma fórmula de punições: CAM×1 + CAZ×2 + CAV×3 + MEN×2 (2024 e 2025) ou MEN×3 (2026 em diante).</p><p>✅ = zero punições na(s) temporada(s) selecionada(s).</p><p></p></div></div><span class="cf-label">Top</span><div class="tn-group" id="tnFP"><button class="tn" data-key="FP" data-n="5" onclick="setTop('FP',5,this)">5</button><button class="tn" data-key="FP" data-n="8" onclick="setTop('FP',8,this)">8</button><button class="tn on" data-key="FP" data-n="10" onclick="setTop('FP',10,this)">10</button><button class="tn" data-key="FP" data-n="15" onclick="setTop('FP',15,this)">15</button><button class="tn" data-key="FP" data-n="20" onclick="setTop('FP',20,this)">20</button><button class="tn" data-key="FP" data-n="0" onclick="setTop('FP',0,this)">Todos</button></div></div></div><div id="fpList" style="display:flex;flex-direction:column;gap:.55rem"><div class="row-item"><div class="rb r1">1</div><span style="font-size:.8rem;font-weight:700;flex:1">Neto</span><span class="badge" style="background:#5aa81a22;color:#5aa81a">✅ Sem punições</span><div class="pbar"><div style="height:100%;border-radius:3px;background:#5aa81a;width:0%"></div></div></div><div class="row-item"><div class="rb r2">2</div><span style="font-size:.8rem;font-weight:700;flex:1">Goleiro - Muralha</span><span class="badge" style="background:#5aa81a22;color:#5aa81a">✅ Sem punições</span><div class="pbar"><div style="height:100%;border-radius:3px;background:#5aa81a;width:0%"></div></div></div><div class="row-item"><div class="rb r3">3</div><span style="font-size:.8rem;font-weight:700;flex:1">Ronaldo</span><span class="badge" style="background:#5aa81a22;color:#5aa81a">✅ Sem punições</span><div class="pbar"><div style="height:100%;border-radius:3px;background:#5aa81a;width:0%"></div></div></div><div class="row-item"><div class="rb rn">4</div><span style="font-size:.8rem;font-weight:700;flex:1">Goleiro - Alan</span><span class="badge" style="background:#5aa81a22;color:#5aa81a">✅ Sem punições</span><div class="pbar"><div style="height:100%;border-radius:3px;background:#5aa81a;width:0%"></div></div></div><div class="row-item"><div class="rb rn">5</div><span style="font-size:.8rem;font-weight:700;flex:1">Marcos Correia</span><span class="badge" style="background:#5aa81a22;color:#5aa81a">✅ Sem punições</span><div class="pbar"><div style="height:100%;border-radius:3px;background:#5aa81a;width:0%"></div></div></div><div class="row-item"><div class="rb rn">6</div><span style="font-size:.8rem;font-weight:700;flex:1">Denilson</span><span class="badge" style="background:#5aa81a22;color:#5aa81a">✅ Sem punições</span><div class="pbar"><div style="height:100%;border-radius:3px;background:#5aa81a;width:0%"></div></div></div><div class="row-item"><div class="rb rn">7</div><span style="font-size:.8rem;font-weight:700;flex:1">Marcelo</span><span class="badge" style="background:#5aa81a22;color:#5aa81a">✅ Sem punições</span><div class="pbar"><div style="height:100%;border-radius:3px;background:#5aa81a;width:0%"></div></div></div><div class="row-item"><div class="rb rn">8</div><span style="font-size:.8rem;font-weight:700;flex:1">Goleiro - Zé Cabeleira</span><span class="badge" style="background:#5aa81a22;color:#5aa81a">✅ Sem punições</span><div class="pbar"><div style="height:100%;border-radius:3px;background:#5aa81a;width:0%"></div></div></div><div class="row-item"><div class="rb rn">9</div><span style="font-size:.8rem;font-weight:700;flex:1">David Pereira</span><span class="badge" style="background:#5aa81a22;color:#5aa81a">✅ Sem punições</span><div class="pbar"><div style="height:100%;border-radius:3px;background:#5aa81a;width:0%"></div></div></div><div class="row-item"><div class="rb rn">10</div><span style="font-size:.8rem;font-weight:700;flex:1">Leilton</span><span class="badge" style="background:#5aa81a22;color:#5aa81a">✅ Sem punições</span><div class="pbar"><div style="height:100%;border-radius:3px;background:#5aa81a;width:0%"></div></div></div></div></div>
  </div>
  <div id="pevolution" class="panel" style="display:flex;flex-direction:column;gap:1.1rem">
    <div class="card" style="padding:1.1rem"><div class="cf"><p class="sec">📈 Evolução de Colocação por Ano</p><div class="cf-right"><div class="info-wrap"><button class="info-btn" tabindex="0">!</button><div class="info-tip"><strong>Evolução de Colocação por Ano</strong><p>Linha do tempo da posição final de cada jogador no ranking de cada temporada.</p><p>O eixo Y está invertido: posição 1 fica no topo. Linhas que sobem indicam piora de colocação; linhas que descem mostram melhora.</p><p>Requer dados de pelo menos 2 temporadas.</p><p></p></div></div><span class="cf-label">Top</span><div class="tn-group" id="tnEvol"><button class="tn" data-key="Evol" data-n="5" onclick="setTop('Evol',5,this)">5</button><button class="tn on" data-key="Evol" data-n="8" onclick="setTop('Evol',8,this)">8</button><button class="tn" data-key="Evol" data-n="10" onclick="setTop('Evol',10,this)">10</button><button class="tn" data-key="Evol" data-n="15" onclick="setTop('Evol',15,this)">15</button><button class="tn" data-key="Evol" data-n="20" onclick="setTop('Evol',20,this)">20</button><button class="tn" data-key="Evol" data-n="0" onclick="setTop('Evol',0,this)">Todos</button></div></div></div><div style="position:relative;height:400px;min-height:300px" id="cEvolWrap"><canvas id="cEvol" style="box-sizing: border-box; display: block; height: 400px; width: 1530px;" width="1530" height="400"></canvas></div></div>
    <div class="card" style="padding:1.1rem"><div class="cf"><p class="sec">📊 Pontuação por Ano</p><div class="cf-right"><div class="info-wrap"><button class="info-btn" tabindex="0">!</button><div class="info-tip"><strong>Pontuação por Ano</strong><p>Evolução da pontuação absoluta de cada jogador ao longo das temporadas.</p><p>Ao contrário do gráfico de colocação, aqui linhas que sobem = melhora real de pontuação.</p><p>Útil para ver se um jogador evoluiu mesmo que sua colocação não tenha melhorado (por causa de competição maior).</p><p></p></div></div><span class="cf-label">Top</span><div class="tn-group" id="tnPtsYear"><button class="tn" data-key="PtsYear" data-n="5" onclick="setTop('PtsYear',5,this)">5</button><button class="tn on" data-key="PtsYear" data-n="8" onclick="setTop('PtsYear',8,this)">8</button><button class="tn" data-key="PtsYear" data-n="10" onclick="setTop('PtsYear',10,this)">10</button><button class="tn" data-key="PtsYear" data-n="15" onclick="setTop('PtsYear',15,this)">15</button><button class="tn" data-key="PtsYear" data-n="20" onclick="setTop('PtsYear',20,this)">20</button><button class="tn" data-key="PtsYear" data-n="0" onclick="setTop('PtsYear',0,this)">Todos</button></div></div></div><div style="position:relative;height:350px;min-height:280px" id="cPtsYearWrap"><canvas id="cPtsYear" style="box-sizing: border-box; display: block; height: 350px; width: 1530px;" width="1530" height="350"></canvas></div></div>
  </div>
  <div id="pprofile" class="panel">
    <div class="card ana-card" style="padding:1.1rem;margin-bottom:1.1rem">
      <div class="cf"><p class="sec">🔎 Análise individual de desempenho</p><div class="cf-right"><button class="btn ana-print" id="anaPrint" onclick="ANALISE.imprimir()" title="Imprimir ou salvar em PDF a análise do jogador selecionado">🖨️ Imprimir análise</button><div class="info-wrap"><button class="info-btn" tabindex="0">!</button><div class="info-tip"><strong>Análise individual</strong><p>Escolha um jogador para ver a evolução dele por ano (base do dashboard), por mês de um ano ou com os meses de todos os anos lado a lado (partidas da aba Jogos do ano), com o melhor e o pior período, a posição no ranking e comentários.</p><p>A visão por mês só aparece para anos que têm partidas lançadas ou importadas na aba Jogos do ano. O filtro $ do topo vale para os rankings.</p></div></div></div></div>
      <div class="ana-ctrl">
        <select id="anaJog" aria-label="Jogador" onchange="renderAnalise()"><option></option></select>
        <select id="anaModo" aria-label="Visão" onchange="if(window.ANALISE)ANALISE.foco=0;renderAnalise()"><option value="ano">Evolução por ano</option><option value="mes">Evolução por mês (um ano)</option><option value="comp">Meses lado a lado entre anos</option></select>
        <select id="anaAno" aria-label="Ano" onchange="renderAnalise()" style="display:none"></select>
        <select id="anaMet" aria-label="Indicador" onchange="renderAnalise()"></select>
      </div>
      <div class="jg-fls" id="anaAnos" style="margin-bottom:.8rem" role="group" aria-label="Anos em que o jogador jogou"></div>
      <div id="anaCorpo"></div>
    </div>
    <div class="card" style="padding:1.1rem">
      <div class="cf"><p class="sec">👤 Radar de Perfil Comparativo</p><div class="cf-right"><div class="info-wrap"><button class="info-btn" tabindex="0">!</button><div class="info-tip"><strong>Radar de Perfil Comparativo</strong><p>Exibe 8 dimensões de desempenho normalizadas de 0 a 100 (relativo ao melhor da base).</p><p><b>Dimensões:</b> Gols · Assistências · Aproveitamento · ZMV · Pontuação Total · Gols/Jogo · Disciplina (inverso das punições) · Presença 7h15.</p><p>Quanto maior a área, mais completo o perfil. Selecione dois jogadores para comparar lado a lado.</p><p></p></div></div><select id="rp1" style="font-size:.78rem" onchange="renderRadar()"><option selected="">Alberlan</option><option>Aldo</option><option>Bruno Marcel</option><option>Carluxo</option><option>Chico Gol</option><option>David Pereira</option><option>Denilson</option><option>Diogo Leão</option><option>Dênio</option><option>Eduardo</option><option>Elvis</option><option>Emanuel</option><option>Floriano</option><option>Flávio Augusto</option><option>Gabriel Neves</option><option>Geromel</option><option>Goleiro - Alan</option><option>Goleiro - Berg</option><option>Goleiro - Bruno</option><option>Goleiro - Douglas Irmão Ricardo</option><option>Goleiro - Muralha</option><option>Goleiro - Nubank</option><option>Goleiro - Wesley</option><option>Goleiro - Zé Cabeleira</option><option>Guedes</option><option>Gutemberg</option><option>Jorge</option><option>José Augusto - Guto</option><option>Jubrant</option><option>Juliano</option><option>Júnior</option><option>Leandro Miranda</option><option>Leandro Sampaio</option><option>Leilton</option><option>Leudes</option><option>MM</option><option>Marcelo</option><option>Marcos Correia</option><option>Marcos SR</option><option>Mauricinho</option><option>Nestor</option><option>Netinho</option><option>Neto</option><option>Pedro</option><option>Reims</option><option>Ronaldo</option><option>Régis</option><option>Sodré</option><option>Sérgio Ludmer</option><option>Theo</option><option>Ugo</option><option>Vagner Paes</option><option>Victor Uchôa</option><option>Vinicius</option><option>Wagner Melo</option><option>Álvaro</option></select><select id="rp2" style="font-size:.78rem" onchange="renderRadar()"><option value="">— Comparar com —</option><option>Alberlan</option><option>Aldo</option><option>Bruno Marcel</option><option>Carluxo</option><option>Chico Gol</option><option>David Pereira</option><option>Denilson</option><option>Diogo Leão</option><option>Dênio</option><option>Eduardo</option><option>Elvis</option><option>Emanuel</option><option>Floriano</option><option>Flávio Augusto</option><option>Gabriel Neves</option><option>Geromel</option><option>Goleiro - Alan</option><option>Goleiro - Berg</option><option>Goleiro - Bruno</option><option>Goleiro - Douglas Irmão Ricardo</option><option>Goleiro - Muralha</option><option>Goleiro - Nubank</option><option>Goleiro - Wesley</option><option>Goleiro - Zé Cabeleira</option><option>Guedes</option><option>Gutemberg</option><option>Jorge</option><option>José Augusto - Guto</option><option>Jubrant</option><option>Juliano</option><option>Júnior</option><option>Leandro Miranda</option><option>Leandro Sampaio</option><option>Leilton</option><option>Leudes</option><option>MM</option><option>Marcelo</option><option>Marcos Correia</option><option>Marcos SR</option><option>Mauricinho</option><option>Nestor</option><option>Netinho</option><option>Neto</option><option>Pedro</option><option>Reims</option><option>Ronaldo</option><option>Régis</option><option>Sodré</option><option>Sérgio Ludmer</option><option>Theo</option><option>Ugo</option><option>Vagner Paes</option><option>Victor Uchôa</option><option>Vinicius</option><option>Wagner Melo</option><option>Álvaro</option></select></div></div>
      <div style="max-width:540px;margin:0 auto;position:relative;height:420px"><canvas id="cRadar" style="box-sizing: border-box; display: block; height: 420px; width: 540px;" width="540" height="420"></canvas></div>
    </div>
  </div>
  <div id="ptable" class="panel">
    <div class="card">
      <div style="padding:.7rem 1rem;border-bottom:1px solid var(--border);display:flex;align-items:center;gap:.65rem;flex-wrap:wrap">
        <p class="sec" style="flex:1">📋 Tabela Completa</p>
        <input id="search" placeholder="🔍 Buscar jogador..." style="width:180px" oninput="filterTable()">
        <div class="cf-right"><span class="cf-label">Top</span><div class="tn-group" id="tnTable"><button class="tn" data-key="Table" data-n="5" onclick="setTop('Table',5,this)">5</button><button class="tn" data-key="Table" data-n="8" onclick="setTop('Table',8,this)">8</button><button class="tn" data-key="Table" data-n="10" onclick="setTop('Table',10,this)">10</button><button class="tn" data-key="Table" data-n="15" onclick="setTop('Table',15,this)">15</button><button class="tn" data-key="Table" data-n="20" onclick="setTop('Table',20,this)">20</button><button class="tn on" data-key="Table" data-n="0" onclick="setTop('Table',0,this)">Todos</button></div></div>
        <select id="rpp" onchange="renderTable(1)" style="font-size:.75rem"><option value="10">10/pág</option><option value="20">20/pág</option><option value="50" selected="">50/pág</option></select>
      </div>
      <div style="overflow-x:auto"><table><thead id="tHead"><tr><th>Col.</th><th>Jogador</th><th>Pos.</th><th>Pts</th><th>G</th><th>AS</th><th>G+AS</th><th>ZMV</th><th>V×4</th><th>E×2</th><th>D×1</th><th>PJ</th><th>PG</th><th>Aprov%</th><th>CAM</th><th>CAZ</th><th>CAV</th><th>7h15</th><th>MEN</th><th>G/Jogo</th><th>Punições</th></tr></thead><tbody id="tBody"><tr><td style="text-align:center"><b>🥇-</b></td><td><div style="display:flex;align-items:center;gap:.35rem"><div class="rb r1">1</div><span style="font-weight:700">Elvis</span></div></td><td style="text-align:center"><span class="badge" style="background:rgba(230,60,65,.15);color:#e63c41">ATA</span></td><td style="text-align:center">1049</td><td style="text-align:center;font-weight:700;color:var(--grass)">240</td><td style="text-align:center;font-weight:700;color:var(--grass)">168</td><td style="text-align:center;font-weight:700;color:var(--grass)">408</td><td style="text-align:center;">0</td><td style="text-align:center">692</td><td style="text-align:center">146</td><td style="text-align:center">142</td><td style="text-align:center">385</td><td style="text-align:center">174</td><td style="text-align:center"><span class="badge" style="background:#f59e0b22;color:#f59e0b">63.6%</span></td><td style="text-align:center;color:#e63c41;font-weight:700">1</td><td style="text-align:center;">0</td><td style="text-align:center;">0</td><td style="text-align:center">73</td><td style="text-align:center;color:#e63c41;font-weight:700">3</td><td style="text-align:center">0.62</td><td style="text-align:center"><span class="badge" style="background:#e63c4122;color:#e63c41">-4</span></td></tr><tr><td style="text-align:center"><b>🥈-</b></td><td><div style="display:flex;align-items:center;gap:.35rem"><div class="rb r2">2</div><span style="font-weight:700">Jubrant</span></div></td><td style="text-align:center"><span class="badge" style="background:rgba(14,165,233,.15);color:#0ea5e9">ALA</span></td><td style="text-align:center">952</td><td style="text-align:center;font-weight:700;color:var(--grass)">59</td><td style="text-align:center;font-weight:700;color:var(--grass)">103</td><td style="text-align:center;font-weight:700;color:var(--grass)">162</td><td style="text-align:center;font-weight:700;color:#0ea5e9">51</td><td style="text-align:center">604</td><td style="text-align:center">138</td><td style="text-align:center">143</td><td style="text-align:center">364</td><td style="text-align:center">153</td><td style="text-align:center"><span class="badge" style="background:#f59e0b22;color:#f59e0b">60.8%</span></td><td style="text-align:center;color:#e63c41;font-weight:700">8</td><td style="text-align:center;">0</td><td style="text-align:center;">0</td><td style="text-align:center">76</td><td style="text-align:center;color:#e63c41;font-weight:700">1</td><td style="text-align:center">0.16</td><td style="text-align:center"><span class="badge" style="background:#e63c4122;color:#e63c41">-9</span></td></tr><tr><td style="text-align:center"><b>🥉-</b></td><td><div style="display:flex;align-items:center;gap:.35rem"><div class="rb r3">3</div><span style="font-weight:700">Theo</span></div></td><td style="text-align:center"><span class="badge" style="background:rgba(245,158,11,.15);color:#f59e0b">MEI</span></td><td style="text-align:center">951</td><td style="text-align:center;font-weight:700;color:var(--grass)">98</td><td style="text-align:center;font-weight:700;color:var(--grass)">89</td><td style="text-align:center;font-weight:700;color:var(--grass)">187</td><td style="text-align:center;font-weight:700;color:#0ea5e9">31</td><td style="text-align:center">596</td><td style="text-align:center">148</td><td style="text-align:center">139</td><td style="text-align:center">361</td><td style="text-align:center">149</td><td style="text-align:center"><span class="badge" style="background:#f59e0b22;color:#f59e0b">61.1%</span></td><td style="text-align:center;color:#e63c41;font-weight:700">3</td><td style="text-align:center;">0</td><td style="text-align:center;">0</td><td style="text-align:center">73</td><td style="text-align:center;color:#e63c41;font-weight:700">2</td><td style="text-align:center">0.27</td><td style="text-align:center"><span class="badge" style="background:#e63c4122;color:#e63c41">-5</span></td></tr><tr><td style="text-align:center"><b>-</b></td><td><div style="display:flex;align-items:center;gap:.35rem"><div class="rb rn">4</div><span style="font-weight:700">Bruno Marcel</span></div></td><td style="text-align:center"><span class="badge" style="background:rgba(230,60,65,.15);color:#e63c41">ATA</span></td><td style="text-align:center">934</td><td style="text-align:center;font-weight:700;color:var(--grass)">217</td><td style="text-align:center;font-weight:700;color:var(--grass)">138</td><td style="text-align:center;font-weight:700;color:var(--grass)">355</td><td style="text-align:center;">0</td><td style="text-align:center">596</td><td style="text-align:center">136</td><td style="text-align:center">155</td><td style="text-align:center">368</td><td style="text-align:center">148</td><td style="text-align:center"><span class="badge" style="background:#f59e0b22;color:#f59e0b">60.3%</span></td><td style="text-align:center;color:#e63c41;font-weight:700">2</td><td style="text-align:center;">0</td><td style="text-align:center;">0</td><td style="text-align:center">50</td><td style="text-align:center;color:#e63c41;font-weight:700">1</td><td style="text-align:center">0.59</td><td style="text-align:center"><span class="badge" style="background:#f59e0b22;color:#f59e0b">-3</span></td></tr><tr><td style="text-align:center"><b>-</b></td><td><div style="display:flex;align-items:center;gap:.35rem"><div class="rb rn">5</div><span style="font-weight:700">Geromel</span></div></td><td style="text-align:center"><span class="badge" style="background:rgba(14,165,233,.15);color:#0ea5e9">ZAG</span></td><td style="text-align:center">897</td><td style="text-align:center;font-weight:700;color:var(--grass)">32</td><td style="text-align:center;font-weight:700;color:var(--grass)">28</td><td style="text-align:center;font-weight:700;color:var(--grass)">60</td><td style="text-align:center;font-weight:700;color:#0ea5e9">76</td><td style="text-align:center">572</td><td style="text-align:center">150</td><td style="text-align:center">112</td><td style="text-align:center">326</td><td style="text-align:center">141</td><td style="text-align:center"><span class="badge" style="background:#f59e0b22;color:#f59e0b">64%</span></td><td style="text-align:center;color:#e63c41;font-weight:700">8</td><td style="text-align:center;color:#e63c41;font-weight:700">1</td><td style="text-align:center;">0</td><td style="text-align:center">75</td><td style="text-align:center;color:#e63c41;font-weight:700">2</td><td style="text-align:center">0.1</td><td style="text-align:center"><span class="badge" style="background:#e63c4122;color:#e63c41">-12</span></td></tr><tr><td style="text-align:center"><b>-</b></td><td><div style="display:flex;align-items:center;gap:.35rem"><div class="rb rn">6</div><span style="font-weight:700">Chico Gol</span></div></td><td style="text-align:center"><span class="badge" style="background:rgba(230,60,65,.15);color:#e63c41">ATA</span></td><td style="text-align:center">700</td><td style="text-align:center;font-weight:700;color:var(--grass)">199</td><td style="text-align:center;font-weight:700;color:var(--grass)">67</td><td style="text-align:center;font-weight:700;color:var(--grass)">266</td><td style="text-align:center;">0</td><td style="text-align:center">416</td><td style="text-align:center">106</td><td style="text-align:center">123</td><td style="text-align:center">279</td><td style="text-align:center">104</td><td style="text-align:center"><span class="badge" style="background:#f59e0b22;color:#f59e0b">57.8%</span></td><td style="text-align:center;color:#e63c41;font-weight:700">1</td><td style="text-align:center;">0</td><td style="text-align:center;">0</td><td style="text-align:center">56</td><td style="text-align:center;">0</td><td style="text-align:center">0.71</td><td style="text-align:center"><span class="badge" style="background:#f59e0b22;color:#f59e0b">-1</span></td></tr><tr><td style="text-align:center"><b>-</b></td><td><div style="display:flex;align-items:center;gap:.35rem"><div class="rb rn">7</div><span style="font-weight:700">Nestor</span></div></td><td style="text-align:center"><span class="badge" style="background:rgba(14,165,233,.15);color:#0ea5e9">ZAG</span></td><td style="text-align:center">666</td><td style="text-align:center;font-weight:700;color:var(--grass)">9</td><td style="text-align:center;font-weight:700;color:var(--grass)">11</td><td style="text-align:center;font-weight:700;color:var(--grass)">20</td><td style="text-align:center;font-weight:700;color:#0ea5e9">27</td><td style="text-align:center">392</td><td style="text-align:center">122</td><td style="text-align:center">101</td><td style="text-align:center">259</td><td style="text-align:center">98</td><td style="text-align:center"><span class="badge" style="background:#f59e0b22;color:#f59e0b">59.4%</span></td><td style="text-align:center;color:#e63c41;font-weight:700">1</td><td style="text-align:center;">0</td><td style="text-align:center;">0</td><td style="text-align:center">52</td><td style="text-align:center;">0</td><td style="text-align:center">0.03</td><td style="text-align:center"><span class="badge" style="background:#f59e0b22;color:#f59e0b">-1</span></td></tr><tr><td style="text-align:center"><b>-</b></td><td><div style="display:flex;align-items:center;gap:.35rem"><div class="rb rn">8</div><span style="font-weight:700">MM</span></div></td><td style="text-align:center"><span class="badge" style="background:rgba(230,60,65,.15);color:#e63c41">ATA</span></td><td style="text-align:center">586</td><td style="text-align:center;font-weight:700;color:var(--grass)">89</td><td style="text-align:center;font-weight:700;color:var(--grass)">57</td><td style="text-align:center;font-weight:700;color:var(--grass)">146</td><td style="text-align:center;">0</td><td style="text-align:center">356</td><td style="text-align:center">112</td><td style="text-align:center">99</td><td style="text-align:center">242</td><td style="text-align:center">88</td><td style="text-align:center"><span class="badge" style="background:#f59e0b22;color:#f59e0b">58.6%</span></td><td style="text-align:center;color:#e63c41;font-weight:700">1</td><td style="text-align:center;">0</td><td style="text-align:center;">0</td><td style="text-align:center">20</td><td style="text-align:center;">0</td><td style="text-align:center">0.37</td><td style="text-align:center"><span class="badge" style="background:#f59e0b22;color:#f59e0b">-1</span></td></tr><tr><td style="text-align:center"><b>-</b></td><td><div style="display:flex;align-items:center;gap:.35rem"><div class="rb rn">9</div><span style="font-weight:700">Álvaro</span></div></td><td style="text-align:center"><span class="badge" style="background:rgba(14,165,233,.15);color:#0ea5e9">ZAG</span></td><td style="text-align:center">564</td><td style="text-align:center;font-weight:700;color:var(--grass)">8</td><td style="text-align:center;font-weight:700;color:var(--grass)">5</td><td style="text-align:center;font-weight:700;color:var(--grass)">13</td><td style="text-align:center;font-weight:700;color:#0ea5e9">18</td><td style="text-align:center">344</td><td style="text-align:center">84</td><td style="text-align:center">124</td><td style="text-align:center">250</td><td style="text-align:center">85</td><td style="text-align:center"><span class="badge" style="background:#f59e0b22;color:#f59e0b">55.2%</span></td><td style="text-align:center;color:#e63c41;font-weight:700">3</td><td style="text-align:center;color:#e63c41;font-weight:700">1</td><td style="text-align:center;color:#e63c41;font-weight:700">1</td><td style="text-align:center">22</td><td style="text-align:center;color:#e63c41;font-weight:700">2</td><td style="text-align:center">0.03</td><td style="text-align:center"><span class="badge" style="background:#e63c4122;color:#e63c41">-10</span></td></tr><tr><td style="text-align:center"><b>-</b></td><td><div style="display:flex;align-items:center;gap:.35rem"><div class="rb rn">10</div><span style="font-weight:700">Eduardo</span></div></td><td style="text-align:center"><span class="badge" style="background:rgba(14,165,233,.15);color:#0ea5e9">ZAG</span></td><td style="text-align:center">522</td><td style="text-align:center;font-weight:700;color:var(--grass)">19</td><td style="text-align:center;font-weight:700;color:var(--grass)">47</td><td style="text-align:center;font-weight:700;color:var(--grass)">66</td><td style="text-align:center;font-weight:700;color:#0ea5e9">30</td><td style="text-align:center">304</td><td style="text-align:center">86</td><td style="text-align:center">90</td><td style="text-align:center">206</td><td style="text-align:center">76</td><td style="text-align:center"><span class="badge" style="background:#f59e0b22;color:#f59e0b">58.3%</span></td><td style="text-align:center;color:#e63c41;font-weight:700">4</td><td style="text-align:center;">0</td><td style="text-align:center;">0</td><td style="text-align:center">46</td><td style="text-align:center;">0</td><td style="text-align:center">0.09</td><td style="text-align:center"><span class="badge" style="background:#e63c4122;color:#e63c41">-4</span></td></tr><tr><td style="text-align:center"><b>-</b></td><td><div style="display:flex;align-items:center;gap:.35rem"><div class="rb rn">11</div><span style="font-weight:700">Juliano</span></div></td><td style="text-align:center"><span class="badge" style="background:rgba(14,165,233,.15);color:#0ea5e9">ALA</span></td><td style="text-align:center">463</td><td style="text-align:center;font-weight:700;color:var(--grass)">7</td><td style="text-align:center;font-weight:700;color:var(--grass)">12</td><td style="text-align:center;font-weight:700;color:var(--grass)">19</td><td style="text-align:center;font-weight:700;color:#0ea5e9">37</td><td style="text-align:center">288</td><td style="text-align:center">74</td><td style="text-align:center">65</td><td style="text-align:center">172</td><td style="text-align:center">72</td><td style="text-align:center"><span class="badge" style="background:#f59e0b22;color:#f59e0b">62.1%</span></td><td style="text-align:center;color:#e63c41;font-weight:700">6</td><td style="text-align:center;">0</td><td style="text-align:center;">0</td><td style="text-align:center">45</td><td style="text-align:center;color:#e63c41;font-weight:700">3</td><td style="text-align:center">0.04</td><td style="text-align:center"><span class="badge" style="background:#e63c4122;color:#e63c41">-9</span></td></tr><tr><td style="text-align:center"><b>-</b></td><td><div style="display:flex;align-items:center;gap:.35rem"><div class="rb rn">12</div><span style="font-weight:700">Marcos SR</span></div></td><td style="text-align:center"><span class="badge" style="background:rgba(14,165,233,.15);color:#0ea5e9">ALA</span></td><td style="text-align:center">451</td><td style="text-align:center;font-weight:700;color:var(--grass)">8</td><td style="text-align:center;font-weight:700;color:var(--grass)">27</td><td style="text-align:center;font-weight:700;color:var(--grass)">35</td><td style="text-align:center;font-weight:700;color:#0ea5e9">26</td><td style="text-align:center">236</td><td style="text-align:center">88</td><td style="text-align:center">80</td><td style="text-align:center">182</td><td style="text-align:center">61</td><td style="text-align:center"><span class="badge" style="background:#f59e0b22;color:#f59e0b">55.5%</span></td><td style="text-align:center;color:#e63c41;font-weight:700">1</td><td style="text-align:center;">0</td><td style="text-align:center;">0</td><td style="text-align:center">51</td><td style="text-align:center;color:#e63c41;font-weight:700">3</td><td style="text-align:center">0.04</td><td style="text-align:center"><span class="badge" style="background:#e63c4122;color:#e63c41">-4</span></td></tr><tr><td style="text-align:center"><b>-</b></td><td><div style="display:flex;align-items:center;gap:.35rem"><div class="rb rn">13</div><span style="font-weight:700">Guedes</span></div></td><td style="text-align:center"><span class="badge" style="background:rgba(14,165,233,.15);color:#0ea5e9">ZAG</span></td><td style="text-align:center">407</td><td style="text-align:center;font-weight:700;color:var(--grass)">2</td><td style="text-align:center;font-weight:700;color:var(--grass)">5</td><td style="text-align:center;font-weight:700;color:var(--grass)">7</td><td style="text-align:center;font-weight:700;color:#0ea5e9">31</td><td style="text-align:center">208</td><td style="text-align:center">74</td><td style="text-align:center">67</td><td style="text-align:center">156</td><td style="text-align:center">53</td><td style="text-align:center"><span class="badge" style="background:#f59e0b22;color:#f59e0b">55.9%</span></td><td style="text-align:center;color:#e63c41;font-weight:700">1</td><td style="text-align:center;">0</td><td style="text-align:center;">0</td><td style="text-align:center">60</td><td style="text-align:center;color:#e63c41;font-weight:700">1</td><td style="text-align:center">0.01</td><td style="text-align:center"><span class="badge" style="background:#f59e0b22;color:#f59e0b">-2</span></td></tr><tr><td style="text-align:center"><b>-</b></td><td><div style="display:flex;align-items:center;gap:.35rem"><div class="rb rn">14</div><span style="font-weight:700">Júnior</span></div></td><td style="text-align:center"><span class="badge" style="background:rgba(245,158,11,.15);color:#f59e0b">MEI</span></td><td style="text-align:center">354</td><td style="text-align:center;font-weight:700;color:var(--grass)">14</td><td style="text-align:center;font-weight:700;color:var(--grass)">16</td><td style="text-align:center;font-weight:700;color:var(--grass)">30</td><td style="text-align:center;font-weight:700;color:#0ea5e9">16</td><td style="text-align:center">188</td><td style="text-align:center">80</td><td style="text-align:center">59</td><td style="text-align:center">145</td><td style="text-align:center">46</td><td style="text-align:center"><span class="badge" style="background:#f59e0b22;color:#f59e0b">56.4%</span></td><td style="text-align:center;color:#e63c41;font-weight:700">2</td><td style="text-align:center;">0</td><td style="text-align:center;">0</td><td style="text-align:center">29</td><td style="text-align:center;">0</td><td style="text-align:center">0.1</td><td style="text-align:center"><span class="badge" style="background:#f59e0b22;color:#f59e0b">-2</span></td></tr><tr><td style="text-align:center"><b>-</b></td><td><div style="display:flex;align-items:center;gap:.35rem"><div class="rb rn">15</div><span style="font-weight:700">Leandro Sampaio</span></div></td><td style="text-align:center"><span class="badge" style="background:rgba(14,165,233,.15);color:#0ea5e9">ZAG</span></td><td style="text-align:center">350</td><td style="text-align:center;font-weight:700;color:var(--grass)">11</td><td style="text-align:center;font-weight:700;color:var(--grass)">18</td><td style="text-align:center;font-weight:700;color:var(--grass)">29</td><td style="text-align:center;font-weight:700;color:#0ea5e9">16</td><td style="text-align:center">212</td><td style="text-align:center">48</td><td style="text-align:center">60</td><td style="text-align:center">135</td><td style="text-align:center">54</td><td style="text-align:center"><span class="badge" style="background:#f59e0b22;color:#f59e0b">59.3%</span></td><td style="text-align:center;color:#e63c41;font-weight:700">1</td><td style="text-align:center;">0</td><td style="text-align:center;">0</td><td style="text-align:center">35</td><td style="text-align:center;color:#e63c41;font-weight:700">4</td><td style="text-align:center">0.08</td><td style="text-align:center"><span class="badge" style="background:#e63c4122;color:#e63c41">-5</span></td></tr><tr><td style="text-align:center"><b>-</b></td><td><div style="display:flex;align-items:center;gap:.35rem"><div class="rb rn">16</div><span style="font-weight:700">Sodré</span></div></td><td style="text-align:center"><span class="badge" style="background:rgba(230,60,65,.15);color:#e63c41">ATA</span></td><td style="text-align:center">339</td><td style="text-align:center;font-weight:700;color:var(--grass)">57</td><td style="text-align:center;font-weight:700;color:var(--grass)">61</td><td style="text-align:center;font-weight:700;color:var(--grass)">118</td><td style="text-align:center;font-weight:700;color:#0ea5e9">3</td><td style="text-align:center">216</td><td style="text-align:center">62</td><td style="text-align:center">50</td><td style="text-align:center">134</td><td style="text-align:center">54</td><td style="text-align:center"><span class="badge" style="background:#f59e0b22;color:#f59e0b">61.2%</span></td><td style="text-align:center;">0</td><td style="text-align:center;">0</td><td style="text-align:center;">0</td><td style="text-align:center">20</td><td style="text-align:center;color:#e63c41;font-weight:700">9</td><td style="text-align:center">0.43</td><td style="text-align:center"><span class="badge" style="background:#e63c4122;color:#e63c41">-9</span></td></tr><tr><td style="text-align:center"><b>-</b></td><td><div style="display:flex;align-items:center;gap:.35rem"><div class="rb rn">17</div><span style="font-weight:700">Vagner Paes</span></div></td><td style="text-align:center"><span class="badge" style="background:rgba(230,60,65,.15);color:#e63c41">ATA</span></td><td style="text-align:center">311</td><td style="text-align:center;font-weight:700;color:var(--grass)">32</td><td style="text-align:center;font-weight:700;color:var(--grass)">35</td><td style="text-align:center;font-weight:700;color:var(--grass)">67</td><td style="text-align:center;">0</td><td style="text-align:center">192</td><td style="text-align:center">62</td><td style="text-align:center">50</td><td style="text-align:center">128</td><td style="text-align:center">47</td><td style="text-align:center"><span class="badge" style="background:#f59e0b22;color:#f59e0b">59.4%</span></td><td style="text-align:center;color:#e63c41;font-weight:700">4</td><td style="text-align:center;">0</td><td style="text-align:center;">0</td><td style="text-align:center">17</td><td style="text-align:center;color:#e63c41;font-weight:700">6</td><td style="text-align:center">0.25</td><td style="text-align:center"><span class="badge" style="background:#e63c4122;color:#e63c41">-10</span></td></tr><tr><td style="text-align:center"><b>-</b></td><td><div style="display:flex;align-items:center;gap:.35rem"><div class="rb rn">18</div><span style="font-weight:700">Neto</span></div></td><td style="text-align:center"><span class="badge" style="background:rgba(230,60,65,.15);color:#e63c41">ATA</span></td><td style="text-align:center">309</td><td style="text-align:center;font-weight:700;color:var(--grass)">32</td><td style="text-align:center;font-weight:700;color:var(--grass)">31</td><td style="text-align:center;font-weight:700;color:var(--grass)">63</td><td style="text-align:center;font-weight:700;color:#0ea5e9">6</td><td style="text-align:center">180</td><td style="text-align:center">58</td><td style="text-align:center">40</td><td style="text-align:center">114</td><td style="text-align:center">45</td><td style="text-align:center"><span class="badge" style="background:#f59e0b22;color:#f59e0b">61%</span></td><td style="text-align:center;">0</td><td style="text-align:center;">0</td><td style="text-align:center;">0</td><td style="text-align:center">31</td><td style="text-align:center;">0</td><td style="text-align:center">0.28</td><td style="text-align:center"><span class="badge" style="background:#5aa81a22;color:#5aa81a">✅</span></td></tr><tr><td style="text-align:center"><b>-</b></td><td><div style="display:flex;align-items:center;gap:.35rem"><div class="rb rn">19</div><span style="font-weight:700">Goleiro - Wesley</span></div></td><td style="text-align:center"><span class="badge" style="background:rgba(124,58,237,.15);color:#a78bfa">GOL</span></td><td style="text-align:center">305</td><td style="text-align:center;">0</td><td style="text-align:center;font-weight:700;color:var(--grass)">2</td><td style="text-align:center;font-weight:700;color:var(--grass)">2</td><td style="text-align:center;">0</td><td style="text-align:center">192</td><td style="text-align:center">46</td><td style="text-align:center">48</td><td style="text-align:center">118</td><td style="text-align:center">49</td><td style="text-align:center"><span class="badge" style="background:#f59e0b22;color:#f59e0b">60.6%</span></td><td style="text-align:center;color:#e63c41;font-weight:700">1</td><td style="text-align:center;">0</td><td style="text-align:center;">0</td><td style="text-align:center">20</td><td style="text-align:center;">0</td><td style="text-align:center">0</td><td style="text-align:center"><span class="badge" style="background:#f59e0b22;color:#f59e0b">-1</span></td></tr><tr><td style="text-align:center"><b>-</b></td><td><div style="display:flex;align-items:center;gap:.35rem"><div class="rb rn">20</div><span style="font-weight:700">Mauricinho</span></div></td><td style="text-align:center"><span class="badge" style="background:rgba(245,158,11,.15);color:#f59e0b">MEI</span></td><td style="text-align:center">296</td><td style="text-align:center;font-weight:700;color:var(--grass)">45</td><td style="text-align:center;font-weight:700;color:var(--grass)">40</td><td style="text-align:center;font-weight:700;color:var(--grass)">85</td><td style="text-align:center;">0</td><td style="text-align:center">152</td><td style="text-align:center">74</td><td style="text-align:center">44</td><td style="text-align:center">118</td><td style="text-align:center">38</td><td style="text-align:center"><span class="badge" style="background:#f59e0b22;color:#f59e0b">57.2%</span></td><td style="text-align:center;color:#e63c41;font-weight:700">1</td><td style="text-align:center;">0</td><td style="text-align:center;">0</td><td style="text-align:center">32</td><td style="text-align:center;color:#e63c41;font-weight:700">5</td><td style="text-align:center">0.38</td><td style="text-align:center"><span class="badge" style="background:#e63c4122;color:#e63c41">-6</span></td></tr><tr><td style="text-align:center"><b>-</b></td><td><div style="display:flex;align-items:center;gap:.35rem"><div class="rb rn">21</div><span style="font-weight:700">Carluxo</span></div></td><td style="text-align:center"><span class="badge" style="background:rgba(14,165,233,.15);color:#0ea5e9">ZAG</span></td><td style="text-align:center">293</td><td style="text-align:center;font-weight:700;color:var(--grass)">2</td><td style="text-align:center;font-weight:700;color:var(--grass)">6</td><td style="text-align:center;font-weight:700;color:var(--grass)">8</td><td style="text-align:center;font-weight:700;color:#0ea5e9">27</td><td style="text-align:center">180</td><td style="text-align:center">48</td><td style="text-align:center">48</td><td style="text-align:center">116</td><td style="text-align:center">45</td><td style="text-align:center"><span class="badge" style="background:#f59e0b22;color:#f59e0b">59.5%</span></td><td style="text-align:center;color:#e63c41;font-weight:700">4</td><td style="text-align:center;color:#e63c41;font-weight:700">1</td><td style="text-align:center;">0</td><td style="text-align:center">27</td><td style="text-align:center;color:#e63c41;font-weight:700">4</td><td style="text-align:center">0.02</td><td style="text-align:center"><span class="badge" style="background:#e63c4122;color:#e63c41">-10</span></td></tr><tr><td style="text-align:center"><b>-</b></td><td><div style="display:flex;align-items:center;gap:.35rem"><div class="rb rn">22</div><span style="font-weight:700">Aldo</span></div></td><td style="text-align:center"><span class="badge" style="background:rgba(230,60,65,.15);color:#e63c41">ATA</span></td><td style="text-align:center">277</td><td style="text-align:center;font-weight:700;color:var(--grass)">74</td><td style="text-align:center;font-weight:700;color:var(--grass)">18</td><td style="text-align:center;font-weight:700;color:var(--grass)">92</td><td style="text-align:center;">0</td><td style="text-align:center">180</td><td style="text-align:center">36</td><td style="text-align:center">53</td><td style="text-align:center">115</td><td style="text-align:center">44</td><td style="text-align:center"><span class="badge" style="background:#f59e0b22;color:#f59e0b">58.5%</span></td><td style="text-align:center;color:#e63c41;font-weight:700">2</td><td style="text-align:center;">0</td><td style="text-align:center;">0</td><td style="text-align:center">12</td><td style="text-align:center;color:#e63c41;font-weight:700">2</td><td style="text-align:center">0.64</td><td style="text-align:center"><span class="badge" style="background:#e63c4122;color:#e63c41">-4</span></td></tr><tr><td style="text-align:center"><b>-</b></td><td><div style="display:flex;align-items:center;gap:.35rem"><div class="rb rn">23</div><span style="font-weight:700">Emanuel</span></div></td><td style="text-align:center"><span class="badge" style="background:rgba(245,158,11,.15);color:#f59e0b">MEI</span></td><td style="text-align:center">273</td><td style="text-align:center;font-weight:700;color:var(--grass)">8</td><td style="text-align:center;font-weight:700;color:var(--grass)">19</td><td style="text-align:center;font-weight:700;color:var(--grass)">27</td><td style="text-align:center;font-weight:700;color:#0ea5e9">13</td><td style="text-align:center">192</td><td style="text-align:center">46</td><td style="text-align:center">34</td><td style="text-align:center">105</td><td style="text-align:center">46</td><td style="text-align:center"><span class="badge" style="background:#f59e0b22;color:#f59e0b">64.8%</span></td><td style="text-align:center;color:#e63c41;font-weight:700">2</td><td style="text-align:center;">0</td><td style="text-align:center;">0</td><td style="text-align:center">6</td><td style="text-align:center;color:#e63c41;font-weight:700">3</td><td style="text-align:center">0.08</td><td style="text-align:center"><span class="badge" style="background:#e63c4122;color:#e63c41">-5</span></td></tr><tr><td style="text-align:center"><b>-</b></td><td><div style="display:flex;align-items:center;gap:.35rem"><div class="rb rn">24</div><span style="font-weight:700">Victor Uchôa</span></div></td><td style="text-align:center"><span class="badge" style="background:rgba(14,165,233,.15);color:#0ea5e9">ZAG</span></td><td style="text-align:center">266</td><td style="text-align:center;font-weight:700;color:var(--grass)">6</td><td style="text-align:center;font-weight:700;color:var(--grass)">10</td><td style="text-align:center;font-weight:700;color:var(--grass)">16</td><td style="text-align:center;font-weight:700;color:#0ea5e9">20</td><td style="text-align:center">148</td><td style="text-align:center">46</td><td style="text-align:center">52</td><td style="text-align:center">112</td><td style="text-align:center">38</td><td style="text-align:center"><span class="badge" style="background:#e63c4122;color:#e63c41">54.9%</span></td><td style="text-align:center;color:#e63c41;font-weight:700">3</td><td style="text-align:center;">0</td><td style="text-align:center;">0</td><td style="text-align:center">24</td><td style="text-align:center;color:#e63c41;font-weight:700">1</td><td style="text-align:center">0.05</td><td style="text-align:center"><span class="badge" style="background:#e63c4122;color:#e63c41">-4</span></td></tr><tr><td style="text-align:center"><b>-</b></td><td><div style="display:flex;align-items:center;gap:.35rem"><div class="rb rn">25</div><span style="font-weight:700">Goleiro - Muralha</span></div></td><td style="text-align:center"><span class="badge" style="background:rgba(124,58,237,.15);color:#a78bfa">GOL</span></td><td style="text-align:center">247</td><td style="text-align:center;">0</td><td style="text-align:center;font-weight:700;color:var(--grass)">3</td><td style="text-align:center;font-weight:700;color:var(--grass)">3</td><td style="text-align:center;">0</td><td style="text-align:center">140</td><td style="text-align:center">50</td><td style="text-align:center">40</td><td style="text-align:center">99</td><td style="text-align:center">35</td><td style="text-align:center"><span class="badge" style="background:#f59e0b22;color:#f59e0b">58.1%</span></td><td style="text-align:center;">0</td><td style="text-align:center;">0</td><td style="text-align:center;">0</td><td style="text-align:center">17</td><td style="text-align:center;">0</td><td style="text-align:center">0</td><td style="text-align:center"><span class="badge" style="background:#5aa81a22;color:#5aa81a">✅</span></td></tr><tr><td style="text-align:center"><b>-</b></td><td><div style="display:flex;align-items:center;gap:.35rem"><div class="rb rn">26</div><span style="font-weight:700">Régis</span></div></td><td style="text-align:center"><span class="badge" style="background:rgba(14,165,233,.15);color:#0ea5e9">ZAG</span></td><td style="text-align:center">231</td><td style="text-align:center;font-weight:700;color:var(--grass)">3</td><td style="text-align:center;font-weight:700;color:var(--grass)">17</td><td style="text-align:center;font-weight:700;color:var(--grass)">20</td><td style="text-align:center;font-weight:700;color:#0ea5e9">15</td><td style="text-align:center">140</td><td style="text-align:center">44</td><td style="text-align:center">36</td><td style="text-align:center">92</td><td style="text-align:center">35</td><td style="text-align:center"><span class="badge" style="background:#f59e0b22;color:#f59e0b">59.8%</span></td><td style="text-align:center;color:#e63c41;font-weight:700">2</td><td style="text-align:center;">0</td><td style="text-align:center;">0</td><td style="text-align:center">14</td><td style="text-align:center;color:#e63c41;font-weight:700">1</td><td style="text-align:center">0.03</td><td style="text-align:center"><span class="badge" style="background:#f59e0b22;color:#f59e0b">-3</span></td></tr><tr><td style="text-align:center"><b>-</b></td><td><div style="display:flex;align-items:center;gap:.35rem"><div class="rb rn">27</div><span style="font-weight:700">Alberlan</span></div></td><td style="text-align:center"><span class="badge" style="background:rgba(14,165,233,.15);color:#0ea5e9">ALA</span></td><td style="text-align:center">195</td><td style="text-align:center;font-weight:700;color:var(--grass)">19</td><td style="text-align:center;font-weight:700;color:var(--grass)">5</td><td style="text-align:center;font-weight:700;color:var(--grass)">24</td><td style="text-align:center;font-weight:700;color:#0ea5e9">6</td><td style="text-align:center">108</td><td style="text-align:center">36</td><td style="text-align:center">33</td><td style="text-align:center">77</td><td style="text-align:center">26</td><td style="text-align:center"><span class="badge" style="background:#f59e0b22;color:#f59e0b">57.5%</span></td><td style="text-align:center;color:#e63c41;font-weight:700">2</td><td style="text-align:center;">0</td><td style="text-align:center;">0</td><td style="text-align:center">20</td><td style="text-align:center;">0</td><td style="text-align:center">0.25</td><td style="text-align:center"><span class="badge" style="background:#f59e0b22;color:#f59e0b">-2</span></td></tr><tr><td style="text-align:center"><b>-</b></td><td><div style="display:flex;align-items:center;gap:.35rem"><div class="rb rn">28</div><span style="font-weight:700">Ronaldo</span></div></td><td style="text-align:center"><span class="badge" style="background:rgba(230,60,65,.15);color:#e63c41">ATA</span></td><td style="text-align:center">190</td><td style="text-align:center;font-weight:700;color:var(--grass)">28</td><td style="text-align:center;font-weight:700;color:var(--grass)">20</td><td style="text-align:center;font-weight:700;color:var(--grass)">48</td><td style="text-align:center;">0</td><td style="text-align:center">112</td><td style="text-align:center">30</td><td style="text-align:center">31</td><td style="text-align:center">74</td><td style="text-align:center">31</td><td style="text-align:center"><span class="badge" style="background:#f59e0b22;color:#f59e0b">58.4%</span></td><td style="text-align:center;">0</td><td style="text-align:center;">0</td><td style="text-align:center;">0</td><td style="text-align:center">17</td><td style="text-align:center;">0</td><td style="text-align:center">0.38</td><td style="text-align:center"><span class="badge" style="background:#5aa81a22;color:#5aa81a">✅</span></td></tr><tr><td style="text-align:center"><b>-</b></td><td><div style="display:flex;align-items:center;gap:.35rem"><div class="rb rn">29</div><span style="font-weight:700">Leudes</span></div></td><td style="text-align:center"><span class="badge" style="background:rgba(245,158,11,.15);color:#f59e0b">MEI</span></td><td style="text-align:center">178</td><td style="text-align:center;font-weight:700;color:var(--grass)">38</td><td style="text-align:center;font-weight:700;color:var(--grass)">11</td><td style="text-align:center;font-weight:700;color:var(--grass)">49</td><td style="text-align:center;">0</td><td style="text-align:center">128</td><td style="text-align:center">26</td><td style="text-align:center">16</td><td style="text-align:center">60</td><td style="text-align:center">32</td><td style="text-align:center"><span class="badge" style="background:#5aa81a22;color:#5aa81a">70.8%</span></td><td style="text-align:center;color:#e63c41;font-weight:700">1</td><td style="text-align:center;">0</td><td style="text-align:center;">0</td><td style="text-align:center">10</td><td style="text-align:center;color:#e63c41;font-weight:700">1</td><td style="text-align:center">0.63</td><td style="text-align:center"><span class="badge" style="background:#f59e0b22;color:#f59e0b">-2</span></td></tr><tr><td style="text-align:center"><b>-</b></td><td><div style="display:flex;align-items:center;gap:.35rem"><div class="rb rn">30</div><span style="font-weight:700">Flávio Augusto</span></div></td><td style="text-align:center"><span class="badge" style="background:rgba(230,60,65,.15);color:#e63c41">ATA</span></td><td style="text-align:center">175</td><td style="text-align:center;font-weight:700;color:var(--grass)">5</td><td style="text-align:center;font-weight:700;color:var(--grass)">5</td><td style="text-align:center;font-weight:700;color:var(--grass)">10</td><td style="text-align:center;font-weight:700;color:#0ea5e9">4</td><td style="text-align:center">100</td><td style="text-align:center">36</td><td style="text-align:center">37</td><td style="text-align:center">80</td><td style="text-align:center">26</td><td style="text-align:center"><span class="badge" style="background:#e63c4122;color:#e63c41">54.1%</span></td><td style="text-align:center;color:#e63c41;font-weight:700">2</td><td style="text-align:center;">0</td><td style="text-align:center;">0</td><td style="text-align:center">11</td><td style="text-align:center;color:#e63c41;font-weight:700">7</td><td style="text-align:center">0.06</td><td style="text-align:center"><span class="badge" style="background:#e63c4122;color:#e63c41">-9</span></td></tr><tr><td style="text-align:center"><b>-</b></td><td><div style="display:flex;align-items:center;gap:.35rem"><div class="rb rn">31</div><span style="font-weight:700">Diogo Leão</span></div></td><td style="text-align:center"><span class="badge" style="background:rgba(245,158,11,.15);color:#f59e0b">MEI</span></td><td style="text-align:center">174</td><td style="text-align:center;font-weight:700;color:var(--grass)">12</td><td style="text-align:center;font-weight:700;color:var(--grass)">15</td><td style="text-align:center;font-weight:700;color:var(--grass)">27</td><td style="text-align:center;">0</td><td style="text-align:center">108</td><td style="text-align:center">30</td><td style="text-align:center">30</td><td style="text-align:center">72</td><td style="text-align:center">26</td><td style="text-align:center"><span class="badge" style="background:#f59e0b22;color:#f59e0b">58.3%</span></td><td style="text-align:center;color:#e63c41;font-weight:700">1</td><td style="text-align:center;">0</td><td style="text-align:center;">0</td><td style="text-align:center">11</td><td style="text-align:center;color:#e63c41;font-weight:700">4</td><td style="text-align:center">0.17</td><td style="text-align:center"><span class="badge" style="background:#e63c4122;color:#e63c41">-5</span></td></tr><tr><td style="text-align:center"><b>-</b></td><td><div style="display:flex;align-items:center;gap:.35rem"><div class="rb rn">32</div><span style="font-weight:700">Vinicius</span></div></td><td style="text-align:center"><span class="badge" style="background:rgba(14,165,233,.15);color:#0ea5e9">ZAG</span></td><td style="text-align:center">172</td><td style="text-align:center;font-weight:700;color:var(--grass)">6</td><td style="text-align:center;font-weight:700;color:var(--grass)">1</td><td style="text-align:center;font-weight:700;color:var(--grass)">7</td><td style="text-align:center;font-weight:700;color:#0ea5e9">9</td><td style="text-align:center">88</td><td style="text-align:center">38</td><td style="text-align:center">31</td><td style="text-align:center">72</td><td style="text-align:center">23</td><td style="text-align:center"><span class="badge" style="background:#e63c4122;color:#e63c41">54.5%</span></td><td style="text-align:center;color:#e63c41;font-weight:700">1</td><td style="text-align:center;">0</td><td style="text-align:center;">0</td><td style="text-align:center">16</td><td style="text-align:center;">0</td><td style="text-align:center">0.08</td><td style="text-align:center"><span class="badge" style="background:#f59e0b22;color:#f59e0b">-1</span></td></tr><tr><td style="text-align:center"><b>-</b></td><td><div style="display:flex;align-items:center;gap:.35rem"><div class="rb rn">33</div><span style="font-weight:700">Goleiro - Alan</span></div></td><td style="text-align:center"><span class="badge" style="background:rgba(124,58,237,.15);color:#a78bfa">GOL</span></td><td style="text-align:center">158</td><td style="text-align:center;">0</td><td style="text-align:center;font-weight:700;color:var(--grass)">4</td><td style="text-align:center;font-weight:700;color:var(--grass)">4</td><td style="text-align:center;">0</td><td style="text-align:center">96</td><td style="text-align:center">34</td><td style="text-align:center">19</td><td style="text-align:center">60</td><td style="text-align:center">24</td><td style="text-align:center"><span class="badge" style="background:#f59e0b22;color:#f59e0b">62.1%</span></td><td style="text-align:center;">0</td><td style="text-align:center;">0</td><td style="text-align:center;">0</td><td style="text-align:center">9</td><td style="text-align:center;">0</td><td style="text-align:center">0</td><td style="text-align:center"><span class="badge" style="background:#5aa81a22;color:#5aa81a">✅</span></td></tr><tr><td style="text-align:center"><b>-</b></td><td><div style="display:flex;align-items:center;gap:.35rem"><div class="rb rn">34</div><span style="font-weight:700">Ugo</span></div></td><td style="text-align:center"><span class="badge" style="background:rgba(14,165,233,.15);color:#0ea5e9">ZAG</span></td><td style="text-align:center">153</td><td style="text-align:center;font-weight:700;color:var(--grass)">4</td><td style="text-align:center;font-weight:700;color:var(--grass)">10</td><td style="text-align:center;font-weight:700;color:var(--grass)">14</td><td style="text-align:center;font-weight:700;color:#0ea5e9">23</td><td style="text-align:center">100</td><td style="text-align:center">40</td><td style="text-align:center">15</td><td style="text-align:center">60</td><td style="text-align:center">25</td><td style="text-align:center"><span class="badge" style="background:#f59e0b22;color:#f59e0b">64.6%</span></td><td style="text-align:center;color:#e63c41;font-weight:700">6</td><td style="text-align:center;color:#e63c41;font-weight:700">1</td><td style="text-align:center;">0</td><td style="text-align:center">7</td><td style="text-align:center;color:#e63c41;font-weight:700">1</td><td style="text-align:center">0.07</td><td style="text-align:center"><span class="badge" style="background:#e63c4122;color:#e63c41">-9</span></td></tr><tr><td style="text-align:center"><b>-</b></td><td><div style="display:flex;align-items:center;gap:.35rem"><div class="rb rn">35</div><span style="font-weight:700">Marcos Correia</span></div></td><td style="text-align:center"><span class="badge" style="background:rgba(245,158,11,.15);color:#f59e0b">MEI</span></td><td style="text-align:center">143</td><td style="text-align:center;font-weight:700;color:var(--grass)">13</td><td style="text-align:center;font-weight:700;color:var(--grass)">7</td><td style="text-align:center;font-weight:700;color:var(--grass)">20</td><td style="text-align:center;">0</td><td style="text-align:center">88</td><td style="text-align:center">34</td><td style="text-align:center">18</td><td style="text-align:center">57</td><td style="text-align:center">22</td><td style="text-align:center"><span class="badge" style="background:#f59e0b22;color:#f59e0b">61.4%</span></td><td style="text-align:center;">0</td><td style="text-align:center;">0</td><td style="text-align:center;">0</td><td style="text-align:center">3</td><td style="text-align:center;">0</td><td style="text-align:center">0.23</td><td style="text-align:center"><span class="badge" style="background:#5aa81a22;color:#5aa81a">✅</span></td></tr><tr><td style="text-align:center"><b>-</b></td><td><div style="display:flex;align-items:center;gap:.35rem"><div class="rb rn">36</div><span style="font-weight:700">Pedro</span></div></td><td style="text-align:center"><span class="badge" style="background:rgba(230,60,65,.15);color:#e63c41">ATA</span></td><td style="text-align:center">140</td><td style="text-align:center;font-weight:700;color:var(--grass)">11</td><td style="text-align:center;font-weight:700;color:var(--grass)">19</td><td style="text-align:center;font-weight:700;color:var(--grass)">30</td><td style="text-align:center;">0</td><td style="text-align:center">88</td><td style="text-align:center">24</td><td style="text-align:center">23</td><td style="text-align:center">56</td><td style="text-align:center">21</td><td style="text-align:center"><span class="badge" style="background:#f59e0b22;color:#f59e0b">60.3%</span></td><td style="text-align:center;">0</td><td style="text-align:center;">0</td><td style="text-align:center;">0</td><td style="text-align:center">6</td><td style="text-align:center;color:#e63c41;font-weight:700">1</td><td style="text-align:center">0.2</td><td style="text-align:center"><span class="badge" style="background:#f59e0b22;color:#f59e0b">-1</span></td></tr><tr><td style="text-align:center"><b>-</b></td><td><div style="display:flex;align-items:center;gap:.35rem"><div class="rb rn">37</div><span style="font-weight:700">Reims</span></div></td><td style="text-align:center"><span class="badge" style="background:rgba(245,158,11,.15);color:#f59e0b">MEI</span></td><td style="text-align:center">136</td><td style="text-align:center;font-weight:700;color:var(--grass)">30</td><td style="text-align:center;font-weight:700;color:var(--grass)">13</td><td style="text-align:center;font-weight:700;color:var(--grass)">43</td><td style="text-align:center;">0</td><td style="text-align:center">80</td><td style="text-align:center">22</td><td style="text-align:center">27</td><td style="text-align:center">58</td><td style="text-align:center">20</td><td style="text-align:center"><span class="badge" style="background:#f59e0b22;color:#f59e0b">55.6%</span></td><td style="text-align:center;">0</td><td style="text-align:center;">0</td><td style="text-align:center;">0</td><td style="text-align:center">12</td><td style="text-align:center;color:#e63c41;font-weight:700">5</td><td style="text-align:center">0.52</td><td style="text-align:center"><span class="badge" style="background:#e63c4122;color:#e63c41">-5</span></td></tr><tr><td style="text-align:center"><b>-</b></td><td><div style="display:flex;align-items:center;gap:.35rem"><div class="rb rn">38</div><span style="font-weight:700">Wagner Melo</span></div></td><td style="text-align:center"><span class="badge" style="background:rgba(230,60,65,.15);color:#e63c41">ATA</span></td><td style="text-align:center">122</td><td style="text-align:center;font-weight:700;color:var(--grass)">25</td><td style="text-align:center;font-weight:700;color:var(--grass)">13</td><td style="text-align:center;font-weight:700;color:var(--grass)">38</td><td style="text-align:center;">0</td><td style="text-align:center">88</td><td style="text-align:center">20</td><td style="text-align:center">8</td><td style="text-align:center">39</td><td style="text-align:center">21</td><td style="text-align:center"><span class="badge" style="background:#5aa81a22;color:#5aa81a">74.4%</span></td><td style="text-align:center;color:#e63c41;font-weight:700">1</td><td style="text-align:center;">0</td><td style="text-align:center;">0</td><td style="text-align:center">10</td><td style="text-align:center;color:#e63c41;font-weight:700">3</td><td style="text-align:center">0.64</td><td style="text-align:center"><span class="badge" style="background:#e63c4122;color:#e63c41">-4</span></td></tr><tr><td style="text-align:center"><b>-</b></td><td><div style="display:flex;align-items:center;gap:.35rem"><div class="rb rn">39</div><span style="font-weight:700">Denilson</span></div></td><td style="text-align:center"><span class="badge" style="background:rgba(14,165,233,.15);color:#0ea5e9">ALA</span></td><td style="text-align:center">120</td><td style="text-align:center;font-weight:700;color:var(--grass)">23</td><td style="text-align:center;font-weight:700;color:var(--grass)">7</td><td style="text-align:center;font-weight:700;color:var(--grass)">30</td><td style="text-align:center;">0</td><td style="text-align:center">68</td><td style="text-align:center">14</td><td style="text-align:center">32</td><td style="text-align:center">54</td><td style="text-align:center">18</td><td style="text-align:center"><span class="badge" style="background:#e63c4122;color:#e63c41">52.8%</span></td><td style="text-align:center;">0</td><td style="text-align:center;">0</td><td style="text-align:center;">0</td><td style="text-align:center">6</td><td style="text-align:center;">0</td><td style="text-align:center">0.43</td><td style="text-align:center"><span class="badge" style="background:#5aa81a22;color:#5aa81a">✅</span></td></tr><tr><td style="text-align:center"><b>-</b></td><td><div style="display:flex;align-items:center;gap:.35rem"><div class="rb rn">40</div><span style="font-weight:700">Leandro Miranda</span></div></td><td style="text-align:center"><span class="badge" style="background:rgba(245,158,11,.15);color:#f59e0b">MEI</span></td><td style="text-align:center">118</td><td style="text-align:center;font-weight:700;color:var(--grass)">13</td><td style="text-align:center;font-weight:700;color:var(--grass)">15</td><td style="text-align:center;font-weight:700;color:var(--grass)">28</td><td style="text-align:center;">0</td><td style="text-align:center">64</td><td style="text-align:center">32</td><td style="text-align:center">19</td><td style="text-align:center">50</td><td style="text-align:center">16</td><td style="text-align:center"><span class="badge" style="background:#f59e0b22;color:#f59e0b">57.5%</span></td><td style="text-align:center;">0</td><td style="text-align:center;">0</td><td style="text-align:center;">0</td><td style="text-align:center">10</td><td style="text-align:center;color:#e63c41;font-weight:700">7</td><td style="text-align:center">0.26</td><td style="text-align:center"><span class="badge" style="background:#e63c4122;color:#e63c41">-7</span></td></tr><tr><td style="text-align:center"><b>-</b></td><td><div style="display:flex;align-items:center;gap:.35rem"><div class="rb rn">41</div><span style="font-weight:700">Netinho</span></div></td><td style="text-align:center"><span class="badge" style="background:rgba(245,158,11,.15);color:#f59e0b">MEI</span></td><td style="text-align:center">110</td><td style="text-align:center;font-weight:700;color:var(--grass)">11</td><td style="text-align:center;font-weight:700;color:var(--grass)">20</td><td style="text-align:center;font-weight:700;color:var(--grass)">31</td><td style="text-align:center;">0</td><td style="text-align:center">72</td><td style="text-align:center">20</td><td style="text-align:center">15</td><td style="text-align:center">43</td><td style="text-align:center">18</td><td style="text-align:center"><span class="badge" style="background:#f59e0b22;color:#f59e0b">62.2%</span></td><td style="text-align:center;">0</td><td style="text-align:center;">0</td><td style="text-align:center;">0</td><td style="text-align:center">5</td><td style="text-align:center;color:#e63c41;font-weight:700">2</td><td style="text-align:center">0.26</td><td style="text-align:center"><span class="badge" style="background:#f59e0b22;color:#f59e0b">-2</span></td></tr><tr><td style="text-align:center"><b>-</b></td><td><div style="display:flex;align-items:center;gap:.35rem"><div class="rb rn">42</div><span style="font-weight:700">Marcelo</span></div></td><td style="text-align:center"><span class="badge" style="background:rgba(245,158,11,.15);color:#f59e0b">MEI</span></td><td style="text-align:center">103</td><td style="text-align:center;font-weight:700;color:var(--grass)">3</td><td style="text-align:center;font-weight:700;color:var(--grass)">9</td><td style="text-align:center;font-weight:700;color:var(--grass)">12</td><td style="text-align:center;">0</td><td style="text-align:center">68</td><td style="text-align:center">10</td><td style="text-align:center">20</td><td style="text-align:center">43</td><td style="text-align:center">18</td><td style="text-align:center"><span class="badge" style="background:#f59e0b22;color:#f59e0b">57%</span></td><td style="text-align:center;">0</td><td style="text-align:center;">0</td><td style="text-align:center;">0</td><td style="text-align:center">5</td><td style="text-align:center;">0</td><td style="text-align:center">0.07</td><td style="text-align:center"><span class="badge" style="background:#5aa81a22;color:#5aa81a">✅</span></td></tr><tr><td style="text-align:center"><b>-</b></td><td><div style="display:flex;align-items:center;gap:.35rem"><div class="rb rn">43</div><span style="font-weight:700">Goleiro - Zé Cabeleira</span></div></td><td style="text-align:center"><span class="badge" style="background:rgba(124,58,237,.15);color:#a78bfa">GOL</span></td><td style="text-align:center">98</td><td style="text-align:center;">0</td><td style="text-align:center;font-weight:700;color:var(--grass)">1</td><td style="text-align:center;font-weight:700;color:var(--grass)">1</td><td style="text-align:center;">0</td><td style="text-align:center">60</td><td style="text-align:center">14</td><td style="text-align:center">18</td><td style="text-align:center">40</td><td style="text-align:center">16</td><td style="text-align:center"><span class="badge" style="background:#f59e0b22;color:#f59e0b">57.5%</span></td><td style="text-align:center;">0</td><td style="text-align:center;">0</td><td style="text-align:center;">0</td><td style="text-align:center">6</td><td style="text-align:center;">0</td><td style="text-align:center">0</td><td style="text-align:center"><span class="badge" style="background:#5aa81a22;color:#5aa81a">✅</span></td></tr><tr><td style="text-align:center"><b>-</b></td><td><div style="display:flex;align-items:center;gap:.35rem"><div class="rb rn">44</div><span style="font-weight:700">Dênio</span></div></td><td style="text-align:center"><span class="badge" style="background:rgba(230,60,65,.15);color:#e63c41">ATA</span></td><td style="text-align:center">95</td><td style="text-align:center;font-weight:700;color:var(--grass)">7</td><td style="text-align:center;font-weight:700;color:var(--grass)">4</td><td style="text-align:center;font-weight:700;color:var(--grass)">11</td><td style="text-align:center;">0</td><td style="text-align:center">52</td><td style="text-align:center">22</td><td style="text-align:center">16</td><td style="text-align:center">39</td><td style="text-align:center">12</td><td style="text-align:center"><span class="badge" style="background:#f59e0b22;color:#f59e0b">57.7%</span></td><td style="text-align:center;">0</td><td style="text-align:center;">0</td><td style="text-align:center;">0</td><td style="text-align:center">7</td><td style="text-align:center;color:#e63c41;font-weight:700">2</td><td style="text-align:center">0.18</td><td style="text-align:center"><span class="badge" style="background:#f59e0b22;color:#f59e0b">-2</span></td></tr><tr><td style="text-align:center"><b>-</b></td><td><div style="display:flex;align-items:center;gap:.35rem"><div class="rb rn">45</div><span style="font-weight:700">Floriano</span></div></td><td style="text-align:center"><span class="badge" style="background:rgba(245,158,11,.15);color:#f59e0b">MEI</span></td><td style="text-align:center">85</td><td style="text-align:center;font-weight:700;color:var(--grass)">9</td><td style="text-align:center;font-weight:700;color:var(--grass)">6</td><td style="text-align:center;font-weight:700;color:var(--grass)">15</td><td style="text-align:center;">0</td><td style="text-align:center">60</td><td style="text-align:center">12</td><td style="text-align:center">12</td><td style="text-align:center">32</td><td style="text-align:center">14</td><td style="text-align:center"><span class="badge" style="background:#5aa81a22;color:#5aa81a">65.6%</span></td><td style="text-align:center;">0</td><td style="text-align:center;">0</td><td style="text-align:center;">0</td><td style="text-align:center">5</td><td style="text-align:center;color:#e63c41;font-weight:700">4</td><td style="text-align:center">0.28</td><td style="text-align:center"><span class="badge" style="background:#e63c4122;color:#e63c41">-4</span></td></tr><tr><td style="text-align:center"><b>-</b></td><td><div style="display:flex;align-items:center;gap:.35rem"><div class="rb rn">46</div><span style="font-weight:700">David Pereira</span></div></td><td style="text-align:center"><span class="badge" style="background:rgba(230,60,65,.15);color:#e63c41">ATA</span></td><td style="text-align:center">70</td><td style="text-align:center;font-weight:700;color:var(--grass)">5</td><td style="text-align:center;font-weight:700;color:var(--grass)">2</td><td style="text-align:center;font-weight:700;color:var(--grass)">7</td><td style="text-align:center;font-weight:700;color:#0ea5e9">6</td><td style="text-align:center">48</td><td style="text-align:center">10</td><td style="text-align:center">7</td><td style="text-align:center">25</td><td style="text-align:center">12</td><td style="text-align:center"><span class="badge" style="background:#5aa81a22;color:#5aa81a">65%</span></td><td style="text-align:center;">0</td><td style="text-align:center;">0</td><td style="text-align:center;">0</td><td style="text-align:center">5</td><td style="text-align:center;">0</td><td style="text-align:center">0.2</td><td style="text-align:center"><span class="badge" style="background:#5aa81a22;color:#5aa81a">✅</span></td></tr><tr><td style="text-align:center"><b>-</b></td><td><div style="display:flex;align-items:center;gap:.35rem"><div class="rb rn">47</div><span style="font-weight:700">Sérgio Ludmer</span></div></td><td style="text-align:center"><span class="badge" style="background:rgba(230,60,65,.15);color:#e63c41">ATA</span></td><td style="text-align:center">59</td><td style="text-align:center;font-weight:700;color:var(--grass)">7</td><td style="text-align:center;font-weight:700;color:var(--grass)">1</td><td style="text-align:center;font-weight:700;color:var(--grass)">8</td><td style="text-align:center;">0</td><td style="text-align:center">32</td><td style="text-align:center">16</td><td style="text-align:center">10</td><td style="text-align:center">26</td><td style="text-align:center">7</td><td style="text-align:center"><span class="badge" style="background:#f59e0b22;color:#f59e0b">55.8%</span></td><td style="text-align:center;color:#e63c41;font-weight:700">1</td><td style="text-align:center;">0</td><td style="text-align:center;">0</td><td style="text-align:center">2</td><td style="text-align:center;">0</td><td style="text-align:center">0.27</td><td style="text-align:center"><span class="badge" style="background:#f59e0b22;color:#f59e0b">-1</span></td></tr><tr><td style="text-align:center"><b>-</b></td><td><div style="display:flex;align-items:center;gap:.35rem"><div class="rb rn">48</div><span style="font-weight:700">Goleiro - Nubank</span></div></td><td style="text-align:center"><span class="badge" style="background:rgba(124,58,237,.15);color:#a78bfa">GOL</span></td><td style="text-align:center">56</td><td style="text-align:center;">0</td><td style="text-align:center;">0</td><td style="text-align:center;">0</td><td style="text-align:center;">0</td><td style="text-align:center">32</td><td style="text-align:center">14</td><td style="text-align:center">8</td><td style="text-align:center">23</td><td style="text-align:center">8</td><td style="text-align:center"><span class="badge" style="background:#f59e0b22;color:#f59e0b">58.7%</span></td><td style="text-align:center;color:#e63c41;font-weight:700">1</td><td style="text-align:center;">0</td><td style="text-align:center;">0</td><td style="text-align:center">3</td><td style="text-align:center;">0</td><td style="text-align:center">0</td><td style="text-align:center"><span class="badge" style="background:#f59e0b22;color:#f59e0b">-1</span></td></tr><tr><td style="text-align:center"><b>-</b></td><td><div style="display:flex;align-items:center;gap:.35rem"><div class="rb rn">49</div><span style="font-weight:700">Gutemberg</span></div></td><td style="text-align:center"><span class="badge" style="background:rgba(230,60,65,.15);color:#e63c41">ATA</span></td><td style="text-align:center">53</td><td style="text-align:center;font-weight:700;color:var(--grass)">2</td><td style="text-align:center;font-weight:700;color:var(--grass)">2</td><td style="text-align:center;font-weight:700;color:var(--grass)">4</td><td style="text-align:center;font-weight:700;color:#0ea5e9">7</td><td style="text-align:center">36</td><td style="text-align:center">8</td><td style="text-align:center">6</td><td style="text-align:center">19</td><td style="text-align:center">9</td><td style="text-align:center"><span class="badge" style="background:#5aa81a22;color:#5aa81a">65.8%</span></td><td style="text-align:center;">0</td><td style="text-align:center;">0</td><td style="text-align:center;">0</td><td style="text-align:center">4</td><td style="text-align:center;color:#e63c41;font-weight:700">1</td><td style="text-align:center">0.11</td><td style="text-align:center"><span class="badge" style="background:#f59e0b22;color:#f59e0b">-1</span></td></tr><tr><td style="text-align:center"><b>-</b></td><td><div style="display:flex;align-items:center;gap:.35rem"><div class="rb rn">50</div><span style="font-weight:700">Jorge</span></div></td><td style="text-align:center"><span class="badge" style="background:rgba(14,165,233,.15);color:#0ea5e9">ZAG</span></td><td style="text-align:center">52</td><td style="text-align:center;">0</td><td style="text-align:center;font-weight:700;color:var(--grass)">1</td><td style="text-align:center;font-weight:700;color:var(--grass)">1</td><td style="text-align:center;font-weight:700;color:#0ea5e9">6</td><td style="text-align:center">28</td><td style="text-align:center">12</td><td style="text-align:center">9</td><td style="text-align:center">22</td><td style="text-align:center">7</td><td style="text-align:center"><span class="badge" style="background:#f59e0b22;color:#f59e0b">55.7%</span></td><td style="text-align:center;">0</td><td style="text-align:center;">0</td><td style="text-align:center;">0</td><td style="text-align:center">5</td><td style="text-align:center;color:#e63c41;font-weight:700">2</td><td style="text-align:center">0</td><td style="text-align:center"><span class="badge" style="background:#f59e0b22;color:#f59e0b">-2</span></td></tr></tbody></table></div>
      <div style="padding:.6rem 1rem;border-top:1px solid var(--border);display:flex;align-items:center;justify-content:space-between;flex-wrap:wrap;gap:.5rem">
        <span id="tInfo" style="font-size:.72rem;color:var(--muted)">1–50 de 56 jogadores</span>
        <div id="tPag" style="display:flex;gap:.3rem;flex-wrap:wrap"><button class="btn bp" style="padding:4px 8px;font-size:.71rem" onclick="renderTable(1)">1</button><button class="btn bg2" style="padding:4px 8px;font-size:.71rem" onclick="renderTable(2)">2</button></div>
      </div>
    </div>
  </div>

  <!-- ══ SELEÇÃO PEREBAS DO ANO ══ -->
  <div id="pjogos" class="panel">
    <div class="card" style="padding:1.1rem">
      <div class="cf"><p class="sec">🗓️ Jogos do ano</p><div class="cf-right"><span id="jgStatus" class="jg-status">Carregando…</span></div></div>
      <div id="jgAnos" class="jg-anos"></div>
      <div id="jgConteudo"></div>
    </div>
  </div>
  <div id="pselecao" class="panel">
    <div style="display:grid;grid-template-columns:1fr 1fr;gap:1.1rem">

      <!-- Coluna 1: Campo -->
      <div class="card" style="padding:1.1rem">
        <div class="cf">
          <p class="sec">🏆 Seleção Perebas do Ano</p>
          <div class="cf-right"><span style="font-size:.68rem;color:var(--muted)">Top 7 por IEG · atualiza com os filtros</span></div>
        </div>

        <!-- Campo Fut7 perspectiva angular -->
        <div class="campo-wrapper" id="selCampo">
          <svg viewBox="0 0 380 520" xmlns="http://www.w3.org/2000/svg">
            <defs>
              <!-- Listras do gramado alternadas -->
              <pattern id="gr" x="0" y="0" width="38" height="520" patternUnits="userSpaceOnUse">
                <rect width="19" height="520" fill="#5aa81a"></rect>
                <rect x="19" width="19" height="520" fill="#3f7d10"></rect>
              </pattern>
            </defs>
            <!-- Gramado -->
            <rect width="380" height="520" fill="url(#gr)"></rect>
            <!-- Linha externa -->
            <rect x="16" y="14" width="348" height="492" fill="none" stroke="white" stroke-width="2.5" rx="2"></rect>
            <!-- Linha do meio -->
            <line x1="16" y1="260" x2="364" y2="260" stroke="white" stroke-width="2"></line>
            <!-- Círculo central -->
            <circle cx="190" cy="260" r="46" fill="none" stroke="white" stroke-width="2"></circle>
            <circle cx="190" cy="260" r="3" fill="white"></circle>
            <!-- GOL superior -->
            <rect x="130" y="14" width="120" height="40" fill="none" stroke="white" stroke-width="2"></rect>
            <rect x="155" y="14" width="70" height="22" fill="none" stroke="white" stroke-width="1.5"></rect>
            <!-- Trave superior -->
            <rect x="124" y="8" width="132" height="10" rx="2" fill="rgba(230,230,230,.95)" stroke="white" stroke-width="1.5"></rect>
            <!-- Ponto pênalti superior -->
            <circle cx="190" cy="80" r="3" fill="white"></circle>
            <!-- Arco superior -->
            <path d="M130,54 Q190,96 250,54" fill="none" stroke="white" stroke-width="1.5"></path>
            <!-- GOL inferior -->
            <rect x="130" y="466" width="120" height="40" fill="none" stroke="white" stroke-width="2"></rect>
            <rect x="155" y="484" width="70" height="22" fill="none" stroke="white" stroke-width="1.5"></rect>
            <!-- Trave inferior -->
            <rect x="124" y="502" width="132" height="10" rx="2" fill="rgba(230,230,230,.95)" stroke="white" stroke-width="1.5"></rect>
            <!-- Ponto pênalti inferior -->
            <circle cx="190" cy="440" r="3" fill="white"></circle>
            <!-- Arco inferior -->
            <path d="M130,466 Q190,424 250,466" fill="none" stroke="white" stroke-width="1.5"></path>
            <!-- Cantos -->
            <path d="M16,30 Q16,14 32,14" fill="none" stroke="white" stroke-width="1.5"></path>
            <path d="M348,14 Q364,14 364,30" fill="none" stroke="white" stroke-width="1.5"></path>
            <path d="M16,490 Q16,506 32,506" fill="none" stroke="white" stroke-width="1.5"></path>
            <path d="M364,490 Q364,506 348,506" fill="none" stroke="white" stroke-width="1.5"></path>
            <!-- Labels das zonas (sutil) -->
            <text x="190" y="178" text-anchor="middle" fill="rgba(255,255,255,.28)" font-size="15" font-weight="900" font-family="Arial" letter-spacing="4">3 ZAGUEIROS</text>
            <text x="190" y="263" text-anchor="middle" fill="rgba(255,255,255,.28)" font-size="15" font-weight="900" font-family="Arial" letter-spacing="4">2 MEIO CAMPO</text>
            <text x="190" y="368" text-anchor="middle" fill="rgba(255,255,255,.28)" font-size="15" font-weight="900" font-family="Arial" letter-spacing="4">2 ATACANTES</text>
          </svg>
          <div class="campo-overlay">
          <!-- GOL fixo ao fundo — preenchido dinamicamente por renderSelecao() -->
          <div class="jcard gol" id="jGol" style="left:50%;top:7%"><div class="jcard-avatar" style="width:34px;height:34px;font-size:.42rem;background:linear-gradient(145deg,#7c3aed,#a78bfa)">Wesley<div class="jcard-num">1</div></div><div class="jcard-nome" style="font-size:.48rem">Wesley</div><div class="jcard-pos">GOL · IEG 33</div></div>
          <!-- ZAG-E -->
          <div class="jcard zag" id="jZagE" style="left:17%;top:30%"><div class="jcard-avatar">Geromel<div class="jcard-num">4</div></div><div class="jcard-nome">Geromel</div><div class="jcard-pos">ZAG · IEG 61</div><div class="jcard-stat">ZMV 76 · 64%</div></div>
          <!-- ZAG-C -->
          <div class="jcard zag" id="jZagC" style="left:50%;top:30%"><div class="jcard-avatar">Jubrant<div class="jcard-num">3</div></div><div class="jcard-nome">Jubrant</div><div class="jcard-pos">ALA · IEG 67</div><div class="jcard-stat">ZMV 51 · 60.8%</div></div>
          <!-- ZAG-D -->
          <div class="jcard zag" id="jZagD" style="left:83%;top:30%"><div class="jcard-avatar">Nestor<div class="jcard-num">5</div></div><div class="jcard-nome">Nestor</div><div class="jcard-pos">ZAG · IEG 51</div><div class="jcard-stat">ZMV 27 · 59.4%</div></div>
          <!-- MEI-E -->
          <div class="jcard meia" id="jMeiE" style="left:28%;top:51%"><div class="jcard-avatar">Theo<div class="jcard-num">6</div></div><div class="jcard-nome">Theo</div><div class="jcard-pos">MEI · IEG 68</div><div class="jcard-stat">61.1% · IEG 68</div></div>
          <!-- MEI-D -->
          <div class="jcard meia" id="jMeiD" style="left:72%;top:51%"><div class="jcard-avatar">Júnior<div class="jcard-num">7</div></div><div class="jcard-nome">Júnior</div><div class="jcard-pos">MEI · IEG 37</div><div class="jcard-stat">56.4% · IEG 37</div></div>
          <!-- ATA-E -->
          <div class="jcard ata" id="jAtaE" style="left:32%;top:71%"><div class="jcard-avatar">Elvis<div class="jcard-num">1</div></div><div class="jcard-nome">Elvis</div><div class="jcard-pos">ATA · IEG 79</div><div class="jcard-stat">240G · 168AS</div></div>
          <!-- ATA-D -->
          <div class="jcard ata" id="jAtaD" style="left:68%;top:71%"><div class="jcard-avatar">Bruno<div class="jcard-num">2</div></div><div class="jcard-nome">Bruno Marcel</div><div class="jcard-pos">ATA · IEG 70</div><div class="jcard-stat">217G · 138AS</div></div>
          </div><!-- /.campo-overlay -->
        </div>

        <!-- Legenda -->
        <div style="display:flex;gap:.5rem;flex-wrap:wrap;margin-top:.65rem;justify-content:center">
          <span style="display:inline-flex;align-items:center;gap:.3rem;font-size:.65rem"><span style="width:9px;height:9px;border-radius:50%;background:linear-gradient(135deg,#7c3aed,#a78bfa);display:inline-block"></span>Goleiro</span>
          <span style="display:inline-flex;align-items:center;gap:.3rem;font-size:.65rem"><span style="width:9px;height:9px;border-radius:50%;background:linear-gradient(135deg,#0369a1,#0ea5e9);display:inline-block"></span>Zag/Ala</span>
          <span style="display:inline-flex;align-items:center;gap:.3rem;font-size:.65rem"><span style="width:9px;height:9px;border-radius:50%;background:linear-gradient(135deg,#b45309,#f59e0b);display:inline-block"></span>Meia</span>
          <span style="display:inline-flex;align-items:center;gap:.3rem;font-size:.65rem"><span style="width:9px;height:9px;border-radius:50%;background:linear-gradient(135deg,#b91c1c,#e63c41);display:inline-block"></span>Atacante</span>
        </div>
      </div>

      <!-- Coluna 2: Ranking IEG -->
      <div class="card" style="padding:1.1rem">
        <div class="cf"><p class="sec">🏅 Ranking IEG — Seleção do Ano</p></div>
        <div style="background:rgba(91,108,255,.08);border:1px solid rgba(91,108,255,.2);border-radius:10px;padding:.65rem .8rem;margin-bottom:.75rem;font-size:.72rem;line-height:1.6;color:var(--muted)">
          <p style="font-weight:800;color:var(--grass);margin-bottom:.25rem">📐 Metodologia de Seleção</p>
          <p>IEG: Pontuação (30%) · G+AS (20%) · Aproveit. (20%) · ZMV (10%) · Disciplina (10%) · Presença (10%)</p>
          <p style="margin-top:.3rem">Os <b>7 melhores</b> são escalados automaticamente: <b>3</b> Zag/Ala · <b>2</b> Meias · <b>2</b> Atacantes</p>
        </div>
        <div class="sel-ranking" id="selRanking"><div class="sel-rank-item" style="border-color:var(--grass);background:rgba(91,108,255,.08)">
      <div class="sel-rank-pos r1" style="background:#f59e0b;color:#000">1</div>
      <span class="sel-rank-nome">Elvis</span><span style="padding:1px 5px;border-radius:6px;font-size:.56rem;font-weight:700;background:rgba(230,60,65,.15);color:#e63c41;">ATA</span>
      <span class="sel-rank-badge">⚡ ATA</span>
      <span class="sel-rank-score">IEG 79</span>
    </div><div class="sel-rank-item" style="border-color:var(--grass);background:rgba(91,108,255,.08)">
      <div class="sel-rank-pos r2" style="background:#94a3b8;color:#000">2</div>
      <span class="sel-rank-nome">Bruno Marcel</span><span style="padding:1px 5px;border-radius:6px;font-size:.56rem;font-weight:700;background:rgba(230,60,65,.15);color:#e63c41;">ATA</span>
      <span class="sel-rank-badge">⚡ ATA</span>
      <span class="sel-rank-score">IEG 70</span>
    </div><div class="sel-rank-item" style="border-color:var(--grass);background:rgba(91,108,255,.08)">
      <div class="sel-rank-pos r3" style="background:#cd7f32;color:#000">3</div>
      <span class="sel-rank-nome">Theo</span><span style="padding:1px 5px;border-radius:6px;font-size:.56rem;font-weight:700;background:rgba(245,158,11,.15);color:#f59e0b;">MEI</span>
      <span class="sel-rank-badge">🎯 MEI</span>
      <span class="sel-rank-score">IEG 68</span>
    </div><div class="sel-rank-item" style="border-color:var(--grass);background:rgba(91,108,255,.08)">
      <div class="sel-rank-pos rn" style="background:var(--grass);color:#fff">4</div>
      <span class="sel-rank-nome">Jubrant</span><span style="padding:1px 5px;border-radius:6px;font-size:.56rem;font-weight:700;background:rgba(14,165,233,.15);color:#0ea5e9;">ALA</span>
      <span class="sel-rank-badge">🛡️ ALA</span>
      <span class="sel-rank-score">IEG 67</span>
    </div><div class="sel-rank-item" style="border-color:var(--grass);background:rgba(91,108,255,.08)">
      <div class="sel-rank-pos rn" style="background:var(--grass);color:#fff">5</div>
      <span class="sel-rank-nome">Geromel</span><span style="padding:1px 5px;border-radius:6px;font-size:.56rem;font-weight:700;background:rgba(14,165,233,.15);color:#0ea5e9;">ZAG</span>
      <span class="sel-rank-badge">🛡️ ZAG</span>
      <span class="sel-rank-score">IEG 61</span>
    </div><div class="sel-rank-item" style="">
      <div class="sel-rank-pos rn" style="background:var(--grass);color:#fff">6</div>
      <span class="sel-rank-nome">Chico Gol</span><span style="padding:1px 5px;border-radius:6px;font-size:.56rem;font-weight:700;background:rgba(230,60,65,.15);color:#e63c41;">ATA</span>
      
      <span class="sel-rank-score">IEG 61</span>
    </div><div class="sel-rank-item" style="border-color:var(--grass);background:rgba(91,108,255,.08)">
      <div class="sel-rank-pos rn" style="background:var(--grass);color:#fff">7</div>
      <span class="sel-rank-nome">Nestor</span><span style="padding:1px 5px;border-radius:6px;font-size:.56rem;font-weight:700;background:rgba(14,165,233,.15);color:#0ea5e9;">ZAG</span>
      <span class="sel-rank-badge">🛡️ ZAG</span>
      <span class="sel-rank-score">IEG 51</span>
    </div><div class="sel-rank-item" style="">
      <div class="sel-rank-pos rn" style="background:var(--grass);color:#fff">8</div>
      <span class="sel-rank-nome">MM</span><span style="padding:1px 5px;border-radius:6px;font-size:.56rem;font-weight:700;background:rgba(230,60,65,.15);color:#e63c41;">ATA</span>
      
      <span class="sel-rank-score">IEG 47</span>
    </div><div class="sel-rank-item" style="">
      <div class="sel-rank-pos rn" style="background:var(--grass);color:#fff">9</div>
      <span class="sel-rank-nome">Eduardo</span><span style="padding:1px 5px;border-radius:6px;font-size:.56rem;font-weight:700;background:rgba(14,165,233,.15);color:#0ea5e9;">ZAG</span>
      
      <span class="sel-rank-score">IEG 46</span>
    </div><div class="sel-rank-item" style="">
      <div class="sel-rank-pos rn" style="background:var(--grass);color:#fff">10</div>
      <span class="sel-rank-nome">Marcos SR</span><span style="padding:1px 5px;border-radius:6px;font-size:.56rem;font-weight:700;background:rgba(14,165,233,.15);color:#0ea5e9;">ALA</span>
      
      <span class="sel-rank-score">IEG 43</span>
    </div><div class="sel-rank-item" style="">
      <div class="sel-rank-pos rn" style="background:var(--grass);color:#fff">11</div>
      <span class="sel-rank-nome">Guedes</span><span style="padding:1px 5px;border-radius:6px;font-size:.56rem;font-weight:700;background:rgba(14,165,233,.15);color:#0ea5e9;">ZAG</span>
      
      <span class="sel-rank-score">IEG 43</span>
    </div><div class="sel-rank-item" style="">
      <div class="sel-rank-pos rn" style="background:var(--grass);color:#fff">12</div>
      <span class="sel-rank-nome">Juliano</span><span style="padding:1px 5px;border-radius:6px;font-size:.56rem;font-weight:700;background:rgba(14,165,233,.15);color:#0ea5e9;">ALA</span>
      
      <span class="sel-rank-score">IEG 40</span>
    </div><div class="sel-rank-item" style="">
      <div class="sel-rank-pos rn" style="background:var(--grass);color:#fff">13</div>
      <span class="sel-rank-nome">Neto</span><span style="padding:1px 5px;border-radius:6px;font-size:.56rem;font-weight:700;background:rgba(230,60,65,.15);color:#e63c41;">ATA</span>
      
      <span class="sel-rank-score">IEG 39</span>
    </div><div class="sel-rank-item" style="border-color:var(--grass);background:rgba(91,108,255,.08)">
      <div class="sel-rank-pos rn" style="background:var(--grass);color:#fff">14</div>
      <span class="sel-rank-nome">Júnior</span><span style="padding:1px 5px;border-radius:6px;font-size:.56rem;font-weight:700;background:rgba(245,158,11,.15);color:#f59e0b;">MEI</span>
      <span class="sel-rank-badge">🎯 MEI</span>
      <span class="sel-rank-score">IEG 37</span>
    </div><div class="sel-rank-item" style="">
      <div class="sel-rank-pos rn" style="background:var(--grass);color:#fff">15</div>
      <span class="sel-rank-nome">Leandro Sampaio</span><span style="padding:1px 5px;border-radius:6px;font-size:.56rem;font-weight:700;background:rgba(14,165,233,.15);color:#0ea5e9;">ZAG</span>
      
      <span class="sel-rank-score">IEG 36</span>
    </div><div class="sel-rank-item" style="">
      <div class="sel-rank-pos rn" style="background:var(--grass);color:#fff">16</div>
      <span class="sel-rank-nome">Álvaro</span><span style="padding:1px 5px;border-radius:6px;font-size:.56rem;font-weight:700;background:rgba(14,165,233,.15);color:#0ea5e9;">ZAG</span>
      
      <span class="sel-rank-score">IEG 35</span>
    </div><div class="sel-rank-item" style="">
      <div class="sel-rank-pos rn" style="background:var(--grass);color:#fff">17</div>
      <span class="sel-rank-nome">Sodré</span><span style="padding:1px 5px;border-radius:6px;font-size:.56rem;font-weight:700;background:rgba(230,60,65,.15);color:#e63c41;">ATA</span>
      
      <span class="sel-rank-score">IEG 33</span>
    </div><div class="sel-rank-item" style="border-color:var(--grass);background:rgba(91,108,255,.08)">
      <div class="sel-rank-pos rn" style="background:var(--grass);color:#fff">18</div>
      <span class="sel-rank-nome">Goleiro - Wesley</span><span style="padding:1px 5px;border-radius:6px;font-size:.56rem;font-weight:700;background:rgba(124,58,237,.15);color:#a78bfa;">GOL</span>
      <span class="sel-rank-badge">🥅 GOL</span>
      <span class="sel-rank-score">IEG 33</span>
    </div><div class="sel-rank-item" style="">
      <div class="sel-rank-pos rn" style="background:var(--grass);color:#fff">19</div>
      <span class="sel-rank-nome">Mauricinho</span><span style="padding:1px 5px;border-radius:6px;font-size:.56rem;font-weight:700;background:rgba(245,158,11,.15);color:#f59e0b;">MEI</span>
      
      <span class="sel-rank-score">IEG 33</span>
    </div><div class="sel-rank-item" style="">
      <div class="sel-rank-pos rn" style="background:var(--grass);color:#fff">20</div>
      <span class="sel-rank-nome">Aldo</span><span style="padding:1px 5px;border-radius:6px;font-size:.56rem;font-weight:700;background:rgba(230,60,65,.15);color:#e63c41;">ATA</span>
      
      <span class="sel-rank-score">IEG 32</span>
    </div><div class="sel-rank-item" style="">
      <div class="sel-rank-pos rn" style="background:var(--grass);color:#fff">21</div>
      <span class="sel-rank-nome">Victor Uchôa</span><span style="padding:1px 5px;border-radius:6px;font-size:.56rem;font-weight:700;background:rgba(14,165,233,.15);color:#0ea5e9;">ZAG</span>
      
      <span class="sel-rank-score">IEG 32</span>
    </div><div class="sel-rank-item" style="">
      <div class="sel-rank-pos rn" style="background:var(--grass);color:#fff">22</div>
      <span class="sel-rank-nome">Ronaldo</span><span style="padding:1px 5px;border-radius:6px;font-size:.56rem;font-weight:700;background:rgba(230,60,65,.15);color:#e63c41;">ATA</span>
      
      <span class="sel-rank-score">IEG 32</span>
    </div><div class="sel-rank-item" style="">
      <div class="sel-rank-pos rn" style="background:var(--grass);color:#fff">23</div>
      <span class="sel-rank-nome">Goleiro - Berg</span><span style="padding:1px 5px;border-radius:6px;font-size:.56rem;font-weight:700;background:rgba(124,58,237,.15);color:#a78bfa;">GOL</span>
      
      <span class="sel-rank-score">IEG 32</span>
    </div><div class="sel-rank-item" style="">
      <div class="sel-rank-pos rn" style="background:var(--grass);color:#fff">24</div>
      <span class="sel-rank-nome">Goleiro - Muralha</span><span style="padding:1px 5px;border-radius:6px;font-size:.56rem;font-weight:700;background:rgba(124,58,237,.15);color:#a78bfa;">GOL</span>
      
      <span class="sel-rank-score">IEG 31</span>
    </div><div class="sel-rank-item" style="">
      <div class="sel-rank-pos rn" style="background:var(--grass);color:#fff">25</div>
      <span class="sel-rank-nome">Régis</span><span style="padding:1px 5px;border-radius:6px;font-size:.56rem;font-weight:700;background:rgba(14,165,233,.15);color:#0ea5e9;">ZAG</span>
      
      <span class="sel-rank-score">IEG 31</span>
    </div><div class="sel-rank-item" style="">
      <div class="sel-rank-pos rn" style="background:var(--grass);color:#fff">26</div>
      <span class="sel-rank-nome">Leudes</span><span style="padding:1px 5px;border-radius:6px;font-size:.56rem;font-weight:700;background:rgba(245,158,11,.15);color:#f59e0b;">MEI</span>
      
      <span class="sel-rank-score">IEG 31</span>
    </div><div class="sel-rank-item" style="">
      <div class="sel-rank-pos rn" style="background:var(--grass);color:#fff">27</div>
      <span class="sel-rank-nome">Emanuel</span><span style="padding:1px 5px;border-radius:6px;font-size:.56rem;font-weight:700;background:rgba(245,158,11,.15);color:#f59e0b;">MEI</span>
      
      <span class="sel-rank-score">IEG 30</span>
    </div><div class="sel-rank-item" style="">
      <div class="sel-rank-pos rn" style="background:var(--grass);color:#fff">28</div>
      <span class="sel-rank-nome">Alberlan</span><span style="padding:1px 5px;border-radius:6px;font-size:.56rem;font-weight:700;background:rgba(14,165,233,.15);color:#0ea5e9;">ALA</span>
      
      <span class="sel-rank-score">IEG 30</span>
    </div><div class="sel-rank-item" style="">
      <div class="sel-rank-pos rn" style="background:var(--grass);color:#fff">29</div>
      <span class="sel-rank-nome">Carluxo</span><span style="padding:1px 5px;border-radius:6px;font-size:.56rem;font-weight:700;background:rgba(14,165,233,.15);color:#0ea5e9;">ZAG</span>
      
      <span class="sel-rank-score">IEG 29</span>
    </div><div class="sel-rank-item" style="">
      <div class="sel-rank-pos rn" style="background:var(--grass);color:#fff">30</div>
      <span class="sel-rank-nome">Vinicius</span><span style="padding:1px 5px;border-radius:6px;font-size:.56rem;font-weight:700;background:rgba(14,165,233,.15);color:#0ea5e9;">ZAG</span>
      
      <span class="sel-rank-score">IEG 29</span>
    </div><div class="sel-rank-item" style="">
      <div class="sel-rank-pos rn" style="background:var(--grass);color:#fff">31</div>
      <span class="sel-rank-nome">Vagner Paes</span><span style="padding:1px 5px;border-radius:6px;font-size:.56rem;font-weight:700;background:rgba(230,60,65,.15);color:#e63c41;">ATA</span>
      
      <span class="sel-rank-score">IEG 28</span>
    </div><div class="sel-rank-item" style="">
      <div class="sel-rank-pos rn" style="background:var(--grass);color:#fff">32</div>
      <span class="sel-rank-nome">Goleiro - Alan</span><span style="padding:1px 5px;border-radius:6px;font-size:.56rem;font-weight:700;background:rgba(124,58,237,.15);color:#a78bfa;">GOL</span>
      
      <span class="sel-rank-score">IEG 28</span>
    </div><div class="sel-rank-item" style="">
      <div class="sel-rank-pos rn" style="background:var(--grass);color:#fff">33</div>
      <span class="sel-rank-nome">Marcos Correia</span><span style="padding:1px 5px;border-radius:6px;font-size:.56rem;font-weight:700;background:rgba(245,158,11,.15);color:#f59e0b;">MEI</span>
      
      <span class="sel-rank-score">IEG 28</span>
    </div><div class="sel-rank-item" style="">
      <div class="sel-rank-pos rn" style="background:var(--grass);color:#fff">34</div>
      <span class="sel-rank-nome">Wagner Melo</span><span style="padding:1px 5px;border-radius:6px;font-size:.56rem;font-weight:700;background:rgba(230,60,65,.15);color:#e63c41;">ATA</span>
      
      <span class="sel-rank-score">IEG 28</span>
    </div><div class="sel-rank-item" style="">
      <div class="sel-rank-pos rn" style="background:var(--grass);color:#fff">35</div>
      <span class="sel-rank-nome">Pedro</span><span style="padding:1px 5px;border-radius:6px;font-size:.56rem;font-weight:700;background:rgba(230,60,65,.15);color:#e63c41;">ATA</span>
      
      <span class="sel-rank-score">IEG 27</span>
    </div><div class="sel-rank-item" style="">
      <div class="sel-rank-pos rn" style="background:var(--grass);color:#fff">36</div>
      <span class="sel-rank-nome">David Pereira</span><span style="padding:1px 5px;border-radius:6px;font-size:.56rem;font-weight:700;background:rgba(230,60,65,.15);color:#e63c41;">ATA</span>
      
      <span class="sel-rank-score">IEG 27</span>
    </div><div class="sel-rank-item" style="">
      <div class="sel-rank-pos rn" style="background:var(--grass);color:#fff">37</div>
      <span class="sel-rank-nome">Denilson</span><span style="padding:1px 5px;border-radius:6px;font-size:.56rem;font-weight:700;background:rgba(14,165,233,.15);color:#0ea5e9;">ALA</span>
      
      <span class="sel-rank-score">IEG 26</span>
    </div><div class="sel-rank-item" style="">
      <div class="sel-rank-pos rn" style="background:var(--grass);color:#fff">38</div>
      <span class="sel-rank-nome">Netinho</span><span style="padding:1px 5px;border-radius:6px;font-size:.56rem;font-weight:700;background:rgba(245,158,11,.15);color:#f59e0b;">MEI</span>
      
      <span class="sel-rank-score">IEG 26</span>
    </div><div class="sel-rank-item" style="">
      <div class="sel-rank-pos rn" style="background:var(--grass);color:#fff">39</div>
      <span class="sel-rank-nome">Marcelo</span><span style="padding:1px 5px;border-radius:6px;font-size:.56rem;font-weight:700;background:rgba(245,158,11,.15);color:#f59e0b;">MEI</span>
      
      <span class="sel-rank-score">IEG 26</span>
    </div><div class="sel-rank-item" style="">
      <div class="sel-rank-pos rn" style="background:var(--grass);color:#fff">40</div>
      <span class="sel-rank-nome">Diogo Leão</span><span style="padding:1px 5px;border-radius:6px;font-size:.56rem;font-weight:700;background:rgba(245,158,11,.15);color:#f59e0b;">MEI</span>
      
      <span class="sel-rank-score">IEG 25</span>
    </div><div class="sel-rank-item" style="">
      <div class="sel-rank-pos rn" style="background:var(--grass);color:#fff">41</div>
      <span class="sel-rank-nome">Reims</span><span style="padding:1px 5px;border-radius:6px;font-size:.56rem;font-weight:700;background:rgba(245,158,11,.15);color:#f59e0b;">MEI</span>
      
      <span class="sel-rank-score">IEG 25</span>
    </div><div class="sel-rank-item" style="">
      <div class="sel-rank-pos rn" style="background:var(--grass);color:#fff">42</div>
      <span class="sel-rank-nome">Goleiro - Zé Cabeleira</span><span style="padding:1px 5px;border-radius:6px;font-size:.56rem;font-weight:700;background:rgba(124,58,237,.15);color:#a78bfa;">GOL</span>
      
      <span class="sel-rank-score">IEG 25</span>
    </div><div class="sel-rank-item" style="">
      <div class="sel-rank-pos rn" style="background:var(--grass);color:#fff">43</div>
      <span class="sel-rank-nome">Gutemberg</span><span style="padding:1px 5px;border-radius:6px;font-size:.56rem;font-weight:700;background:rgba(230,60,65,.15);color:#e63c41;">ATA</span>
      
      <span class="sel-rank-score">IEG 25</span>
    </div><div class="sel-rank-item" style="">
      <div class="sel-rank-pos rn" style="background:var(--grass);color:#fff">44</div>
      <span class="sel-rank-nome">Ugo</span><span style="padding:1px 5px;border-radius:6px;font-size:.56rem;font-weight:700;background:rgba(14,165,233,.15);color:#0ea5e9;">ZAG</span>
      
      <span class="sel-rank-score">IEG 24</span>
    </div><div class="sel-rank-item" style="">
      <div class="sel-rank-pos rn" style="background:var(--grass);color:#fff">45</div>
      <span class="sel-rank-nome">Dênio</span><span style="padding:1px 5px;border-radius:6px;font-size:.56rem;font-weight:700;background:rgba(230,60,65,.15);color:#e63c41;">ATA</span>
      
      <span class="sel-rank-score">IEG 24</span>
    </div><div class="sel-rank-item" style="">
      <div class="sel-rank-pos rn" style="background:var(--grass);color:#fff">46</div>
      <span class="sel-rank-nome">Floriano</span><span style="padding:1px 5px;border-radius:6px;font-size:.56rem;font-weight:700;background:rgba(245,158,11,.15);color:#f59e0b;">MEI</span>
      
      <span class="sel-rank-score">IEG 24</span>
    </div><div class="sel-rank-item" style="">
      <div class="sel-rank-pos rn" style="background:var(--grass);color:#fff">47</div>
      <span class="sel-rank-nome">Leilton</span><span style="padding:1px 5px;border-radius:6px;font-size:.56rem;font-weight:700;background:rgba(14,165,233,.15);color:#0ea5e9;">ZAG</span>
      
      <span class="sel-rank-score">IEG 24</span>
    </div><div class="sel-rank-item" style="">
      <div class="sel-rank-pos rn" style="background:var(--grass);color:#fff">48</div>
      <span class="sel-rank-nome">Sérgio Ludmer</span><span style="padding:1px 5px;border-radius:6px;font-size:.56rem;font-weight:700;background:rgba(230,60,65,.15);color:#e63c41;">ATA</span>
      
      <span class="sel-rank-score">IEG 23</span>
    </div><div class="sel-rank-item" style="">
      <div class="sel-rank-pos rn" style="background:var(--grass);color:#fff">49</div>
      <span class="sel-rank-nome">Goleiro - Nubank</span><span style="padding:1px 5px;border-radius:6px;font-size:.56rem;font-weight:700;background:rgba(124,58,237,.15);color:#a78bfa;">GOL</span>
      
      <span class="sel-rank-score">IEG 23</span>
    </div><div class="sel-rank-item" style="">
      <div class="sel-rank-pos rn" style="background:var(--grass);color:#fff">50</div>
      <span class="sel-rank-nome">Gabriel Neves</span><span style="padding:1px 5px;border-radius:6px;font-size:.56rem;font-weight:700;background:rgba(230,60,65,.15);color:#e63c41;">ATA</span>
      
      <span class="sel-rank-score">IEG 23</span>
    </div><div class="sel-rank-item" style="">
      <div class="sel-rank-pos rn" style="background:var(--grass);color:#fff">51</div>
      <span class="sel-rank-nome">Goleiro - Bruno</span><span style="padding:1px 5px;border-radius:6px;font-size:.56rem;font-weight:700;background:rgba(124,58,237,.15);color:#a78bfa;">GOL</span>
      
      <span class="sel-rank-score">IEG 23</span>
    </div><div class="sel-rank-item" style="">
      <div class="sel-rank-pos rn" style="background:var(--grass);color:#fff">52</div>
      <span class="sel-rank-nome">Goleiro - Douglas Irmão Ricardo</span><span style="padding:1px 5px;border-radius:6px;font-size:.56rem;font-weight:700;background:rgba(124,58,237,.15);color:#a78bfa;">GOL</span>
      
      <span class="sel-rank-score">IEG 23</span>
    </div><div class="sel-rank-item" style="">
      <div class="sel-rank-pos rn" style="background:var(--grass);color:#fff">53</div>
      <span class="sel-rank-nome">Leandro Miranda</span><span style="padding:1px 5px;border-radius:6px;font-size:.56rem;font-weight:700;background:rgba(245,158,11,.15);color:#f59e0b;">MEI</span>
      
      <span class="sel-rank-score">IEG 22</span>
    </div><div class="sel-rank-item" style="">
      <div class="sel-rank-pos rn" style="background:var(--grass);color:#fff">54</div>
      <span class="sel-rank-nome">Jorge</span><span style="padding:1px 5px;border-radius:6px;font-size:.56rem;font-weight:700;background:rgba(14,165,233,.15);color:#0ea5e9;">ZAG</span>
      
      <span class="sel-rank-score">IEG 22</span>
    </div><div class="sel-rank-item" style="">
      <div class="sel-rank-pos rn" style="background:var(--grass);color:#fff">55</div>
      <span class="sel-rank-nome">Flávio Augusto</span><span style="padding:1px 5px;border-radius:6px;font-size:.56rem;font-weight:700;background:rgba(230,60,65,.15);color:#e63c41;">ATA</span>
      
      <span class="sel-rank-score">IEG 21</span>
    </div><div class="sel-rank-item" style="">
      <div class="sel-rank-pos rn" style="background:var(--grass);color:#fff">56</div>
      <span class="sel-rank-nome">José Augusto - Guto</span><span style="padding:1px 5px;border-radius:6px;font-size:.56rem;font-weight:700;background:rgba(14,165,233,.15);color:#0ea5e9;">ALA</span>
      
      <span class="sel-rank-score">IEG 10</span>
    </div></div>
      </div>
    </div>
  </div>

  </div>

<script>
// ════════════════════════════════════════════
// EMBEDDED DATA — Parebas 2024 · 2025 · 2026
// ════════════════════════════════════════════
const EMBEDDED=[
{ano:2024,col:1,nome:"Jubrant",pos:"ALA",pts:374,g:30,as:58,gas:88,zmv:20,v4:232,e2:60,d1:54,pj:142,pg:60,aprov:60.9,cam:4,caz:0,cav:0,h715:32,men:0,gpp:0.21,pago:1},
{ano:2024,col:2,nome:"Geromel",pos:"ZAG",pts:358,g:17,as:10,gas:27,zmv:22,v4:224,e2:56,d1:53,pj:135,pg:56,aprov:61.7,cam:4,caz:0,cav:0,h715:31,men:1,gpp:0.13,pago:1},
{ano:2024,col:3,nome:"Elvis",pos:"ATA",pts:358,g:68,as:54,gas:122,zmv:0,v4:232,e2:52,d1:47,pj:130,pg:59,aprov:63.7,cam:0,caz:0,cav:0,h715:29,men:1,gpp:0.52,pago:1},
{ano:2024,col:4,nome:"Chico Gol",pos:"ATA",pts:344,g:104,as:28,gas:132,zmv:0,v4:212,e2:52,d1:54,pj:132,pg:54,aprov:60.2,cam:0,caz:0,cav:0,h715:26,men:0,gpp:0.79,pago:1},
{ano:2024,col:5,nome:"Theo",pos:"MEI",pts:324,g:36,as:40,gas:76,zmv:5,v4:204,e2:46,d1:47,pj:121,pg:51,aprov:61.4,cam:1,caz:0,cav:0,h715:28,men:0,gpp:0.3,pago:1},
{ano:2024,col:6,nome:"Bruno Marcel",pos:"ATA",pts:317,g:67,as:40,gas:107,zmv:0,v4:208,e2:48,d1:52,pj:127,pg:52,aprov:60.6,cam:2,caz:0,cav:0,h715:13,men:1,gpp:0.53,pago:1},
{ano:2024,col:7,nome:"Goleiro - Wesley",pos:"GOL",pts:305,g:0,as:2,gas:2,zmv:0,v4:192,e2:46,d1:48,pj:118,pg:49,aprov:60.6,cam:1,caz:0,cav:0,h715:20,men:0,gpp:0,pago:1},
{ano:2024,col:8,nome:"Moisés",pos:"MEI",pts:256,g:45,as:30,gas:75,zmv:1,v4:184,e2:54,d1:23,pj:95,pg:45,aprov:68.7,cam:1,caz:0,cav:0,h715:16,men:10,gpp:0.47,pago:1},
{ano:2024,col:9,nome:"Marcondes",pos:"MEI",pts:254,g:35,as:20,gas:55,zmv:0,v4:168,e2:56,d1:34,pj:104,pg:43,aprov:62,cam:0,caz:0,cav:0,h715:16,men:10,gpp:0.34,pago:1},
{ano:2024,col:10,nome:"Nestor",pos:"ZAG",pts:259,g:7,as:9,gas:16,zmv:1,v4:144,e2:56,d1:35,pj:99,pg:37,aprov:59.3,cam:0,caz:0,cav:0,h715:24,men:0,gpp:0.07,pago:1},
{ano:2024,col:11,nome:"Roberto",pos:"ATA",pts:248,g:50,as:25,gas:75,zmv:0,v4:164,e2:28,d1:38,pj:92,pg:41,aprov:62.5,cam:0,caz:0,cav:0,h715:18,men:0,gpp:0.54,pago:1},
{ano:2024,col:12,nome:"Goleiro - Muralha",pos:"GOL",pts:247,g:0,as:3,gas:3,zmv:0,v4:140,e2:50,d1:40,pj:99,pg:35,aprov:58.1,cam:0,caz:0,cav:0,h715:17,men:0,gpp:0,pago:1},
{ano:2024,col:13,nome:"Álvaro",pos:"ZAG",pts:238,g:7,as:3,gas:10,zmv:2,v4:160,e2:36,d1:41,pj:99,pg:40,aprov:59.8,cam:2,caz:1,cav:0,h715:9,men:2,gpp:0.07,pago:1},
{ano:2024,col:14,nome:"Eduardo",pos:"ZAG",pts:239,g:10,as:21,gas:31,zmv:10,v4:140,e2:38,d1:42,pj:95,pg:36,aprov:57.9,cam:2,caz:0,cav:0,h715:21,men:0,gpp:0.11,pago:1},
{ano:2024,col:15,nome:"Jorge",pos:"ZAG",pts:212,g:6,as:6,gas:12,zmv:21,v4:120,e2:46,d1:33,pj:86,pg:30,aprov:57.8,cam:1,caz:0,cav:0,h715:16,men:1,gpp:0.07,pago:1},
{ano:2024,col:16,nome:"Guedes",pos:"ZAG",pts:197,g:1,as:4,gas:5,zmv:12,v4:104,e2:30,d1:32,pj:73,pg:27,aprov:56.8,cam:1,caz:0,cav:0,h715:34,men:1,gpp:0.01,pago:1},
{ano:2024,col:17,nome:"Victor Uchôa",pos:"ZAG",pts:195,g:3,as:7,gas:10,zmv:12,v4:108,e2:32,d1:38,pj:81,pg:28,aprov:54.9,cam:2,caz:0,cav:0,h715:19,men:0,gpp:0.04,pago:1},
{ano:2024,col:18,nome:"Ronaldo",pos:"ATA",pts:190,g:28,as:20,gas:48,zmv:0,v4:112,e2:30,d1:31,pj:74,pg:31,aprov:58.4,cam:0,caz:0,cav:0,h715:17,men:0,gpp:0.38,pago:1},
{ano:2024,col:19,nome:"Emanuel",pos:"MEI",pts:180,g:4,as:13,gas:17,zmv:11,v4:128,e2:30,d1:20,pj:67,pg:31,aprov:66.4,cam:1,caz:0,cav:0,h715:5,men:1,gpp:0.06,pago:1},
{ano:2024,col:20,nome:"Rodrigo Uchôa",pos:"ATA",pts:167,g:19,as:20,gas:39,zmv:0,v4:112,e2:18,d1:24,pj:61,pg:27,aprov:63.1,cam:0,caz:0,cav:0,h715:13,men:0,gpp:0.31,pago:1},
{ano:2024,col:21,nome:"Goleiro - Alan",pos:"GOL",pts:158,g:0,as:4,gas:4,zmv:0,v4:96,e2:34,d1:19,pj:60,pg:24,aprov:62.1,cam:0,caz:0,cav:0,h715:9,men:0,gpp:0,pago:1},
{ano:2024,col:22,nome:"Diogo Prata",pos:"ATA",pts:154,g:23,as:12,gas:35,zmv:0,v4:108,e2:22,d1:20,pj:58,pg:26,aprov:64.7,cam:0,caz:0,cav:0,h715:4,men:0,gpp:0.4,pago:1},
{ano:2024,col:23,nome:"Cláudio Pirulito",pos:"ATA",pts:150,g:15,as:6,gas:21,zmv:0,v4:96,e2:24,d1:22,pj:58,pg:25,aprov:61.2,cam:4,caz:0,cav:0,h715:14,men:1,gpp:0.26,pago:1},
{ano:2024,col:24,nome:"Sodré",pos:"ATA",pts:146,g:22,as:29,gas:51,zmv:3,v4:92,e2:26,d1:28,pj:64,pg:23,aprov:57,cam:0,caz:0,cav:0,h715:10,men:5,gpp:0.34,pago:1},
{ano:2024,col:25,nome:"Marcos SR",pos:"ALA",pts:149,g:1,as:12,gas:13,zmv:7,v4:68,e2:30,d1:31,pj:63,pg:19,aprov:51.2,cam:1,caz:0,cav:0,h715:23,men:1,gpp:0.02,pago:1},
{ano:2024,col:26,nome:"Matheus irmão Marcão",pos:"ALA",pts:145,g:21,as:8,gas:29,zmv:0,v4:108,e2:26,d1:13,pj:53,pg:27,aprov:69.3,cam:1,caz:0,cav:0,h715:7,men:4,gpp:0.4,pago:1},
{ano:2024,col:27,nome:"Marcos Correia",pos:"MEI",pts:143,g:13,as:7,gas:20,zmv:0,v4:88,e2:34,d1:18,pj:57,pg:22,aprov:61.4,cam:0,caz:0,cav:0,h715:3,men:0,gpp:0.23,pago:1},
{ano:2024,col:28,nome:"Aldo",pos:"ATA",pts:140,g:39,as:7,gas:46,zmv:0,v4:92,e2:16,d1:27,pj:58,pg:23,aprov:58.2,cam:1,caz:0,cav:0,h715:12,men:3,gpp:0.67,pago:1},
{ano:2024,col:29,nome:"Mauricinho",pos:"MEI",pts:135,g:21,as:17,gas:38,zmv:0,v4:64,e2:38,d1:24,pj:59,pg:17,aprov:53.4,cam:0,caz:0,cav:0,h715:17,men:4,gpp:0.36,pago:1},
{ano:2024,col:30,nome:"Juliano",pos:"ALA",pts:133,g:3,as:6,gas:9,zmv:9,v4:80,e2:24,d1:23,pj:55,pg:20,aprov:57.7,cam:3,caz:0,cav:0,h715:15,men:3,gpp:0.05,pago:1},
{ano:2024,col:31,nome:"MM",pos:"ATA",pts:114,g:18,as:14,gas:32,zmv:0,v4:64,e2:22,d1:26,pj:53,pg:16,aprov:52.8,cam:1,caz:0,cav:0,h715:3,men:0,gpp:0.34,pago:1},
{ano:2024,col:32,nome:"Moacyr",pos:"ZAG",pts:106,g:2,as:8,gas:10,zmv:6,v4:64,e2:22,d1:14,pj:41,pg:15,aprov:61,cam:2,caz:0,cav:0,h715:8,men:0,gpp:0.05,pago:1},
{ano:2024,col:33,nome:"Goleiro - Zé Cabeleira",pos:"GOL",pts:98,g:0,as:1,gas:1,zmv:0,v4:60,e2:14,d1:18,pj:40,pg:16,aprov:57.5,cam:0,caz:0,cav:0,h715:6,men:0,gpp:0,pago:1},
{ano:2024,col:34,nome:"Floriano",pos:"MEI",pts:81,g:9,as:6,gas:15,zmv:0,v4:60,e2:12,d1:12,pj:32,pg:14,aprov:65.6,cam:0,caz:0,cav:0,h715:5,men:4,gpp:0.28,pago:1},
{ano:2024,col:35,nome:"Flávio Augusto",pos:"ATA",pts:79,g:3,as:1,gas:4,zmv:2,v4:52,e2:16,d1:17,pj:38,pg:14,aprov:55.9,cam:2,caz:0,cav:0,h715:4,men:4,gpp:0.08,pago:1},
{ano:2024,col:36,nome:"Ugo",pos:"ZAG",pts:80,g:2,as:4,gas:6,zmv:10,v4:52,e2:18,d1:10,pj:32,pg:13,aprov:62.5,cam:3,caz:1,cav:0,h715:5,men:0,gpp:0.06,pago:1},
{ano:2024,col:37,nome:"Carluxo",pos:"ZAG",pts:67,g:1,as:1,gas:2,zmv:8,v4:32,e2:18,d1:17,pj:33,pg:8,aprov:50.8,cam:0,caz:0,cav:0,h715:6,men:3,gpp:0.03,pago:1},
{ano:2024,col:38,nome:"Régis",pos:"ZAG",pts:67,g:0,as:4,gas:4,zmv:3,v4:48,e2:6,d1:12,pj:27,pg:13,aprov:61.1,cam:1,caz:0,cav:0,h715:4,men:1,gpp:0,pago:1},
{ano:2024,col:39,nome:"Leandro Miranda",pos:"MEI",pts:68,g:8,as:7,gas:15,zmv:0,v4:44,e2:8,d1:11,pj:26,pg:11,aprov:60.6,cam:0,caz:0,cav:0,h715:5,men:0,gpp:0.31,pago:1},
{ano:2024,col:40,nome:"Vinicius",pos:"ZAG",pts:64,g:5,as:1,gas:6,zmv:1,v4:28,e2:14,d1:16,pj:30,pg:8,aprov:48.3,cam:0,caz:0,cav:0,h715:6,men:0,gpp:0.17,pago:1},
{ano:2024,col:41,nome:"Diogo Leão",pos:"MEI",pts:62,g:3,as:7,gas:10,zmv:0,v4:44,e2:6,d1:9,pj:23,pg:11,aprov:64.1,cam:1,caz:0,cav:0,h715:6,men:1,gpp:0.13,pago:1},
{ano:2024,col:42,nome:"Dênio",pos:"ATA",pts:60,g:4,as:3,gas:7,zmv:0,v4:36,e2:10,d1:13,pj:26,pg:9,aprov:56.7,cam:0,caz:0,cav:0,h715:5,men:2,gpp:0.15,pago:1},
{ano:2024,col:43,nome:"Sérgio Ludmer",pos:"ATA",pts:59,g:7,as:1,gas:8,zmv:0,v4:32,e2:16,d1:10,pj:26,pg:7,aprov:55.8,cam:1,caz:0,cav:0,h715:2,men:0,gpp:0.27,pago:1},
{ano:2024,col:44,nome:"Goleiro - Nubank",pos:"GOL",pts:56,g:0,as:0,gas:0,zmv:0,v4:32,e2:14,d1:8,pj:23,pg:8,aprov:58.7,cam:1,caz:0,cav:0,h715:3,men:0,gpp:0,pago:1},
{ano:2024,col:45,nome:"Ricardo",pos:"ZAG",pts:52,g:0,as:2,gas:2,zmv:6,v4:36,e2:8,d1:8,pj:21,pg:9,aprov:61.9,cam:0,caz:0,cav:0,h715:8,men:4,gpp:0,pago:1},
{ano:2024,col:46,nome:"Davi irmão Marcão",pos:"MEI",pts:44,g:5,as:5,gas:10,zmv:0,v4:32,e2:4,d1:9,pj:19,pg:8,aprov:59.2,cam:1,caz:0,cav:0,h715:2,men:1,gpp:0.26,pago:1},
{ano:2024,col:47,nome:"Leilton",pos:"ZAG",pts:45,g:2,as:2,gas:4,zmv:4,v4:28,e2:8,d1:7,pj:18,pg:8,aprov:59.7,cam:0,caz:0,cav:0,h715:2,men:0,gpp:0.11,pago:1},
{ano:2024,col:48,nome:"Lucas Gameleira",pos:"ATA",pts:44,g:3,as:1,gas:4,zmv:3,v4:32,e2:4,d1:4,pj:14,pg:8,aprov:71.4,cam:0,caz:0,cav:0,h715:4,men:0,gpp:0.21,pago:1},
{ano:2024,col:49,nome:"James",pos:"ZAG",pts:42,g:2,as:7,gas:9,zmv:1,v4:28,e2:2,d1:9,pj:17,pg:8,aprov:57.4,cam:1,caz:0,cav:0,h715:4,men:0,gpp:0.12,pago:1},
{ano:2024,col:50,nome:"Bebeto",pos:"ATA",pts:40,g:3,as:2,gas:5,zmv:0,v4:28,e2:6,d1:4,pj:14,pg:6,aprov:67.9,cam:0,caz:0,cav:0,h715:2,men:0,gpp:0.21,pago:1},
{ano:2024,col:51,nome:"Tuk",pos:"ZAG",pts:36,g:0,as:4,gas:4,zmv:3,v4:28,e2:0,d1:4,pj:11,pg:7,aprov:72.7,cam:0,caz:0,cav:0,h715:4,men:0,gpp:0,pago:1},
{ano:2024,col:52,nome:"Bruninho - Dudu",pos:"ATA",pts:32,g:3,as:0,gas:3,zmv:0,v4:12,e2:12,d1:6,pj:15,pg:3,aprov:50,cam:0,caz:0,cav:0,h715:2,men:0,gpp:0.2,pago:1},
{ano:2024,col:53,nome:"Wlade",pos:"ATA",pts:26,g:3,as:1,gas:4,zmv:0,v4:16,e2:6,d1:3,pj:10,pg:4,aprov:62.5,cam:0,caz:0,cav:0,h715:1,men:0,gpp:0.3,pago:1},
{ano:2024,col:54,nome:"Cláudio - Geromel",pos:"ATA",pts:24,g:7,as:1,gas:8,zmv:0,v4:16,e2:4,d1:3,pj:9,pg:4,aprov:63.9,cam:0,caz:0,cav:0,h715:1,men:0,gpp:0.78,pago:1},
{ano:2024,col:55,nome:"Talvanes - Convidado",pos:"ATA",pts:24,g:1,as:5,gas:6,zmv:0,v4:20,e2:2,d1:1,pj:7,pg:5,aprov:82.1,cam:0,caz:0,cav:0,h715:1,men:0,gpp:0.14,pago:1},
{ano:2024,col:56,nome:"Gabriel Neves",pos:"MEI",pts:23,g:4,as:3,gas:7,zmv:0,v4:16,e2:2,d1:4,pj:9,pg:4,aprov:61.1,cam:0,caz:0,cav:0,h715:1,men:0,gpp:0.44,pago:1},
{ano:2024,col:57,nome:"Matheus Cláudio",pos:"ALA",pts:23,g:2,as:3,gas:5,zmv:1,v4:16,e2:4,d1:2,pj:8,pg:4,aprov:68.8,cam:0,caz:0,cav:0,h715:1,men:0,gpp:0.25,pago:1},
{ano:2024,col:58,nome:"Wagner Melo",pos:"ATA",pts:21,g:3,as:6,gas:9,zmv:0,v4:12,e2:6,d1:3,pj:9,pg:4,aprov:58.3,cam:0,caz:0,cav:0,h715:2,men:1,gpp:0.33,pago:1},
{ano:2024,col:59,nome:"Rodrigo - Denio",pos:"ATA",pts:19,g:2,as:3,gas:5,zmv:0,v4:16,e2:4,d1:4,pj:9,pg:4,aprov:66.7,cam:1,caz:0,cav:0,h715:0,men:2,gpp:0.22,pago:1},
{ano:2024,col:60,nome:"Lucas Falcão",pos:"ATA",pts:21,g:1,as:0,gas:1,zmv:1,v4:16,e2:2,d1:3,pj:8,pg:3,aprov:65.6,cam:0,caz:0,cav:0,h715:0,men:0,gpp:0.13,pago:1},
{ano:2024,col:61,nome:"Tomás",pos:"MEI",pts:20,g:3,as:2,gas:5,zmv:0,v4:8,e2:4,d1:7,pj:11,pg:2,aprov:43.2,cam:0,caz:0,cav:0,h715:1,men:0,gpp:0.27,pago:1},
{ano:2024,col:62,nome:"Zé Luis",pos:"ATA",pts:20,g:0,as:0,gas:0,zmv:0,v4:12,e2:4,d1:3,pj:8,pg:3,aprov:59.4,cam:0,caz:0,cav:0,h715:1,men:0,gpp:0,pago:1},
{ano:2024,col:63,nome:"Chiburú",pos:"ZAG",pts:18,g:2,as:1,gas:3,zmv:0,v4:8,e2:8,d1:1,pj:7,pg:2,aprov:60.7,cam:0,caz:0,cav:0,h715:1,men:0,gpp:0.29,pago:1},
{ano:2024,col:64,nome:"Goleiro - Bruno",pos:"GOL",pts:18,g:0,as:0,gas:0,zmv:0,v4:12,e2:2,d1:3,pj:7,pg:3,aprov:60.7,cam:0,caz:0,cav:0,h715:1,men:0,gpp:0,pago:1},
{ano:2024,col:65,nome:"Henrique Vasconcellos",pos:"ATA",pts:18,g:0,as:1,gas:1,zmv:1,v4:12,e2:4,d1:1,pj:6,pg:3,aprov:70.8,cam:0,caz:0,cav:0,h715:1,men:0,gpp:0,pago:1},
{ano:2024,col:66,nome:"Goleiro - Berg",pos:"GOL",pts:17,g:0,as:0,gas:0,zmv:0,v4:16,e2:0,d1:1,pj:4,pg:3,aprov:106.3,cam:0,caz:0,cav:0,h715:1,men:0,gpp:0,pago:1},
{ano:2024,col:67,nome:"Hugo - Theo",pos:"ATA",pts:16,g:0,as:0,gas:0,zmv:0,v4:12,e2:2,d1:1,pj:5,pg:3,aprov:75,cam:0,caz:0,cav:0,h715:1,men:0,gpp:0,pago:1},
{ano:2024,col:68,nome:"Pedro",pos:"ATA",pts:16,g:0,as:0,gas:0,zmv:2,v4:8,e2:4,d1:3,pj:7,pg:2,aprov:53.6,cam:1,caz:0,cav:0,h715:2,men:0,gpp:0,pago:1},
{ano:2024,col:69,nome:"Arthur",pos:"ZAG",pts:13,g:3,as:1,gas:4,zmv:0,v4:12,e2:0,d1:3,pj:6,pg:3,aprov:62.5,cam:0,caz:0,cav:0,h715:2,men:2,gpp:0.5,pago:1},
{ano:2024,col:70,nome:"Edson - Convidado",pos:"ALA",pts:14,g:3,as:1,gas:4,zmv:0,v4:12,e2:0,d1:1,pj:4,pg:3,aprov:81.3,cam:0,caz:0,cav:0,h715:1,men:0,gpp:0.75,pago:1},
{ano:2024,col:71,nome:"Lucas Mirindiba",pos:"MEI",pts:13,g:3,as:2,gas:5,zmv:0,v4:8,e2:0,d1:7,pj:9,pg:2,aprov:41.7,cam:0,caz:0,cav:1,h715:1,men:0,gpp:0.33,pago:1},
{ano:2024,col:72,nome:"Valdir - Elvis",pos:"ATA",pts:13,g:0,as:0,gas:0,zmv:0,v4:12,e2:0,d1:0,pj:3,pg:3,aprov:100,cam:0,caz:0,cav:0,h715:1,men:0,gpp:0,pago:1},
{ano:2024,col:73,nome:"Day - Eduardo",pos:"ATA",pts:11,g:2,as:2,gas:4,zmv:0,v4:8,e2:0,d1:2,pj:4,pg:2,aprov:62.5,cam:0,caz:0,cav:0,h715:1,men:0,gpp:0.5,pago:1},
{ano:2024,col:74,nome:"Isael - Convidado",pos:"ATA",pts:10,g:1,as:0,gas:1,zmv:0,v4:8,e2:2,d1:1,pj:4,pg:2,aprov:68.8,cam:0,caz:0,cav:0,h715:1,men:1,gpp:0.25,pago:1},
{ano:2024,col:75,nome:"Domni - Dudu",pos:"ALA",pts:11,g:0,as:1,gas:1,zmv:0,v4:4,e2:6,d1:3,pj:4,pg:1,aprov:81.3,cam:0,caz:0,cav:0,h715:1,men:0,gpp:0,pago:1},
{ano:2024,col:76,nome:"Elisson - Régis",pos:"ZAG",pts:11,g:0,as:0,gas:0,zmv:0,v4:8,e2:2,d1:1,pj:4,pg:2,aprov:68.8,cam:0,caz:0,cav:0,h715:0,men:0,gpp:0,pago:1},
{ano:2024,col:77,nome:"Luiz irmão Sérgio",pos:"MEI",pts:11,g:0,as:0,gas:0,zmv:0,v4:4,e2:6,d1:4,pj:4,pg:0,aprov:87.5,cam:0,caz:0,cav:0,h715:1,men:0,gpp:0,pago:1},
{ano:2024,col:78,nome:"Biru Biru - Convidado",pos:"ATA",pts:10,g:2,as:4,gas:6,zmv:0,v4:8,e2:0,d1:2,pj:4,pg:2,aprov:62.5,cam:0,caz:0,cav:0,h715:0,men:0,gpp:0.5,pago:1},
{ano:2024,col:79,nome:"Danilo Guedes",pos:"ZAG",pts:10,g:1,as:0,gas:1,zmv:0,v4:4,e2:4,d1:1,pj:4,pg:1,aprov:56.3,cam:0,caz:0,cav:0,h715:1,men:0,gpp:0.25,pago:1},
{ano:2024,col:80,nome:"Branco",pos:"ATA",pts:9,g:0,as:0,gas:0,zmv:0,v4:8,e2:0,d1:2,pj:4,pg:1,aprov:62.5,cam:1,caz:0,cav:0,h715:0,men:0,gpp:0,pago:1},
{ano:2024,col:81,nome:"Lhuan - Convidado",pos:"MEI",pts:9,g:0,as:1,gas:1,zmv:0,v4:4,e2:0,d1:4,pj:5,pg:1,aprov:40,cam:0,caz:0,cav:0,h715:1,men:0,gpp:0,pago:1},
{ano:2024,col:82,nome:"Mateus Pirulito",pos:"ALA",pts:9,g:0,as:2,gas:2,zmv:0,v4:8,e2:0,d1:0,pj:2,pg:2,aprov:100,cam:0,caz:0,cav:0,h715:1,men:0,gpp:0,pago:1},
{ano:2024,col:83,nome:"Fábio",pos:"MEI",pts:8,g:2,as:0,gas:2,zmv:0,v4:4,e2:2,d1:2,pj:4,pg:1,aprov:50,cam:0,caz:0,cav:0,h715:0,men:0,gpp:0.5,pago:1},
{ano:2024,col:84,nome:"Paulinho",pos:"MEI",pts:6,g:2,as:4,gas:6,zmv:0,v4:4,e2:4,d1:2,pj:5,pg:1,aprov:50,cam:0,caz:0,cav:0,h715:0,men:2,gpp:0.4,pago:1},
{ano:2024,col:85,nome:"Gabriel - Convidado",pos:"MEI",pts:8,g:1,as:2,gas:3,zmv:0,v4:4,e2:0,d1:3,pj:4,pg:1,aprov:43.8,cam:0,caz:0,cav:0,h715:1,men:0,gpp:0.25,pago:1},
{ano:2024,col:86,nome:"Raphael Kapazi",pos:"ZAG",pts:7,g:1,as:0,gas:1,zmv:1,v4:0,e2:4,d1:3,pj:5,pg:0,aprov:35,cam:0,caz:0,cav:0,h715:2,men:1,gpp:0.2,pago:1},
{ano:2024,col:87,nome:"Daniel Filho Nestor",pos:"ZAG",pts:8,g:0,as:0,gas:0,zmv:0,v4:4,e2:2,d1:2,pj:4,pg:1,aprov:50,cam:0,caz:0,cav:0,h715:0,men:0,gpp:0,pago:1},
{ano:2024,col:88,nome:"Lucas Maranhão",pos:"ATA",pts:8,g:0,as:1,gas:1,zmv:0,v4:8,e2:0,d1:0,pj:2,pg:2,aprov:100,cam:0,caz:0,cav:0,h715:0,men:0,gpp:0,pago:1},
{ano:2024,col:89,nome:"Douglas - Eduardo",pos:"ALA",pts:7,g:2,as:1,gas:3,zmv:0,v4:4,e2:0,d1:2,pj:3,pg:1,aprov:50,cam:0,caz:0,cav:0,h715:1,men:0,gpp:0.67,pago:1},
{ano:2024,col:90,nome:"Men - Roberto",pos:"MEI",pts:7,g:1,as:0,gas:1,zmv:0,v4:4,e2:0,d1:3,pj:3,pg:1,aprov:58.3,cam:0,caz:0,cav:0,h715:0,men:0,gpp:0.33,pago:1},
{ano:2024,col:91,nome:"André - Piseiro",pos:"ZAG",pts:7,g:0,as:1,gas:1,zmv:0,v4:4,e2:2,d1:1,pj:3,pg:1,aprov:58.3,cam:0,caz:0,cav:0,h715:0,men:0,gpp:0,pago:1},
{ano:2024,col:92,nome:"Ewerton - Convidado",pos:"MEI",pts:7,g:0,as:0,gas:0,zmv:0,v4:4,e2:0,d1:3,pj:4,pg:1,aprov:43.8,cam:0,caz:0,cav:0,h715:0,men:0,gpp:0,pago:1},
{ano:2024,col:93,nome:"Macinho",pos:"MEI",pts:7,g:0,as:1,gas:1,zmv:0,v4:4,e2:2,d1:1,pj:2,pg:1,aprov:87.5,cam:0,caz:0,cav:0,h715:1,men:0,gpp:0,pago:1},
{ano:2024,col:94,nome:"Falcão",pos:"ATA",pts:6,g:1,as:1,gas:2,zmv:0,v4:4,e2:2,d1:1,pj:2,pg:1,aprov:87.5,cam:0,caz:0,cav:0,h715:0,men:0,gpp:0.5,pago:1},
{ano:2024,col:95,nome:"Luan - Mauricinho",pos:"MEI",pts:6,g:1,as:1,gas:2,zmv:0,v4:0,e2:2,d1:3,pj:4,pg:0,aprov:31.3,cam:0,caz:0,cav:0,h715:1,men:0,gpp:0.25,pago:1},
{ano:2024,col:96,nome:"Deninho",pos:"ATA",pts:3,g:0,as:0,gas:0,zmv:0,v4:4,e2:6,d1:2,pj:5,pg:1,aprov:60,cam:0,caz:0,cav:0,h715:1,men:3,gpp:0,pago:1},
{ano:2024,col:97,nome:"Franklin - Convidado",pos:"MEI",pts:6,g:0,as:0,gas:0,zmv:0,v4:4,e2:0,d1:1,pj:2,pg:1,aprov:62.5,cam:0,caz:0,cav:0,h715:1,men:0,gpp:0,pago:1},
{ano:2024,col:98,nome:"Silvio",pos:"ATA",pts:6,g:0,as:0,gas:0,zmv:0,v4:4,e2:0,d1:2,pj:3,pg:1,aprov:50,cam:0,caz:0,cav:0,h715:0,men:0,gpp:0,pago:1},
{ano:2024,col:99,nome:"Gilson - Geromel",pos:"ZAG",pts:5,g:4,as:0,gas:4,zmv:0,v4:0,e2:4,d1:1,pj:3,pg:0,aprov:41.7,cam:0,caz:0,cav:0,h715:0,men:0,gpp:1.33,pago:1},
{ano:2024,col:100,nome:"Pedrinho",pos:"ATA",pts:5,g:2,as:0,gas:2,zmv:0,v4:0,e2:0,d1:4,pj:4,pg:0,aprov:25,cam:0,caz:0,cav:0,h715:1,men:0,gpp:0.5,pago:1},
{ano:2024,col:101,nome:"Veras",pos:"ATA",pts:5,g:0,as:1,gas:1,zmv:0,v4:4,e2:0,d1:1,pj:2,pg:1,aprov:62.5,cam:0,caz:0,cav:0,h715:0,men:0,gpp:0,pago:1},
{ano:2024,col:102,nome:"Goleiro - Douglas Irmão Ricardo",pos:"GOL",pts:5,g:0,as:0,gas:0,zmv:0,v4:4,e2:0,d1:1,pj:2,pg:1,aprov:62.5,cam:0,caz:0,cav:0,h715:0,men:0,gpp:0,pago:1},
{ano:2024,col:103,nome:"Lucas - Bruno",pos:"MEI",pts:4,g:0,as:1,gas:1,zmv:0,v4:0,e2:2,d1:2,pj:3,pg:0,aprov:33.3,cam:0,caz:0,cav:0,h715:0,men:0,gpp:0,pago:1},
{ano:2024,col:104,nome:"Mascarenhas",pos:"ALA",pts:4,g:0,as:0,gas:0,zmv:1,v4:0,e2:2,d1:1,pj:2,pg:0,aprov:37.5,cam:0,caz:0,cav:0,h715:1,men:0,gpp:0,pago:1},
{ano:2024,col:105,nome:"Rafael - Roberto",pos:"ATA",pts:3,g:0,as:0,gas:0,zmv:0,v4:0,e2:2,d1:1,pj:1,pg:0,aprov:75,cam:0,caz:0,cav:0,h715:1,men:0,gpp:0,pago:1},
{ano:2024,col:106,nome:"Soteldo",pos:"ATA",pts:0,g:0,as:0,gas:0,zmv:0,v4:0,e2:0,d1:2,pj:2,pg:0,aprov:25,cam:0,caz:0,cav:0,h715:0,men:1,gpp:0,pago:1},
{ano:2024,col:107,nome:"Marcão",pos:"ZAG",pts:0,g:0,as:0,gas:0,zmv:0,v4:0,e2:0,d1:0,pj:0,pg:0,aprov:0,cam:0,caz:0,cav:0,h715:0,men:0,gpp:0,pago:1},
{ano:2024,col:108,nome:"Leandro Sampaio",pos:"ZAG",pts:0,g:0,as:0,gas:0,zmv:0,v4:0,e2:0,d1:0,pj:0,pg:0,aprov:0,cam:0,caz:0,cav:0,h715:0,men:0,gpp:0,pago:1},
{ano:2024,col:109,nome:"Heloísio",pos:"ATA",pts:0,g:0,as:0,gas:0,zmv:0,v4:0,e2:0,d1:0,pj:0,pg:0,aprov:0,cam:0,caz:0,cav:0,h715:0,men:0,gpp:0,pago:1},
{ano:2024,col:110,nome:"Mateus Maranhão",pos:"ALA",pts:0,g:0,as:0,gas:0,zmv:0,v4:0,e2:0,d1:0,pj:0,pg:0,aprov:0,cam:0,caz:0,cav:0,h715:0,men:0,gpp:0,pago:1},
{ano:2025,col:1,nome:"Elvis",pos:"ATA",pts:353,g:84,as:48,gas:132,zmv:0,v4:236,e2:56,d1:36,pj:123,pg:58,aprov:66.7,cam:1,caz:0,cav:0,h715:28,men:1,gpp:0.68,pago:1},
{ano:2025,col:2,nome:"Jubrant",pos:"ZAG",pts:344,g:17,as:33,gas:50,zmv:23,v4:220,e2:54,d1:45,pj:127,pg:55,aprov:62.8,cam:3,caz:0,cav:0,h715:30,men:1,gpp:0.13,pago:1},
{ano:2025,col:3,nome:"Theo",pos:"MEI",pts:343,g:41,as:29,gas:70,zmv:14,v4:200,e2:62,d1:52,pj:134,pg:50,aprov:58.6,cam:2,caz:0,cav:0,h715:31,men:0,gpp:0.31,pago:1},
{ano:2025,col:4,nome:"Neto",pos:"ATA",pts:309,g:32,as:31,gas:63,zmv:6,v4:180,e2:58,d1:40,pj:114,pg:45,aprov:61,cam:0,caz:0,cav:0,h715:31,men:0,gpp:0.28,pago:1},
{ano:2025,col:5,nome:"Eduardo",pos:"ZAG",pts:283,g:9,as:26,gas:35,zmv:20,v4:164,e2:48,d1:48,pj:111,pg:40,aprov:58.6,cam:2,caz:0,cav:0,h715:25,men:0,gpp:0.08,pago:1},
{ano:2025,col:6,nome:"Geromel",pos:"ZAG",pts:283,g:9,as:10,gas:19,zmv:25,v4:172,e2:58,d1:30,pj:101,pg:42,aprov:64.4,cam:1,caz:0,cav:0,h715:24,men:0,gpp:0.09,pago:1},
{ano:2025,col:7,nome:"Bruno Marcel",pos:"ATA",pts:259,g:54,as:43,gas:97,zmv:0,v4:140,e2:48,d1:48,pj:106,pg:34,aprov:55.7,cam:0,caz:0,cav:0,h715:23,men:0,gpp:0.51,pago:1},
{ano:2025,col:8,nome:"MM",pos:"ATA",pts:240,g:30,as:24,gas:54,zmv:0,v4:152,e2:52,d1:27,pj:90,pg:37,aprov:64.2,cam:0,caz:0,cav:0,h715:9,men:0,gpp:0.33,pago:1},
{ano:2025,col:9,nome:"Leandro Sampaio",pos:"ZAG",pts:232,g:6,as:14,gas:20,zmv:11,v4:136,e2:38,d1:38,pj:90,pg:34,aprov:58.9,cam:1,caz:0,cav:0,h715:25,men:2,gpp:0.07,pago:1},
{ano:2025,col:10,nome:"Chico Gol",pos:"ATA",pts:223,g:59,as:22,gas:81,zmv:0,v4:116,e2:36,d1:48,pj:95,pg:28,aprov:52.6,cam:1,caz:0,cav:0,h715:24,men:0,gpp:0.62,pago:1},
{ano:2025,col:11,nome:"Guedes",pos:"ZAG",pts:209,g:1,as:1,gas:2,zmv:19,v4:104,e2:44,d1:35,pj:83,pg:26,aprov:55.1,cam:0,caz:0,cav:0,h715:26,men:0,gpp:0.01,pago:1},
{ano:2025,col:12,nome:"Alberlan",pos:"ALA",pts:195,g:19,as:5,gas:24,zmv:6,v4:108,e2:36,d1:33,pj:77,pg:26,aprov:57.5,cam:2,caz:0,cav:0,h715:20,men:0,gpp:0.25,pago:1},
{ano:2025,col:13,nome:"Nestor",pos:"ZAG",pts:194,g:2,as:2,gas:4,zmv:13,v4:116,e2:32,d1:31,pj:75,pg:28,aprov:59.7,cam:0,caz:0,cav:0,h715:15,men:0,gpp:0.03,pago:1},
{ano:2025,col:14,nome:"Sodré",pos:"ATA",pts:184,g:35,as:32,gas:67,zmv:0,v4:124,e2:36,d1:22,pj:70,pg:31,aprov:65,cam:0,caz:0,cav:0,h715:10,men:4,gpp:0.5,pago:1},
{ano:2025,col:15,nome:"Vagner Paes",pos:"ATA",pts:187,g:20,as:21,gas:41,zmv:0,v4:112,e2:42,d1:26,pj:74,pg:27,aprov:60.8,cam:4,caz:0,cav:0,h715:13,men:1,gpp:0.27,pago:1},
{ano:2025,col:16,nome:"Leudes",pos:"MEI",pts:177,g:38,as:11,gas:49,zmv:0,v4:128,e2:26,d1:16,pj:60,pg:32,aprov:70.8,cam:1,caz:0,cav:0,h715:10,men:1,gpp:0.63,pago:1},
{ano:2025,col:17,nome:"Álvaro",pos:"ZAG",pts:169,g:1,as:1,gas:2,zmv:11,v4:88,e2:32,d1:39,pj:77,pg:21,aprov:51.6,cam:1,caz:0,cav:0,h715:11,men:0,gpp:0.01,pago:1},
{ano:2025,col:18,nome:"Marcos SR",pos:"ZAG",pts:161,g:4,as:11,gas:15,zmv:13,v4:80,e2:34,d1:29,pj:65,pg:19,aprov:55,cam:0,caz:0,cav:0,h715:20,men:1,gpp:0.06,pago:1},
{ano:2025,col:19,nome:"Júnior",pos:"MEI",pts:159,g:4,as:7,gas:11,zmv:10,v4:68,e2:52,d1:24,pj:66,pg:16,aprov:54.5,cam:0,caz:0,cav:0,h715:15,men:0,gpp:0.06,pago:1},
{ano:2025,col:20,nome:"Mauricinho",pos:"MEI",pts:156,g:24,as:23,gas:47,zmv:0,v4:88,e2:36,d1:20,pj:59,pg:21,aprov:61,cam:1,caz:0,cav:0,h715:15,men:1,gpp:0.41,pago:1},
{ano:2025,col:21,nome:"Juliano",pos:"ALA",pts:155,g:0,as:2,gas:2,zmv:14,v4:88,e2:28,d1:25,pj:61,pg:22,aprov:57.8,cam:2,caz:0,cav:0,h715:16,men:0,gpp:0,pago:1},
{ano:2025,col:22,nome:"Aldo",pos:"ATA",pts:141,g:34,as:10,gas:44,zmv:0,v4:92,e2:20,d1:26,pj:59,pg:23,aprov:58.5,cam:2,caz:0,cav:0,h715:7,men:1,gpp:0.58,pago:1},
{ano:2025,col:23,nome:"Reims",pos:"MEI",pts:131,g:30,as:13,gas:43,zmv:0,v4:80,e2:22,d1:27,pj:58,pg:20,aprov:55.6,cam:0,caz:0,cav:0,h715:12,men:5,gpp:0.52,pago:1},
{ano:2025,col:24,nome:"Régis",pos:"ZAG",pts:125,g:3,as:12,gas:15,zmv:11,v4:72,e2:30,d1:15,pj:48,pg:17,aprov:60.9,cam:1,caz:0,cav:0,h715:9,men:0,gpp:0.06,pago:1},
{ano:2025,col:25,nome:"Wagner Melo",pos:"ATA",pts:119,g:25,as:13,gas:38,zmv:0,v4:88,e2:20,d1:8,pj:39,pg:21,aprov:74.4,cam:1,caz:0,cav:0,h715:10,men:3,gpp:0.64,pago:1},
{ano:2025,col:26,nome:"Diogo Leão",pos:"MEI",pts:108,g:9,as:8,gas:17,zmv:0,v4:64,e2:24,d1:21,pj:49,pg:15,aprov:55.6,cam:0,caz:0,cav:0,h715:5,men:3,gpp:0.18,pago:1},
{ano:2025,col:27,nome:"Netinho",pos:"MEI",pts:108,g:11,as:20,gas:31,zmv:0,v4:72,e2:20,d1:15,pj:43,pg:18,aprov:62.2,cam:0,caz:0,cav:0,h715:5,men:2,gpp:0.26,pago:1},
{ano:2025,col:28,nome:"Vinicius",pos:"ZAG",pts:108,g:1,as:0,gas:1,zmv:8,v4:60,e2:24,d1:15,pj:42,pg:15,aprov:58.9,cam:1,caz:0,cav:0,h715:10,men:0,gpp:0.02,pago:1},
{ano:2025,col:29,nome:"Emanuel",pos:"MEI",pts:90,g:4,as:6,gas:10,zmv:2,v4:64,e2:16,d1:14,pj:38,pg:15,aprov:61.8,cam:1,caz:0,cav:0,h715:1,men:2,gpp:0.11,pago:1},
{ano:2025,col:30,nome:"Pedro",pos:"ATA",pts:82,g:4,as:12,gas:16,zmv:0,v4:44,e2:18,d1:16,pj:35,pg:10,aprov:55.7,cam:0,caz:0,cav:0,h715:4,men:0,gpp:0.11,pago:1},
{ano:2025,col:31,nome:"Ugo",pos:"ZAG",pts:72,g:2,as:6,gas:8,zmv:13,v4:48,e2:22,d1:5,pj:28,pg:12,aprov:67,cam:3,caz:0,cav:0,h715:2,men:1,gpp:0.07,pago:1},
{ano:2025,col:32,nome:"Victor Uchôa",pos:"ZAG",pts:70,g:3,as:3,gas:6,zmv:8,v4:40,e2:14,d1:14,pj:31,pg:10,aprov:54.8,cam:1,caz:0,cav:0,h715:5,men:1,gpp:0.1,pago:1},
{ano:2025,col:33,nome:"David Pereira",pos:"ATA",pts:70,g:5,as:2,gas:7,zmv:6,v4:48,e2:10,d1:7,pj:25,pg:12,aprov:65,cam:0,caz:0,cav:0,h715:5,men:0,gpp:0.2,pago:1},
{ano:2025,col:34,nome:"Gutemberg",pos:"ATA",pts:52,g:2,as:2,gas:4,zmv:7,v4:36,e2:8,d1:6,pj:19,pg:9,aprov:65.8,cam:0,caz:0,cav:0,h715:4,men:1,gpp:0.11,pago:1},
{ano:2025,col:35,nome:"Jorge",pos:"ZAG",pts:50,g:0,as:1,gas:1,zmv:6,v4:28,e2:12,d1:9,pj:22,pg:7,aprov:55.7,cam:0,caz:0,cav:0,h715:5,men:2,gpp:0,pago:1},
{ano:2025,col:36,nome:"Leandro Miranda",pos:"MEI",pts:43,g:5,as:8,gas:13,zmv:0,v4:20,e2:24,d1:8,pj:24,pg:5,aprov:54.2,cam:0,caz:0,cav:0,h715:5,men:7,gpp:0.21,pago:1},
{ano:2025,col:37,nome:"Dênio",pos:"ATA",pts:33,g:3,as:1,gas:4,zmv:0,v4:16,e2:12,d1:3,pj:13,pg:3,aprov:59.6,cam:0,caz:0,cav:0,h715:2,men:0,gpp:0.23,pago:1},
{ano:2025,col:38,nome:"Carluxo",pos:"ZAG",pts:29,g:0,as:3,gas:3,zmv:5,v4:16,e2:6,d1:4,pj:11,pg:4,aprov:59.1,cam:1,caz:0,cav:0,h715:4,men:0,gpp:0,pago:1},
{ano:2025,col:39,nome:"Flávio Augusto",pos:"ATA",pts:25,g:2,as:0,gas:2,zmv:2,v4:12,e2:8,d1:3,pj:10,pg:3,aprov:57.5,cam:0,caz:0,cav:0,h715:4,men:1,gpp:0.2,pago:1},
{ano:2025,col:40,nome:"José Augusto - Guto",pos:"ALA",pts:0,g:0,as:0,gas:0,zmv:0,v4:0,e2:0,d1:0,pj:0,pg:0,aprov:0,cam:0,caz:0,cav:0,h715:0,men:0,gpp:0,pago:1},
{ano:2025,col:41,nome:"James",pos:"ZAG",pts:100,g:1,as:6,gas:7,zmv:8,v4:68,e2:14,d1:14,pj:38,pg:17,aprov:63.2,cam:1,caz:0,cav:0,h715:5,men:0,gpp:0.03,pago:1},
{ano:2025,col:42,nome:"Bebeto",pos:"ATA",pts:87,g:12,as:3,gas:15,zmv:0,v4:68,e2:10,d1:8,pj:30,pg:15,aprov:71.7,cam:0,caz:0,cav:1,h715:4,men:0,gpp:0.4,pago:1},
{ano:2025,col:43,nome:"Marcondes",pos:"MEI",pts:62,g:5,as:3,gas:8,zmv:0,v4:44,e2:16,d1:8,pj:27,pg:11,aprov:63,cam:0,caz:0,cav:0,h715:2,men:4,gpp:0.19,pago:1},
{ano:2025,col:44,nome:"Bruninho - Dudu",pos:"ATA",pts:49,g:12,as:4,gas:16,zmv:1,v4:36,e2:4,d1:6,pj:17,pg:9,aprov:67.6,cam:0,caz:0,cav:0,h715:3,men:0,gpp:0.71,pago:1},
{ano:2025,col:45,nome:"Marcão",pos:"ZAG",pts:46,g:0,as:1,gas:1,zmv:3,v4:20,e2:16,d1:13,pj:26,pg:5,aprov:47.1,cam:1,caz:0,cav:0,h715:0,men:1,gpp:0,pago:1},
{ano:2025,col:46,nome:"Moisés",pos:"MEI",pts:45,g:7,as:5,gas:12,zmv:0,v4:36,e2:6,d1:4,pj:16,pg:9,aprov:71.9,cam:1,caz:0,cav:0,h715:2,men:1,gpp:0.44,pago:1},
{ano:2025,col:47,nome:"Tamerson",pos:"ZAG",pts:37,g:1,as:0,gas:1,zmv:4,v4:24,e2:8,d1:3,pj:13,pg:6,aprov:67.3,cam:0,caz:0,cav:0,h715:2,men:0,gpp:0.08,pago:1},
{ano:2025,col:48,nome:"Lucas Falcão",pos:"ATA",pts:40,g:6,as:5,gas:11,zmv:0,v4:20,e2:6,d1:8,pj:16,pg:5,aprov:53.1,cam:1,caz:0,cav:0,h715:7,men:0,gpp:0.38,pago:1},
{ano:2025,col:49,nome:"Diogo Prata",pos:"ALA",pts:21,g:2,as:2,gas:4,zmv:0,v4:12,e2:8,d1:2,pj:9,pg:3,aprov:61.1,cam:2,caz:0,cav:0,h715:1,men:0,gpp:0.22,pago:1},
{ano:2025,col:50,nome:"Cláudio Pirulito",pos:"ATA",pts:18,g:0,as:0,gas:0,zmv:0,v4:8,e2:8,d1:3,pj:9,pg:2,aprov:52.8,cam:0,caz:0,cav:0,h715:1,men:1,gpp:0,pago:1},
{ano:2025,col:51,nome:"Rodrigo Bonfim",pos:"ALA",pts:18,g:1,as:0,gas:1,zmv:0,v4:8,e2:10,d1:1,pj:8,pg:2,aprov:59.4,cam:0,caz:0,cav:0,h715:1,men:1,gpp:0.13,pago:1},
{ano:2025,col:52,nome:"Ramon",pos:"ZAG",pts:17,g:0,as:1,gas:1,zmv:0,v4:12,e2:4,d1:1,pj:6,pg:3,aprov:70.8,cam:0,caz:0,cav:0,h715:0,men:0,gpp:0,pago:1},
{ano:2025,col:53,nome:"Ronaldo",pos:"ATA",pts:14,g:0,as:1,gas:1,zmv:0,v4:8,e2:4,d1:2,pj:6,pg:2,aprov:58.3,cam:0,caz:0,cav:0,h715:0,men:0,gpp:0,pago:1},
{ano:2025,col:54,nome:"Falcão",pos:"ATA",pts:20,g:6,as:0,gas:6,zmv:0,v4:12,e2:2,d1:5,pj:9,pg:3,aprov:52.8,cam:0,caz:0,cav:0,h715:1,men:0,gpp:0.67,pago:1},
{ano:2025,col:55,nome:"Sérgio Ludmer",pos:"ATA",pts:13,g:1,as:2,gas:3,zmv:0,v4:8,e2:2,d1:3,pj:7,pg:2,aprov:46.4,cam:0,caz:0,cav:0,h715:0,men:0,gpp:0.14,pago:1},
{ano:2025,col:56,nome:"Moacyr",pos:"ZAG",pts:10,g:0,as:1,gas:1,zmv:1,v4:4,e2:6,d1:3,pj:4,pg:1,aprov:81.3,cam:0,caz:0,cav:0,h715:0,men:0,gpp:0,pago:1},
{ano:2025,col:57,nome:"Pedrinho",pos:"ATA",pts:16,g:4,as:0,gas:4,zmv:0,v4:16,e2:2,d1:2,pj:7,pg:4,aprov:71.4,cam:0,caz:0,cav:0,h715:0,men:2,gpp:0.57,pago:1},
{ano:2025,col:58,nome:"Bruno Sardinha",pos:"MEI",pts:8,g:0,as:0,gas:0,zmv:0,v4:0,e2:8,d1:4,pj:4,pg:0,aprov:75,cam:0,caz:0,cav:0,h715:0,men:0,gpp:0,pago:1},
{ano:2025,col:59,nome:"Zé Luis",pos:"ATA",pts:8,g:0,as:0,gas:0,zmv:0,v4:0,e2:8,d1:4,pj:4,pg:0,aprov:75,cam:0,caz:0,cav:0,h715:0,men:0,gpp:0,pago:1},
{ano:2025,col:60,nome:"Floriano",pos:"MEI",pts:3,g:0,as:0,gas:0,zmv:0,v4:0,e2:2,d1:1,pj:2,pg:0,aprov:37.5,cam:0,caz:0,cav:0,h715:0,men:0,gpp:0,pago:1},
{ano:2025,col:61,nome:"Matheus irmão Marcão",pos:"MEI",pts:3,g:1,as:0,gas:1,zmv:0,v4:0,e2:2,d1:1,pj:2,pg:0,aprov:37.5,cam:0,caz:0,cav:0,h715:0,men:0,gpp:0.5,pago:1},
{ano:2025,col:62,nome:"Tuk",pos:"ZAG",pts:3,g:0,as:0,gas:0,zmv:0,v4:0,e2:2,d1:1,pj:1,pg:0,aprov:75,cam:0,caz:0,cav:0,h715:1,men:0,gpp:0,pago:1},
{ano:2025,col:63,nome:"Davi irmão Marcão",pos:"MEI",pts:1,g:0,as:1,gas:1,zmv:0,v4:0,e2:2,d1:1,pj:2,pg:0,aprov:37.5,cam:0,caz:0,cav:0,h715:0,men:1,gpp:0,pago:1},
{ano:2025,col:64,nome:"Marcos Correia",pos:"MEI",pts:1,g:0,as:0,gas:0,zmv:0,v4:0,e2:2,d1:1,pj:2,pg:0,aprov:37.5,cam:0,caz:0,cav:0,h715:0,men:1,gpp:0,pago:1},
{ano:2025,col:65,nome:"Deninho",pos:"ATA",pts:0,g:0,as:0,gas:0,zmv:0,v4:0,e2:0,d1:0,pj:0,pg:0,aprov:0,cam:0,caz:0,cav:0,h715:0,men:0,gpp:0,pago:1},
{ano:2025,col:66,nome:"João Mascarenhas",pos:"ZAG",pts:0,g:0,as:0,gas:0,zmv:0,v4:0,e2:0,d1:0,pj:0,pg:0,aprov:0,cam:0,caz:0,cav:0,h715:0,men:0,gpp:0,pago:1},
{ano:2025,col:67,nome:"Leilton",pos:"ZAG",pts:0,g:0,as:0,gas:0,zmv:0,v4:0,e2:0,d1:0,pj:0,pg:0,aprov:0,cam:0,caz:0,cav:0,h715:0,men:0,gpp:0,pago:1},
{ano:2025,col:68,nome:"Raphael Kapazi",pos:"ZAG",pts:0,g:0,as:0,gas:0,zmv:0,v4:0,e2:0,d1:0,pj:0,pg:0,aprov:0,cam:0,caz:0,cav:0,h715:0,men:0,gpp:0,pago:1},
{ano:2025,col:69,nome:"Ricardo",pos:"ZAG",pts:0,g:0,as:0,gas:0,zmv:0,v4:0,e2:0,d1:0,pj:0,pg:0,aprov:0,cam:0,caz:0,cav:0,h715:0,men:0,gpp:0,pago:1},
{ano:2025,col:70,nome:"Roberto",pos:"ATA",pts:0,g:0,as:0,gas:0,zmv:0,v4:0,e2:0,d1:0,pj:0,pg:0,aprov:0,cam:0,caz:0,cav:0,h715:0,men:0,gpp:0,pago:1},
{ano:2025,col:71,nome:"Rodrigo Uchôa",pos:"MEI",pts:0,g:0,as:0,gas:0,zmv:0,v4:0,e2:0,d1:0,pj:0,pg:0,aprov:0,cam:0,caz:0,cav:0,h715:0,men:0,gpp:0,pago:1},
{ano:2026,col:1,nome:"Bruno Marcel",pos:"ATA",pts:357,g:96,as:55,gas:151,zmv:0,v4:248,e2:40,d1:55,pj:135,pg:62,aprov:63.5,cam:0,caz:0,cav:0,h715:14,men:0,gpp:0.71,pago:1},
{ano:2026,col:2,nome:"Elvis",pos:"ATA",pts:334,g:88,as:66,gas:154,zmv:0,v4:224,e2:38,d1:59,pj:132,pg:57,aprov:60.8,cam:0,caz:0,cav:0,h715:16,men:1,gpp:0.67,pago:1},
{ano:2026,col:3,nome:"Theo",pos:"MEI",pts:280,g:21,as:20,gas:41,zmv:12,v4:192,e2:40,d1:40,pj:106,pg:48,aprov:64.2,cam:0,caz:0,cav:0,h715:14,men:2,gpp:0.2,pago:1},
{ano:2026,col:4,nome:"Leudes",pos:"MEI",pts:280,g:55,as:26,gas:81,zmv:5,v4:204,e2:34,d1:34,pj:101,pg:51,aprov:67.3,cam:0,caz:0,cav:0,h715:11,men:1,gpp:0.54,pago:1},
{ano:2026,col:5,nome:"Geromel",pos:"ZAG",pts:253,g:6,as:8,gas:14,zmv:29,v4:176,e2:36,d1:29,pj:90,pg:43,aprov:66.9,cam:3,caz:1,cav:0,h715:20,men:1,gpp:0.07,pago:1},
{ano:2026,col:6,nome:"Jubrant",pos:"ALA",pts:233,g:12,as:12,gas:24,zmv:8,v4:152,e2:24,d1:44,pj:95,pg:38,aprov:57.9,cam:1,caz:0,cav:0,h715:14,men:0,gpp:0.13,pago:1},
{ano:2026,col:7,nome:"MM",pos:"ATA",pts:232,g:41,as:19,gas:60,zmv:0,v4:140,e2:38,d1:46,pj:99,pg:35,aprov:56.6,cam:0,caz:0,cav:0,h715:8,men:0,gpp:0.41,pago:1},
{ano:2026,col:8,nome:"Nestor",pos:"ZAG",pts:213,g:0,as:0,gas:0,zmv:13,v4:132,e2:34,d1:35,pj:85,pg:33,aprov:59.1,cam:1,caz:0,cav:0,h715:13,men:0,gpp:0,pago:1},
{ano:2026,col:9,nome:"Júnior",pos:"MEI",pts:195,g:10,as:9,gas:19,zmv:6,v4:120,e2:28,d1:35,pj:79,pg:30,aprov:57.9,cam:2,caz:0,cav:0,h715:14,men:0,gpp:0.13,pago:1},
{ano:2026,col:10,nome:"Carluxo",pos:"ZAG",pts:192,g:1,as:2,gas:3,zmv:14,v4:132,e2:24,d1:27,pj:72,pg:33,aprov:63.5,cam:3,caz:1,cav:0,h715:17,men:1,gpp:0.01,pago:1},
{ano:2026,col:11,nome:"Moisés",pos:"MEI",pts:191,g:33,as:25,gas:58,zmv:0,v4:136,e2:22,d1:26,pj:70,pg:34,aprov:65.7,cam:0,caz:0,cav:0,h715:7,men:0,gpp:0.47,pago:1},
{ano:2026,col:12,nome:"Neto",pos:"MEI",pts:191,g:13,as:13,gas:26,zmv:1,v4:132,e2:30,d1:18,pj:66,pg:32,aprov:68.2,cam:0,caz:0,cav:0,h715:11,men:0,gpp:0.2,pago:1},
{ano:2026,col:13,nome:"Mauricinho",pos:"MEI",pts:177,g:28,as:28,gas:56,zmv:0,v4:108,e2:32,d1:37,pj:80,pg:26,aprov:55.3,cam:0,caz:0,cav:0,h715:6,men:2,gpp:0.35,pago:1},
{ano:2026,col:14,nome:"Juliano",pos:"ALA",pts:172,g:4,as:4,gas:8,zmv:14,v4:120,e2:22,d1:17,pj:56,pg:30,aprov:71,cam:1,caz:0,cav:0,h715:14,men:0,gpp:0.07,pago:1},
{ano:2026,col:15,nome:"Álvaro",pos:"ZAG",pts:155,g:0,as:1,gas:1,zmv:5,v4:96,e2:16,d1:44,pj:74,pg:24,aprov:52.7,cam:0,caz:0,cav:1,h715:2,men:0,gpp:0,pago:1},
{ano:2026,col:16,nome:"Eduardo",pos:"ZAG",pts:152,g:0,as:9,gas:9,zmv:11,v4:92,e2:24,d1:26,pj:60,pg:23,aprov:59.2,cam:1,caz:0,cav:0,h715:11,men:0,gpp:0,pago:1},
{ano:2026,col:17,nome:"Victor Uchôa",pos:"ZAG",pts:145,g:3,as:2,gas:5,zmv:11,v4:92,e2:22,d1:24,pj:56,pg:23,aprov:61.6,cam:0,caz:0,cav:0,h715:7,men:0,gpp:0.05,pago:1},
{ano:2026,col:18,nome:"Marcão",pos:"ZAG",pts:135,g:9,as:3,gas:12,zmv:11,v4:104,e2:14,d1:24,pj:57,pg:26,aprov:62.3,cam:0,caz:0,cav:0,h715:2,men:3,gpp:0.16,pago:1},
{ano:2026,col:19,nome:"Marcos SR",pos:"ALA",pts:137,g:3,as:4,gas:7,zmv:6,v4:88,e2:24,d1:20,pj:54,pg:23,aprov:61.1,cam:0,caz:0,cav:0,h715:8,men:1,gpp:0.06,pago:1},
{ano:2026,col:20,nome:"Aldo",pos:"ATA",pts:133,g:40,as:8,gas:48,zmv:0,v4:88,e2:16,d1:27,pj:56,pg:21,aprov:58.5,cam:0,caz:0,cav:0,h715:5,men:1,gpp:0.71,pago:1},
{ano:2026,col:21,nome:"Chico Gol",pos:"ATA",pts:133,g:36,as:17,gas:53,zmv:0,v4:88,e2:18,d1:21,pj:52,pg:22,aprov:61.1,cam:0,caz:0,cav:0,h715:6,men:0,gpp:0.69,pago:1},
{ano:2026,col:22,nome:"Sodré",pos:"ATA",pts:118,g:31,as:30,gas:61,zmv:2,v4:108,e2:10,d1:13,pj:45,pg:27,aprov:72.8,cam:0,caz:0,cav:0,h715:5,men:6,gpp:0.69,pago:1},
{ano:2026,col:23,nome:"Ugo",pos:"ZAG",pts:122,g:6,as:4,gas:10,zmv:15,v4:108,e2:16,d1:9,pj:44,pg:27,aprov:75.6,cam:2,caz:0,cav:2,h715:3,men:2,gpp:0.14,pago:1},
{ano:2026,col:24,nome:"Vagner Paes",pos:"ATA",pts:113,g:12,as:14,gas:26,zmv:0,v4:80,e2:20,d1:24,pj:54,pg:20,aprov:57.4,cam:0,caz:0,cav:0,h715:4,men:5,gpp:0.22,pago:1},
{ano:2026,col:25,nome:"Denilson",pos:"ALA",pts:120,g:23,as:7,gas:30,zmv:0,v4:68,e2:14,d1:32,pj:54,pg:18,aprov:52.8,cam:0,caz:0,cav:0,h715:6,men:0,gpp:0.43,pago:1},
{ano:2026,col:26,nome:"Marcondes",pos:"MEI",pts:111,g:7,as:7,gas:14,zmv:0,v4:84,e2:12,d1:15,pj:42,pg:21,aprov:66.1,cam:0,caz:0,cav:0,h715:3,men:1,gpp:0.17,pago:1},
{ano:2026,col:27,nome:"Matheus irmão Marcão",pos:"MEI",pts:106,g:13,as:16,gas:29,zmv:0,v4:80,e2:16,d1:9,pj:38,pg:20,aprov:69.1,cam:0,caz:0,cav:0,h715:1,men:0,gpp:0.34,pago:1},
{ano:2026,col:28,nome:"Lucas Falcão",pos:"ATA",pts:102,g:10,as:10,gas:20,zmv:0,v4:64,e2:12,d1:23,pj:46,pg:16,aprov:53.8,cam:1,caz:0,cav:0,h715:7,men:1,gpp:0.22,pago:1},
{ano:2026,col:29,nome:"Marcelo",pos:"MEI",pts:103,g:3,as:9,gas:12,zmv:0,v4:68,e2:10,d1:20,pj:43,pg:18,aprov:57,cam:0,caz:0,cav:0,h715:5,men:0,gpp:0.07,pago:1},
{ano:2026,col:30,nome:"Emanuel",pos:"MEI",pts:94,g:3,as:8,gas:11,zmv:1,v4:76,e2:10,d1:19,pj:43,pg:19,aprov:61,cam:0,caz:0,cav:0,h715:1,men:4,gpp:0.07,pago:1},
{ano:2026,col:31,nome:"Emanuel - Theo",pos:"MEI",pts:82,g:5,as:3,gas:8,zmv:0,v4:60,e2:10,d1:10,pj:30,pg:15,aprov:66.7,cam:0,caz:0,cav:0,h715:2,men:0,gpp:0.17,pago:1},
{ano:2026,col:32,nome:"Leandro Sampaio",pos:"ZAG",pts:73,g:4,as:2,gas:6,zmv:4,v4:52,e2:8,d1:14,pj:30,pg:13,aprov:61.7,cam:0,caz:0,cav:0,h715:5,men:2,gpp:0.13,pago:1},
{ano:2026,col:33,nome:"Alberlan",pos:"ALA",pts:77,g:7,as:3,gas:10,zmv:3,v4:52,e2:8,d1:12,pj:28,pg:13,aprov:64.3,cam:0,caz:0,cav:0,h715:5,men:0,gpp:0.25,pago:1},
{ano:2026,col:34,nome:"Flávio Augusto",pos:"ATA",pts:62,g:0,as:4,gas:4,zmv:0,v4:36,e2:12,d1:17,pj:32,pg:9,aprov:50.8,cam:0,caz:0,cav:0,h715:3,men:2,gpp:0,pago:1},
{ano:2026,col:35,nome:"Pedro",pos:"ATA",pts:56,g:7,as:7,gas:14,zmv:0,v4:44,e2:6,d1:7,pj:21,pg:11,aprov:67.9,cam:0,caz:0,cav:0,h715:2,men:1,gpp:0.33,pago:1},
{ano:2026,col:36,nome:"Gutemberg",pos:"ATA",pts:31,g:5,as:6,gas:11,zmv:1,v4:32,e2:10,d1:15,pj:28,pg:8,aprov:50.9,cam:0,caz:0,cav:0,h715:1,men:9,gpp:0.18,pago:1},
{ano:2026,col:37,nome:"Diogo Leão",pos:"MEI",pts:47,g:2,as:0,gas:2,zmv:0,v4:36,e2:2,d1:7,pj:17,pg:9,aprov:66.2,cam:0,caz:0,cav:0,h715:2,men:0,gpp:0.12,pago:1},
{ano:2026,col:38,nome:"Vinicius",pos:"ZAG",pts:44,g:1,as:1,gas:2,zmv:4,v4:28,e2:6,d1:6,pj:16,pg:7,aprov:62.5,cam:0,caz:0,cav:0,h715:4,men:0,gpp:0.06,pago:1},
{ano:2026,col:39,nome:"Wagner Melo",pos:"ATA",pts:21,g:14,as:5,gas:19,zmv:0,v4:20,e2:10,d1:17,pj:27,pg:5,aprov:43.5,cam:0,caz:0,cav:0,h715:4,men:10,gpp:0.52,pago:1},
{ano:2026,col:40,nome:"Régis",pos:"ZAG",pts:38,g:0,as:1,gas:1,zmv:1,v4:20,e2:8,d1:9,pj:17,pg:5,aprov:54.4,cam:0,caz:0,cav:0,h715:1,men:0,gpp:0,pago:1},
{ano:2026,col:41,nome:"David Pereira",pos:"ATA",pts:32,g:0,as:0,gas:0,zmv:2,v4:24,e2:4,d1:7,pj:15,pg:5,aprov:58.3,cam:0,caz:0,cav:0,h715:3,men:2,gpp:0,pago:1},
{ano:2026,col:42,nome:"Arthur",pos:"ALA",pts:35,g:0,as:0,gas:0,zmv:0,v4:16,e2:10,d1:7,pj:16,pg:4,aprov:51.6,cam:0,caz:0,cav:0,h715:2,men:0,gpp:0,pago:1},
{ano:2026,col:43,nome:"Jefferson",pos:"ATA",pts:35,g:4,as:6,gas:10,zmv:0,v4:28,e2:2,d1:5,pj:12,pg:8,aprov:72.9,cam:0,caz:0,cav:0,h715:0,men:0,gpp:0.33,pago:1},
{ano:2026,col:44,nome:"Guedes",pos:"ZAG",pts:27,g:0,as:0,gas:0,zmv:2,v4:12,e2:6,d1:6,pj:12,pg:3,aprov:50,cam:0,caz:0,cav:0,h715:6,men:1,gpp:0,pago:1},
{ano:2026,col:45,nome:"James",pos:"ZAG",pts:22,g:0,as:0,gas:0,zmv:2,v4:20,e2:2,d1:1,pj:6,pg:5,aprov:95.8,cam:0,caz:0,cav:0,h715:0,men:0,gpp:0,pago:1},
{ano:2026,col:46,nome:"Rodrigo Uchôa",pos:"MEI",pts:15,g:3,as:0,gas:3,zmv:0,v4:4,e2:6,d1:4,pj:8,pg:1,aprov:43.8,cam:0,caz:0,cav:0,h715:1,men:0,gpp:0.38,pago:1},
{ano:2026,col:47,nome:"Henrique Vasconcellos",pos:"ZAG",pts:9,g:0,as:0,gas:0,zmv:0,v4:12,e2:2,d1:1,pj:5,pg:3,aprov:75,cam:0,caz:0,cav:0,h715:0,men:2,gpp:0,pago:1},
{ano:2026,col:48,nome:"Bebeto",pos:"ATA",pts:9,g:0,as:0,gas:0,zmv:0,v4:8,e2:0,d1:0,pj:2,pg:2,aprov:100,cam:0,caz:0,cav:0,h715:1,men:0,gpp:0,pago:1},
{ano:2026,col:49,nome:"Bruninho - Dudu",pos:"ATA",pts:8,g:1,as:1,gas:2,zmv:0,v4:4,e2:2,d1:2,pj:4,pg:1,aprov:50,cam:0,caz:0,cav:0,h715:0,men:0,gpp:0.25,pago:1},
{ano:2026,col:50,nome:"Falcão",pos:"ATA",pts:7,g:0,as:0,gas:0,zmv:0,v4:4,e2:2,d1:1,pj:3,pg:1,aprov:58.3,cam:0,caz:0,cav:0,h715:0,men:0,gpp:0,pago:1},
{ano:2026,col:51,nome:"Reims",pos:"MEI",pts:4,g:0,as:0,gas:0,zmv:0,v4:4,e2:2,d1:1,pj:3,pg:1,aprov:58.3,cam:0,caz:0,cav:0,h715:0,men:1,gpp:0,pago:1},
{ano:2026,col:52,nome:"Dênio",pos:"ATA",pts:5,g:0,as:0,gas:0,zmv:0,v4:0,e2:2,d1:2,pj:3,pg:0,aprov:33.3,cam:0,caz:0,cav:0,h715:1,men:0,gpp:0,pago:1},
{ano:2026,col:53,nome:"Zé Luis",pos:"ATA",pts:5,g:0,as:0,gas:0,zmv:0,v4:4,e2:0,d1:1,pj:2,pg:1,aprov:62.5,cam:0,caz:0,cav:0,h715:0,men:0,gpp:0,pago:1},
{ano:2026,col:54,nome:"Wlade",pos:"ATA",pts:4,g:1,as:0,gas:1,zmv:0,v4:0,e2:0,d1:3,pj:3,pg:0,aprov:25,cam:0,caz:0,cav:0,h715:1,men:0,gpp:0.33,pago:1},
{ano:2026,col:55,nome:"Moacyr",pos:"ZAG",pts:3,g:0,as:0,gas:0,zmv:0,v4:0,e2:2,d1:1,pj:2,pg:0,aprov:37.5,cam:0,caz:0,cav:0,h715:0,men:0,gpp:0,pago:1},
{ano:2026,col:56,nome:"Bruno Sardinha",pos:"MEI",pts:0,g:0,as:0,gas:0,zmv:0,v4:0,e2:0,d1:0,pj:0,pg:0,aprov:0,cam:0,caz:0,cav:0,h715:0,men:0,gpp:0,pago:1},
{ano:2026,col:57,nome:"Cláudio Pirulito",pos:"ATA",pts:0,g:0,as:0,gas:0,zmv:0,v4:0,e2:0,d1:0,pj:0,pg:0,aprov:0,cam:0,caz:0,cav:0,h715:0,men:0,gpp:0,pago:1},
{ano:2026,col:58,nome:"Davi irmão Marcão",pos:"MEI",pts:0,g:0,as:0,gas:0,zmv:0,v4:0,e2:0,d1:0,pj:0,pg:0,aprov:0,cam:0,caz:0,cav:0,h715:0,men:0,gpp:0,pago:1},
{ano:2026,col:59,nome:"Davi Noca",pos:"ZAG",pts:0,g:0,as:0,gas:0,zmv:0,v4:0,e2:0,d1:0,pj:0,pg:0,aprov:0,cam:0,caz:0,cav:0,h715:0,men:0,gpp:0,pago:1},
{ano:2026,col:60,nome:"Deninho",pos:"ATA",pts:0,g:0,as:0,gas:0,zmv:0,v4:0,e2:0,d1:0,pj:0,pg:0,aprov:0,cam:0,caz:0,cav:0,h715:0,men:0,gpp:0,pago:1},
{ano:2026,col:61,nome:"Diogo Prata",pos:"ALA",pts:0,g:0,as:0,gas:0,zmv:0,v4:0,e2:0,d1:0,pj:0,pg:0,aprov:0,cam:0,caz:0,cav:0,h715:0,men:0,gpp:0,pago:1},
{ano:2026,col:62,nome:"Floriano",pos:"MEI",pts:0,g:0,as:0,gas:0,zmv:0,v4:0,e2:0,d1:0,pj:0,pg:0,aprov:0,cam:0,caz:0,cav:0,h715:0,men:0,gpp:0,pago:1},
{ano:2026,col:63,nome:"João Mascarenhas",pos:"ZAG",pts:0,g:0,as:0,gas:0,zmv:0,v4:0,e2:0,d1:0,pj:0,pg:0,aprov:0,cam:0,caz:0,cav:0,h715:0,men:0,gpp:0,pago:1},
{ano:2026,col:64,nome:"Jorge",pos:"ZAG",pts:0,g:0,as:0,gas:0,zmv:0,v4:0,e2:0,d1:0,pj:0,pg:0,aprov:0,cam:0,caz:0,cav:0,h715:0,men:0,gpp:0,pago:1},
{ano:2026,col:65,nome:"José Augusto - Guto",pos:"ATA",pts:0,g:0,as:0,gas:0,zmv:0,v4:0,e2:0,d1:0,pj:0,pg:0,aprov:0,cam:0,caz:0,cav:0,h715:0,men:0,gpp:0,pago:1},
{ano:2026,col:67,nome:"Leandro Miranda",pos:"MEI",pts:0,g:0,as:0,gas:0,zmv:0,v4:0,e2:0,d1:0,pj:0,pg:0,aprov:0,cam:0,caz:0,cav:0,h715:0,men:0,gpp:0,pago:1},
{ano:2026,col:68,nome:"Leilton",pos:"ZAG",pts:0,g:0,as:0,gas:0,zmv:0,v4:0,e2:0,d1:0,pj:0,pg:0,aprov:0,cam:0,caz:0,cav:0,h715:0,men:0,gpp:0,pago:1},
{ano:2026,col:69,nome:"Marcos Correia",pos:"MEI",pts:0,g:0,as:0,gas:0,zmv:0,v4:0,e2:0,d1:0,pj:0,pg:0,aprov:0,cam:0,caz:0,cav:0,h715:0,men:0,gpp:0,pago:1},
{ano:2026,col:70,nome:"Netinho",pos:"MEI",pts:0,g:0,as:0,gas:0,zmv:0,v4:0,e2:0,d1:0,pj:0,pg:0,aprov:0,cam:0,caz:0,cav:0,h715:0,men:0,gpp:0,pago:1},
{ano:2026,col:71,nome:"Pedrinho",pos:"ATA",pts:0,g:0,as:0,gas:0,zmv:0,v4:0,e2:0,d1:0,pj:0,pg:0,aprov:0,cam:0,caz:0,cav:0,h715:0,men:0,gpp:0,pago:1},
{ano:2026,col:72,nome:"Ramon",pos:"ZAG",pts:0,g:0,as:0,gas:0,zmv:0,v4:0,e2:0,d1:0,pj:0,pg:0,aprov:0,cam:0,caz:0,cav:0,h715:0,men:0,gpp:0,pago:1},
{ano:2026,col:73,nome:"Raphael Kapazi",pos:"ZAG",pts:0,g:0,as:0,gas:0,zmv:0,v4:0,e2:0,d1:0,pj:0,pg:0,aprov:0,cam:0,caz:0,cav:0,h715:0,men:0,gpp:0,pago:1},
{ano:2026,col:74,nome:"Ricardo",pos:"ZAG",pts:0,g:0,as:0,gas:0,zmv:0,v4:0,e2:0,d1:0,pj:0,pg:0,aprov:0,cam:0,caz:0,cav:0,h715:0,men:0,gpp:0,pago:1},
{ano:2026,col:75,nome:"Roberto",pos:"ATA",pts:0,g:0,as:0,gas:0,zmv:0,v4:0,e2:0,d1:0,pj:0,pg:0,aprov:0,cam:0,caz:0,cav:0,h715:0,men:0,gpp:0,pago:1},
{ano:2026,col:76,nome:"Ronaldo",pos:"ATA",pts:0,g:0,as:0,gas:0,zmv:0,v4:0,e2:0,d1:0,pj:0,pg:0,aprov:0,cam:0,caz:0,cav:0,h715:0,men:0,gpp:0,pago:1},
{ano:2026,col:77,nome:"Sérgio Ludmer",pos:"ATA",pts:0,g:0,as:0,gas:0,zmv:0,v4:0,e2:0,d1:0,pj:0,pg:0,aprov:0,cam:0,caz:0,cav:0,h715:0,men:0,gpp:0,pago:1},
{ano:2026,col:78,nome:"Tamerson",pos:"ZAG",pts:0,g:0,as:0,gas:0,zmv:0,v4:0,e2:0,d1:0,pj:0,pg:0,aprov:0,cam:0,caz:0,cav:0,h715:0,men:0,gpp:0,pago:1},
{ano:2026,col:79,nome:"Tuk",pos:"ZAG",pts:0,g:0,as:0,gas:0,zmv:0,v4:0,e2:0,d1:0,pj:0,pg:0,aprov:0,cam:0,caz:0,cav:0,h715:0,men:0,gpp:0,pago:1},
{ano:2026,col:80,nome:"Rodrigo Bonfim",pos:"ALA",pts:-3,g:0,as:0,gas:0,zmv:0,v4:0,e2:0,d1:0,pj:0,pg:0,aprov:0,cam:0,caz:0,cav:0,h715:0,men:1,gpp:0,pago:1}
];

// ════════════════════════════════════════════
// CONFIG
// ════════════════════════════════════════════
const P=['#5aa81a','#22d3ee','#f59e0b','#f97316','#a855f7','#3b82f6','#ec4899','#14b8a6','#84cc16','#e63c41','#0ea5e9','#d946ef','#fb923c','#9be34a','#facc15','#8b5cf6','#fb7185','#34d399','#60a5fa','#c084fc'];
const TOP_OPTS=[5,8,10,15,20,0]; // 0=Todos

// Per-chart top-N state (initial default)
const TS={GC:10,Ranking:10,Aprov:10,Dist:10,Heat:10,IEG:10,Off:10,Eff:10,GoalYear:10,ZMV:10,Reg:10,Disc:10,DiscImp:10,FP:10,Evol:8,PtsYear:8,Table:0};

// Map: domId -> key
const TN_MAP={tnRanking:'Ranking',tnAprov:'Aprov',tnDist:'Dist',tnHeat:'Heat',tnIEG:'IEG',tnOff:'Off',tnEff:'Eff',tnGoalYear:'GoalYear',tnZMV:'ZMV',tnReg:'Reg',tnDisc:'Disc',tnDiscImp:'DiscImp',tnFP:'FP',tnGC:'GC',tnEvol:'Evol',tnPtsYear:'PtsYear',tnTable:'Table'};

let rawData=[],filteredData=[],charts={},searchQ='',curPage=1;
const isDark=()=>document.documentElement.classList.contains('dark');
const escG=()=>innerWidth>=3200?1.7:innerWidth>=2200?1.25:1;
const fontesAmpliadas=new WeakSet();
function ampliaGrafico(cfg){
  const k=escG(); if(k===1) return;
  const anda=(o,n)=>{ if(!o||typeof o!=='object'||n>7) return;
    for(const c in o){ const v=o[c];
      if(c==='font'&&v&&typeof v==='object'&&typeof v.size==='number'){ if(!fontesAmpliadas.has(v)){ o[c]=Object.assign({},v,{size:Math.round(v.size*k)}); fontesAmpliadas.add(o[c]); } }
      else anda(v,n+1); } };
  anda(cfg.options,0); ((cfg.data&&cfg.data.datasets)||[]).forEach(d=>anda(d.datalabels,0));
  const pd=cfg.options&&cfg.options.layout&&cfg.options.layout.padding;
  if(pd&&typeof pd==='object') for(const c in pd) pd[c]=Math.round(pd[c]*k);
}
const gc=()=>({color:isDark()?'#eef1ff':'#0b1233',plugins:{legend:{labels:{color:isDark()?'#8d9be0':'#2b3a8c',font:{size:12}}}},scales:{x:{ticks:{color:isDark()?'#8d9be0':'#2b3a8c',font:{size:12}},grid:{color:isDark()?'rgba(255,255,255,.04)':'rgba(0,0,0,.05)'}},y:{ticks:{color:isDark()?'#8d9be0':'#2b3a8c',font:{size:12}},grid:{color:isDark()?'rgba(255,255,255,.04)':'rgba(0,0,0,.05)'}}}});
/* Gráficos: o rótulo de valor no fim da barra e os nomes longos precisam caber no canvas (celular) */
function quebraNome(s,max,linhas){
  s=String(s); if(s.length<=max) return s;
  const pal=s.split(' '), lin=[]; let cur='';
  pal.forEach(p=>{ if(!cur) cur=p; else if((cur+' '+p).length<=max) cur+=' '+p; else { lin.push(cur); cur=p; } });
  if(cur) lin.push(cur);
  let r=lin.slice(0,linhas);
  if(lin.length>linhas) r[linhas-1]=r[linhas-1]+' '+lin.slice(linhas).join(' ');
  r=r.map(x=>x.length>max?x.slice(0,max-1)+'…':x);
  return r.length===1?r[0]:r;
}
function ajustaGrafico(cfg){
  const o=cfg.options||(cfg.options={}), t=cfg.type;
  if(t!=='bar'&&t!=='line') return;
  const mob=window.innerWidth<=768, H=o.indexAxis==='y';
  const dl=(o.plugins&&o.plugins.datalabels)||null;
  const fim=!!(dl&&dl.anchor==='end'&&dl.display!==false);
  const L=o.layout=Object.assign({},o.layout);
  const pd=L.padding=Object.assign({top:0,right:0,bottom:0,left:0},(L.padding&&typeof L.padding==='object')?L.padding:{});
  if(t==='bar'&&fim){ if(H) pd.right=Math.max(pd.right,mob?52:44); else pd.top=Math.max(pd.top,28); }
  if(t==='line'&&dl&&dl.display!==false) pd.right=Math.max(pd.right,mob?24:16);
  if(mob&&H&&o.scales&&o.scales.y&&cfg.data&&Array.isArray(cfg.data.labels)){
    const lab=cfg.data.labels, n=lab.length, tk=o.scales.y.ticks=Object.assign({},o.scales.y.ticks);
    const nome=v=>String(lab[v]!=null?lab[v]:v);
    tk.callback=n<=12 ? (v=>quebraNome(nome(v),15,2)) : (v=>{const s=nome(v);return s.length>15?s.slice(0,14)+'…':s;});
  }
}
const mc=(id,cfg)=>{if(charts[id])charts[id].destroy();const el=document.getElementById(id);if(!el)return;try{ajustaGrafico(cfg);ampliaGrafico(cfg);}catch(e){console.warn('ajustaGrafico',e);}charts[id]=new Chart(el,cfg);return charts[id];};
const dc=()=>{Object.values(charts).forEach(c=>c&&c.destroy());charts={};};
const sl=(arr,key)=>{const n=TS[key];return n===0?arr:arr.slice(0,n);};

// ════════════════════════════════════════════
// TOP-N BUTTON BUILDER
// ════════════════════════════════════════════
function buildBtns(domId,key){
  const el=document.getElementById(domId);if(!el)return;
  el.innerHTML=TOP_OPTS.map(n=>`<button class="tn${TS[key]===n?' on':''}" data-key="${key}" data-n="${n}" onclick="setTop('${key}',${n},this)">${n===0?'Todos':n}</button>`).join('');
}
function setTop(key,n,btn){
  TS[key]=n;
  btn.closest('.tn-group').querySelectorAll('.tn').forEach(b=>b.classList.remove('on'));
  btn.classList.add('on');
  const a=aggData(filteredData);
  ({Ranking:()=>chartRanking(a),Aprov:()=>chartAprov(a),Dist:()=>chartDist(a),Heat:()=>renderHeatmap(a),IEG:()=>renderIEG(a),Off:()=>chartOff(a),Eff:()=>chartEff(a),GoalYear:()=>chartGoalYear(),ZMV:()=>chartZMV(a),Reg:()=>renderRegularity(),Disc:()=>chartDisc(a),DiscImp:()=>chartDiscImp(a),FP:()=>renderFairPlay(a),GC:()=>chartGC(a),Evol:()=>chartEvol(),PtsYear:()=>chartPtsYear(),Table:()=>renderTable(1)})[key]?.();
}
function buildAllBtns(){Object.entries(TN_MAP).forEach(([id,k])=>buildBtns(id,k));}

// ════════════════════════════════════════════
// THEME / LOAD / INIT
// ════════════════════════════════════════════
function toggleTheme(){document.documentElement.classList.toggle('dark');document.getElementById('themeBtn').textContent=isDark()?'🌙':'☀️';dc();renderAll();}
function loadEmbedded(){rawData=recalcAprov([...EMBEDDED]);filteredData=[...rawData];init();}
function handleDrop(e){e.preventDefault();document.getElementById('dropZone').classList.remove('drag');const f=e.dataTransfer.files[0];if(f)loadFile(f);}
function loadFile(file){
  if(typeof XLSX==='undefined'){alert('⚠️ Biblioteca XLSX não carregou.\n\nVerifique sua conexão com a internet e recarregue a página.');return;}
  const r=new FileReader();
  r.onload=e=>{try{let d;if(file.name.endsWith('.csv')){const wb=XLSX.read(e.target.result,{type:'string'});d=XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]],{defval:0});}else{const wb=XLSX.read(new Uint8Array(e.target.result),{type:'array'});d=XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]],{defval:0});}rawData=recalcAprov(parseUpload(d));filteredData=[...rawData];init();}catch(e){alert('Erro ao ler arquivo: '+e.message);}};
  if(file.name.endsWith('.csv'))r.readAsText(file,'UTF-8');else r.readAsArrayBuffer(file);
}
function parseUpload(rows){
  return rows.map(r=>{const k=Object.keys(r);const n=x=>+String(x).replace(',','.').replace('%','').trim()||0;return{ano:+r[k[0]]||+r['Ano dos dados']||0,col:n(r['Colocação']),nome:r['Jogador']||r['Nome']||'',pts:n(r['Pontos']),g:n(r['G']),as:n(r['AS']),gas:n(r['G+AS']),pos:r['pos']||r['Posição']||'',zmv:n(r['ZMV']),v4:n(r['V + 4']||r['V+4']),e2:n(r['E + 2']||r['E+2']),d1:n(r['D + 1']||r['D+1']),pj:n(r['PJ']),pg:n(r['PG']),aprov:n(r['%']),cam:n(r['CAM - 1']),caz:n(r['CAZ - 2']),cav:n(r['CAV - 3']||r['CAV - 2']),h715:n(r['7h15 + 1']),men:n(r['MEN - 1']),gpp:n(r['Gols/Partida']),...(Object.prototype.hasOwnProperty.call(r,'$')?{pago:/\$/.test(String(r['$']))?1:0}:{})};}).filter(r=>r.ano>0&&r.nome);
}
function init(){
  try{ if(window.JOGOS){ rawData = JOGOS.mergeRaw(rawData); filteredData = rawData.slice(); } }catch(e){ console.warn('JOGOS merge:', e); }
  // Normalizar campo ano em rawData para sempre ser inteiro
  rawData = rawData.map(r => ({...r, ano: r.ano ? Math.round(+r.ano) : r.ano}));
  filteredData = filteredData.map(r => ({...r, ano: r.ano ? Math.round(+r.ano) : r.ano}));
  const anos=[...new Set(rawData.map(r=>r.ano).concat((window.JOGOS&&JOGOS.anosAba)?JOGOS.anosAba():[]))].sort((a,b)=>a-b);
  const nomes=[...new Set(rawData.map(r=>r.nome))].sort();
  // Monta o dropdown de anos com checkboxes
  buildAnoDropdown(anos);
  try{const _hs=document.getElementById('hdr-sub');if(_hs)_hs.textContent='Dashboard de Scouts — '+anos.join(' · ');}catch(e){}
  document.getElementById('fJog').innerHTML='<option value="">👤 Todos os jogadores</option>'+nomes.map(n=>`<option>${n}</option>`).join('');
  document.getElementById('rp1').innerHTML=nomes.map((n,i)=>`<option${i===0?' selected':''}>${n}</option>`).join('');
  document.getElementById('rp2').innerHTML='<option value="">— Comparar com —</option>'+nomes.map(n=>`<option>${n}</option>`).join('');
  document.getElementById('uploadScreen').style.display='none';
  document.getElementById('dash').style.display='block';
  buildPagoFilter();
  buildAllBtns();
  renderAll();
}
// ── Filtro $ (coluna $ da planilha): ad = adimplentes (pago=1) · in = inadimplentes (pago=0) ──
const _ehAdm=()=>!!(window.JOGOS&&JOGOS.eu&&JOGOS.eu.admin);
function _filtroPago(){if(!_ehAdm())return 'ad';   // fora da administração, só adimplentes de cada ano
  const el=document.getElementById('fPago');return (el&&!el.disabled)?el.value:'';}
function _pagoR(r){var o=(window.JOGOS&&JOGOS.pagoMarcado)?JOGOS.pagoMarcado(r.nome,r.ano):null;return (o===null||o===undefined)?r.pago:o;}
function _okPago(r){const sp=_filtroPago();if(!sp)return true;const p=_pagoR(r);return sp==='ad'?p===1:(sp==='in'?p===0:p===2);}
// Colocação dentro do filtro $: a coluna Colocação da planilha é o ranking global do ano (todos os jogadores).
// Com o filtro ativo, recontamos só entre os jogadores do filtro, preservando a ordem da planilha.
function _colPop(row){
  if(!_filtroPago()) return row.col;
  let n=1;rawData.forEach(r=>{if(+r.ano===+row.ano&&r.col<row.col&&_okPago(r))n++;});
  return n;
}
const PAGO_PADRAO='ad'; // filtro $ ao abrir: 'ad' = Adimplentes · '' = Todos · 'in' = Inadimplentes
function buildPagoFilter(){
  const el=document.getElementById('fPago');if(!el)return;
  const tem=rawData.some(r=>{const p=_pagoR(r);return p===0||p===1||p===2;});
  const _atual=el.dataset.built?el.value:PAGO_PADRAO;
  if(!tem){
    el.innerHTML='<option value="">$ Situação: sem dados</option>';
    el.disabled=true;el.title='Importe a planilha com a coluna $ para habilitar este filtro';return;
  }
  const ad=rawData.filter(r=>_pagoR(r)===1).length,inn=rawData.filter(r=>_pagoR(r)===0).length,cv=rawData.filter(r=>_pagoR(r)===2).length;
  el.innerHTML='<option value="">$ Todos</option>'
    +'<option value="ad">$ Adimplentes ('+ad+')</option>'
    +'<option value="in">Inadimplentes ('+inn+')</option>'
    +'<option value="cv">Convidados ('+cv+')</option>';
  if(!_ehAdm()){el.innerHTML='<option value="ad">$ Adimplentes</option>';el.disabled=true;el.value='ad';filteredData=rawData.filter(r=>_okPago(r));el.title='O ranking mostra somente os adimplentes de cada ano';return;}
  el.disabled=false;el.value=_atual;el.dataset.built='1';
  if(_atual) filteredData=rawData.filter(r=>_okPago(r));
  el.title='Coluna $ da planilha: com $ = adimplente · vazia = inadimplente (contagem em registros jogador/ano)';
}
function applyFilters(){
  const selectedAnos=getSelectedAnos();
  const j=document.getElementById('fJog').value;
  filteredData=rawData.filter(r=>{
    // Comparar como string para garantir compatibilidade (rawData.ano pode ser Number ou String)
    const anoOk = selectedAnos.length===0 || selectedAnos.includes(String(Math.round(+r.ano||0))) || selectedAnos.includes(String(r.ano));
    const jogOk = !j || r.nome===j;
    return anoOk && jogOk && _okPago(r);
  });
  dc();
  // rAF duplo: 1º frame aplica visibilidade, 2º frame renderiza com dimensões corretas
  requestAnimationFrame(()=>{
    requestAnimationFrame(()=>{
      renderAll();
    });
  });
}

// ════════════════════════════════════════════
// AGGREGATE
// ════════════════════════════════════════════
function aggData(data){
  const m={};
  data.forEach(r=>{if(!r.nome)return;if(!m[r.nome])m[r.nome]={nome:r.nome,pos:r.pos||'',pts:0,g:0,as:0,gas:0,zmv:0,v4:0,e2:0,d1:0,pj:0,pg:0,cam:0,caz:0,cav:0,h715:0,men:0,gc:0,penm:0};const x=m[r.nome];if(r.pos&&String(r.pos).trim())x.pos=String(r.pos).trim().toUpperCase();x.pts+=(+r.pts||0);x.g+=(+r.g||0);x.as+=(+r.as||0);x.gas+=(+r.gas||0);x.zmv+=(+r.zmv||0);x.v4+=(+r.v4||0);x.e2+=(+r.e2||0);x.d1+=(+r.d1||0);x.pj+=(+r.pj||0);x.pg+=(+r.pg||0);x.cam+=(+r.cam||0);x.caz+=(+r.caz||0);x.cav+=(+r.cav||0);x.h715+=(+r.h715||0);x.men+=(+r.men||0);x.gc+=(+r.gc||0);x.penm+=(+r.men||0)*(+r.ano<=2025?2:3);});
  return Object.values(m).map(p=>{
    // Aproveitamento = soma dos pontos de resultado (V+E+D) ÷ (PJ × 4) × 100
    // V×4 + E×2 + D×1 = pontos de resultado bruto
    // Máximo possível = PJ × 4 (se ganhou tudo)
    const ptsResult = p.v4 + p.e2 + p.d1;
    p.aprov = p.pj>0 ? +(ptsResult/(p.pj*4)*100).toFixed(1) : 0;
    p.gpp=p.pj>0?+(p.g/p.pj).toFixed(2):0;p.gaspp=p.pj>0?+(p.gas/p.pj).toFixed(2):0;p.pen=p.cam+p.caz*2+p.cav*3+p.penm;return p;}).sort((a,b)=>b.pts-a.pts);
}
function calcIEG(p,all){
  const mx=f=>Math.max(...all.map(f))||1;
  return Math.round((p.pts/mx(x=>x.pts)*.3+p.gas/mx(x=>x.gas)*.2+p.aprov/100*.2+p.zmv/mx(x=>x.zmv)*.1+(1-p.pen/(mx(x=>x.pen)||1))*.1+p.h715/mx(x=>x.h715)*.1)*100);
}

// ════════════════════════════════════════════
// RENDER ALL
// ════════════════════════════════════════════
function renderAll(){
  const a = aggData(filteredData);

  // KPIs sempre independentes: recalcula internamente com anos corretos
  renderKPIs(a);

  // Detectar aba ativa para re-renderizar só ela (eficiência + mobile)
  const activeTab = document.querySelector('.tab-btn.active');
  const tabName = activeTab ? activeTab.getAttribute('onclick').match(/switchTab\('(\w+)'/)?.[1] : 'overview';

  // Usar rAF para garantir que o DOM está pronto antes de desenhar
  requestAnimationFrame(()=>{
    // Renderiza TODOS os gráficos (para manter estado consistente em todas as abas)
    chartRanking(a);chartAprov(a);chartDist(a);
    chartOff(a);chartEff(a);chartGoalYear();
    chartZMV(a);
    chartDisc(a);chartDiscImp(a);chartGC(a);
    chartEvol();chartPtsYear();
    renderHeatmap(a);renderIEG(a);renderFairPlay(a);renderRegularity();
    renderTable(1);renderRadar();renderSelecao();
  });
}

// ════════════════════════════════════════════
// KPIs
// ════════════════════════════════════════════
function renderKPIs(a){
  const sel = getSelectedAnos(); // strings ['2026']
  const anosNum = sel.length > 0
    ? sel.map(Number)
    : [...new Set(rawData.map(r=>+r.ano))].sort();

  // Base para KPIs = rawData filtrado por ano (sem filtro de jogador)
  const baseKPI = rawData.filter(r => anosNum.includes(+r.ano) && _okPago(r));
  // aggData já recalcula aprov com (v4+e2+d1)/(pj*4)*100 — igual aos outros indicadores
  const aKPI = aggData(baseKPI);

  // Filtro de assiduidade: mesmo critério do gráfico de aproveitamento
  // max PJ por ano em rawData = total de partidas do campeonato
  const maxPJAno = {};
  anosNum.forEach(ano => {
    const vals = rawData.filter(r => +r.ano === ano).map(r => r.pj||0);
    maxPJAno[ano] = Math.max(...vals, 0);
  });

  // Verifica se jogador tem ≥ 50% de presença em cada ano selecionado
  const temAssiduidade = p => {
    const anosJog = anosNum.filter(ano => rawData.find(r => r.nome===p.nome && +r.ano===ano));
    if(!anosJog.length) return false;
    return anosJog.every(ano => {
      const r = rawData.find(x => x.nome===p.nome && +x.ano===ano);
      const ref = maxPJAno[ano]||0;
      return r && ref>0 && (r.pj||0)/ref >= 0.5;
    });
  };

  // Todos os KPIs usam o mesmo padrão: sort sobre aKPI
  const s = (arr,f) => [...arr].sort(f)[0];
  const top   = aKPI[0];
  const art   = s(aKPI,(x,y)=>y.g-x.g);
  const ast   = s(aKPI,(x,y)=>y.as-x.as);
  const gasT  = s(aKPI,(x,y)=>y.gas-x.gas);
  const zmvT  = s(aKPI,(x,y)=>y.zmv-x.zmv);
  const presT = s(aKPI,(x,y)=>y.h715-x.h715);
  const fpT   = s(aKPI,(x,y)=>x.pen-y.pen);
  const mvp   = s(aKPI.map(p=>({...p,ieg:calcIEG(p,aKPI)})),(x,y)=>y.ieg-x.ieg);

  // Aproveitamento e Gols/Jogo: mesmo padrão dos outros, mas filtrado por assiduidade
  // aKPI já tem aprov recalculado com fórmula correta pelo aggData
  const comAssid = aKPI.filter(p => p.pj>0 && temAssiduidade(p));
  const base4ap  = comAssid.length ? comAssid : aKPI; // fallback sem filtro
  const apT  = s(base4ap,(x,y)=>y.aprov-x.aprov);
  const gppT = s(base4ap,(x,y)=>y.gpp-x.gpp);

  const ks=[
    {i:'🏆',l:'Líder',          n:top?.nome,  v:top?.pts+' pts',                         c:'#f59e0b'},
    {i:'⚽',l:'Artilheiro',     n:art?.nome,  v:art?.g+' gols',                           c:'#5aa81a'},
    {i:'🎯',l:'Assistências',   n:ast?.nome,  v:ast?.as+' assists',                       c:'#60a5fa'},
    {i:'🔥',l:'Melhor G+AS',    n:gasT?.nome, v:gasT?.gas+' partic.',                     c:'#f97316'},
    {i:'🛡️',l:'Melhor ZMV',    n:zmvT?.nome, v:zmvT?.zmv+' jogos',                       c:'#22d3ee'},
    {i:'📈',l:'Aproveitamento',  n:apT?.nome,  v:apT?.aprov+'%',                          c:'#a855f7'},
    {i:'⭐',l:'Gols/Jogo',      n:gppT?.nome, v:gppT?.gpp+'/j',                           c:'#ec4899'},
    {i:'👏',l:'Presença',       n:presT?.nome,v:presT?.h715+' pts',                       c:'#14b8a6'},
    {i:'🤝',l:'Fair Play',      n:fpT?.nome,  v:fpT?.pen===0?'Zero':'-'+fpT?.pen+' pts',  c:'#84cc16'},
    {i:'🎖️',l:'MVP / IEG',     n:mvp?.nome,  v:'IEG '+mvp?.ieg,                          c:'#f59e0b'},
  ];
  document.getElementById('kpiGrid').innerHTML=ks.map(k=>`<div class="kpi"><div style="display:flex;align-items:flex-start;justify-content:space-between;gap:3px"><span style="font-size:1.3rem">${k.i}</span><span class="badge" style="background:${k.c}22;color:${k.c}">${k.v}</span></div><p class="kpi-lbl" style="margin-top:5px">${k.l}</p><p class="kpi-name" style="color:${k.c}">${(window.JOGOS&&JOGOS.fotoHtml)?JOGOS.fotoHtml(k.n):''}<span class="kpi-nm">${k.n||'—'}</span></p></div>`).join('');
}

// ════════════════════════════════════════════
// CHARTS
// ════════════════════════════════════════════
function chartRanking(a){
  // Chart.js indexAxis:'y' sem reverse: índice 0 = topo, último = baixo
  // Queremos: maior pts no topo → array ordenado desc (maior primeiro = índice 0 = topo)
  const d=sl([...a].sort((x,y)=>y.pts-x.pts),'Ranking');
  const cd=gc();
  mc('cRanking',{type:'bar',data:{labels:d.map(p=>p.nome),datasets:[{label:'Pontos',data:d.map(p=>p.pts),backgroundColor:d.map((_,i)=>P[i%P.length]+'cc'),borderRadius:5,borderSkipped:false}]},options:{indexAxis:'y',responsive:true,maintainAspectRatio:false,plugins:{...cd.plugins,legend:{display:false},datalabels:{color:isDark()?'#eef1ff':'#0b1233',anchor:'end',align:'right',font:{size:11,weight:'bold'},formatter:v=>v}},scales:{x:{...cd.scales.x,beginAtZero:true},y:{...cd.scales.y,reverse:false,ticks:{...cd.scales.y.ticks,font:{size:11}}}}},plugins:[ChartDataLabels]});
}
function chartAprov(a){
  // Anos presentes nos dados filtrados
  const anos=[...new Set(filteredData.map(r=>r.ano))].sort();

  // Total de partidas por ano = max PJ em RAWDATA (não filteredData)
  // para garantir referência correta mesmo com filtro de jogador ativo
  const totalPartidasAno={};
  anos.forEach(ano=>{
    const vals=rawData.filter(r=>+r.ano===ano).map(r=>r.pj||0);
    totalPartidasAno[ano]=Math.max(...vals,0);
  });

  // Assiduidade: jogador precisa ter ≥ 50% do total em CADA ano que participou
  const passou=p=>{
    const anosJog=anos.filter(ano=>filteredData.find(r=>r.nome===p.nome&&+r.ano===ano));
    if(!anosJog.length) return false;
    return anosJog.every(ano=>{
      const row=filteredData.find(r=>r.nome===p.nome&&+r.ano===ano);
      const total=totalPartidasAno[ano]||0;
      return row && total>0 && (row.pj/total)>=0.5;
    });
  };

  // Recalcular aprov de cada jogador direto dos campos v4/e2/d1 agregados
  // (não confiar no campo aprov do rawData que pode estar no formato antigo)
  const aFresh = a.map(p=>{
    const ptsRes=(p.v4||0)+(p.e2||0)+(p.d1||0);
    const aprov = p.pj>0 ? +(ptsRes/(p.pj*4)*100).toFixed(1) : 0;
    return {...p, aprov};
  });

  const d=sl([...aFresh].filter(p=>p.pj>0&&passou(p)).sort((x,y)=>y.aprov-x.aprov),'Aprov');
  const dByNome={};
  d.forEach(p=>{dByNome[p.nome]=p;});
  const cd=gc();
  mc('cAprov',{type:'bar',data:{labels:d.map(p=>p.nome),datasets:[{label:'Aproveit. %',data:d.map(p=>p.aprov),backgroundColor:d.map(p=>p.aprov>=75?'#5aa81acc':p.aprov>=55?'#f59e0bcc':'#e63c41cc'),borderRadius:5,borderSkipped:false}]},options:{indexAxis:'y',responsive:true,maintainAspectRatio:false,plugins:{...cd.plugins,legend:{display:false},datalabels:{color:isDark()?'#eef1ff':'#0b1233',anchor:'end',align:'right',font:{size:11},formatter:v=>v+'%'},tooltip:{callbacks:{title:ctx=>ctx[0].label,label:ctx=>{const nome=ctx[0]?.label||'';const p=dByNome[nome]||d[ctx.dataIndex];if(!p)return'';return`Aproveitamento: ${p.aprov}%`;},afterLabel:ctx=>{const nome=ctx[0]?.label||'';const p=dByNome[nome]||d[ctx.dataIndex];if(!p)return[];const nV=Math.round((p.v4||0)/4),nE=Math.round((p.e2||0)/2),nD=p.d1||0;const ptsRes=(p.v4||0)+(p.e2||0)+(p.d1||0);return[`────────────────────`,`V: ${nV} × 4 = ${p.v4||0} pts`,`E: ${nE} × 2 = ${p.e2||0} pts`,`D: ${nD} × 1 = ${nD} pts`,`Resultado: ${ptsRes} ÷ ${p.pj*4} × 100`,`PJ: ${p.pj} | Ref: ${anos.map(an=>an+':'+totalPartidasAno[an]).join(' | ')}`];}}}},scales:{x:{...cd.scales.x,beginAtZero:true,max:100},y:{...cd.scales.y,reverse:false,ticks:{...cd.scales.y.ticks,font:{size:11}}}}},plugins:[ChartDataLabels]});
}
function chartDist(a){const d=sl([...a].sort((x,y)=>y.pts-x.pts),'Dist');const cd=gc();mc('cDist',{type:'bar',data:{labels:d.map(p=>p.nome),datasets:[{label:'Vitórias',data:d.map(p=>p.v4),backgroundColor:'#5aa81acc'},{label:'Empates',data:d.map(p=>p.e2),backgroundColor:'#60a5facc'},{label:'Derrotas',data:d.map(p=>p.d1),backgroundColor:'#e63c41cc'},{label:'Presença',data:d.map(p=>p.h715),backgroundColor:'#f59e0bcc'},{label:'Gols Bônus',data:d.map(p=>p.g*2),backgroundColor:'#a855f7cc'},{label:'Punições',data:d.map(p=>-p.pen),backgroundColor:'#f9731699'}]},options:{indexAxis:'y',responsive:true,maintainAspectRatio:false,plugins:{...cd.plugins,datalabels:{display:ctx=>ctx.dataset.data[ctx.dataIndex]!==0&&Math.abs(ctx.dataset.data[ctx.dataIndex])>=2,color:'#fff',anchor:'center',align:'center',font:{size:11,weight:'bold'},formatter:v=>v===0?'':v}},scales:{x:{...cd.scales.x,stacked:true},y:{...cd.scales.y,stacked:true,reverse:false,ticks:{...cd.scales.y.ticks,font:{size:11}}}}},plugins:[ChartDataLabels]});}
function chartScatter(a){const d=sl(a,'Scatter');const mxP=Math.max(...a.map(p=>p.pts))||1;const cd=gc();mc('cScatter',{type:'bubble',data:{datasets:[{label:'Jogadores',data:d.map((p,i)=>({x:p.pj,y:p.aprov,r:Math.max(4,p.pts/mxP*26),nome:p.nome,pts:p.pts})),backgroundColor:d.map((_,i)=>P[i%P.length]+'99'),borderColor:d.map((_,i)=>P[i%P.length]),borderWidth:1.5}]},options:{responsive:true,maintainAspectRatio:false,plugins:{...cd.plugins,legend:{display:false},datalabels:{display:false},tooltip:{callbacks:{label:c=>`${c.raw.nome}: ${c.raw.pts} pts (${c.parsed.x} PJ, ${c.parsed.y}%)`}}},scales:{x:{...cd.scales.x,title:{display:true,text:'Partidas Jogadas',color:isDark()?'#8d9be0':'#2b3a8c',font:{size:12}}},y:{...cd.scales.y,title:{display:true,text:'Aproveitamento %',color:isDark()?'#8d9be0':'#2b3a8c',font:{size:12}},min:0,max:100}}},plugins:[ChartDataLabels]});}
function chartOff(a){const d=sl([...a].sort((x,y)=>y.gas-x.gas),'Off');const cd=gc();mc('cOff',{type:'bar',data:{labels:d.map(p=>p.nome),datasets:[{label:'Gols',data:d.map(p=>p.g),backgroundColor:'#5aa81acc',borderRadius:4},{label:'Assistências',data:d.map(p=>p.as),backgroundColor:'#60a5facc',borderRadius:4}]},options:{indexAxis:'y',responsive:true,maintainAspectRatio:false,plugins:{...cd.plugins,datalabels:{display:ctx=>ctx.dataset.data[ctx.dataIndex]!==0&&Math.abs(ctx.dataset.data[ctx.dataIndex])>=2,color:'#fff',anchor:'center',align:'center',font:{size:11,weight:'bold'},formatter:v=>v===0?'':v}},scales:{x:{...cd.scales.x,stacked:true},y:{...cd.scales.y,stacked:true,reverse:false,ticks:{...cd.scales.y.ticks,font:{size:11}}}}},plugins:[ChartDataLabels]});}
function chartEff(a){const d=sl([...a].filter(p=>p.pj>=3).sort((x,y)=>y.gaspp-x.gaspp),'Eff');const cd=gc();mc('cEff',{type:'bar',data:{labels:d.map(p=>p.nome),datasets:[{label:'(G+AS)/Jogo',data:d.map(p=>p.gaspp),backgroundColor:d.map((_,i)=>P[i%P.length]+'cc'),borderRadius:5,borderSkipped:false}]},options:{indexAxis:'y',responsive:true,maintainAspectRatio:false,plugins:{...cd.plugins,legend:{display:false},datalabels:{color:isDark()?'#eef1ff':'#0b1233',anchor:'end',align:'right',font:{size:11},formatter:v=>v.toFixed(2)}},scales:{x:{...cd.scales.x,beginAtZero:true},y:{...cd.scales.y,reverse:false,ticks:{...cd.scales.y.ticks,font:{size:11}}}}},plugins:[ChartDataLabels]});}
function chartGoalYear(){
  const anos=[...new Set(filteredData.map(r=>r.ano))].sort();
  const allA=aggData(filteredData);
  const top=sl([...allA].sort((a,b)=>b.g-a.g).filter(p=>p.g>0),'GoalYear').map(p=>p.nome);
  const cd=gc();mc('cGoalYear',{type:'bar',data:{labels:top,datasets:anos.map((a,i)=>({label:String(a),data:top.map(n=>{const r=filteredData.find(x=>x.nome===n&&x.ano===a);return r?r.g:0;}),backgroundColor:P[i]+'cc',borderRadius:4}))},options:{responsive:true,maintainAspectRatio:false,plugins:{...cd.plugins,datalabels:{display:ctx=>ctx.dataset.data[ctx.dataIndex]>0,color:isDark()?'#eef1ff':'#0b1233',anchor:'end',align:'top',font:{size:11,weight:'bold'},formatter:v=>v>0?v:''}},scales:{x:{...cd.scales.x,ticks:{...cd.scales.x.ticks,maxRotation:35,font:{size:11}}},y:{...cd.scales.y,beginAtZero:true}}},plugins:[ChartDataLabels]});
}
function chartZMV(a){const d=sl([...a].filter(p=>p.zmv>0).sort((x,y)=>y.zmv-x.zmv),'ZMV');const cd=gc();mc('cZMV',{type:'bar',data:{labels:d.map(p=>p.nome),datasets:[{label:'ZMV',data:d.map(p=>p.zmv),backgroundColor:d.map((_,i)=>P[i%P.length]+'cc'),borderRadius:5,borderSkipped:false}]},options:{indexAxis:'y',responsive:true,maintainAspectRatio:false,plugins:{...cd.plugins,legend:{display:false},datalabels:{color:isDark()?'#eef1ff':'#0b1233',anchor:'end',align:'right',font:{size:11},formatter:v=>v}},scales:{x:{...cd.scales.x,beginAtZero:true},y:{...cd.scales.y,reverse:false,ticks:{...cd.scales.y.ticks,font:{size:11}}}}},plugins:[ChartDataLabels]});}
function chartMatrix(a){const d=sl(a,'Matrix');const mxP=Math.max(...a.map(p=>p.pts))||1;const cd=gc();mc('cMatrix',{type:'bubble',data:{datasets:[{label:'Jogadores',data:d.map((p,i)=>({x:p.gas,y:p.zmv,r:Math.max(5,p.pts/mxP*22),nome:p.nome})),backgroundColor:d.map((_,i)=>P[i%P.length]+'99'),borderColor:d.map((_,i)=>P[i%P.length]),borderWidth:1.5}]},options:{responsive:true,maintainAspectRatio:false,plugins:{...cd.plugins,legend:{display:false},datalabels:{display:false},tooltip:{callbacks:{label:c=>`${c.raw.nome}: G+AS=${c.parsed.x}, ZMV=${c.parsed.y}`}}},scales:{x:{...cd.scales.x,title:{display:true,text:'G+AS (Ataque)',color:isDark()?'#8d9be0':'#2b3a8c',font:{size:12}}},y:{...cd.scales.y,title:{display:true,text:'ZMV (Defesa)',color:isDark()?'#8d9be0':'#2b3a8c',font:{size:12}}}}},plugins:[ChartDataLabels]});}
function chartDisc(a){const d=sl([...a].sort((x,y)=>y.pen-x.pen),'Disc');const cd=gc();mc('cDisc',{type:'bar',data:{labels:d.map(p=>p.nome),datasets:[{label:'Amarelo',data:d.map(p=>p.cam),backgroundColor:'#f59e0bcc',borderRadius:3},{label:'Azul',data:d.map(p=>p.caz),backgroundColor:'#60a5facc',borderRadius:3},{label:'Vermelho',data:d.map(p=>p.cav),backgroundColor:'#e63c41cc',borderRadius:3},{label:'MEN',data:d.map(p=>p.men),backgroundColor:'#a855f7cc',borderRadius:3}]},options:{indexAxis:'y',responsive:true,maintainAspectRatio:false,plugins:{...cd.plugins,datalabels:{display:ctx=>ctx.dataset.data[ctx.dataIndex]!==0&&Math.abs(ctx.dataset.data[ctx.dataIndex])>=2,color:'#fff',anchor:'center',align:'center',font:{size:11,weight:'bold'},formatter:v=>v===0?'':v}},scales:{x:{...cd.scales.x,stacked:true},y:{...cd.scales.y,stacked:true,reverse:false,ticks:{...cd.scales.y.ticks,font:{size:11}}}}},plugins:[ChartDataLabels]});}
function chartDiscImp(a){const d=sl([...a].sort((x,y)=>y.pen-x.pen),'DiscImp');const cd=gc();mc('cDiscImp',{type:'bar',data:{labels:d.map(p=>p.nome),datasets:[{label:'Pts Perdidos',data:d.map(p=>p.pen),backgroundColor:d.map(p=>p.pen>8?'#e63c41cc':p.pen>3?'#f59e0bcc':'#5aa81acc'),borderRadius:5,borderSkipped:false}]},options:{indexAxis:'y',responsive:true,maintainAspectRatio:false,plugins:{...cd.plugins,legend:{display:false},datalabels:{color:isDark()?'#eef1ff':'#0b1233',anchor:'end',align:'right',font:{size:11},formatter:v=>'-'+v}},scales:{x:{...cd.scales.x,beginAtZero:true},y:{...cd.scales.y,reverse:false,ticks:{...cd.scales.y.ticks,font:{size:11}}}}},plugins:[ChartDataLabels]});}
function chartEvol(){
  const anos=[...new Set(rawData.map(r=>r.ano))].sort();
  if(anos.length<2){mc('cEvol',{type:'bar',data:{labels:['Apenas 1 ano'],datasets:[]},options:{responsive:true,maintainAspectRatio:false,plugins:{legend:{display:false},title:{display:true,text:'Precisamos de 2+ anos',color:'#8d9be0'}}}});return;}
  const allA=aggData(filteredData);const nomes=sl(allA,'Evol').map(p=>p.nome);
  const cd=gc();
  // Garantir que o container tem altura real antes de renderizar
  const wrap=document.getElementById('cEvolWrap');
  if(wrap){
    const h=wrap.getBoundingClientRect().height;
    if(h<10) wrap.style.height='400px';
  }
  const ch=mc('cEvol',{type:'line',data:{labels:anos.map(String),datasets:nomes.map((n,i)=>({label:n,data:anos.map(a=>{const row=rawData.find(r=>r.nome===n&&r.ano===a);return (row&&_okPago(row))?_colPop(row):null;}),borderColor:P[i%P.length],backgroundColor:P[i%P.length]+'33',tension:.4,fill:false,pointRadius:5,pointHoverRadius:7,pointBorderWidth:2,spanGaps:true}))},options:{responsive:true,maintainAspectRatio:false,plugins:{...cd.plugins,datalabels:{display:false},tooltip:{callbacks:{label:c=>`${c.dataset.label}: ${c.parsed.y}º`}}},scales:{x:{...cd.scales.x},y:{...cd.scales.y,reverse:true,title:{display:true,text:'Colocação',color:isDark()?'#8d9be0':'#2b3a8c',font:{size:12}},ticks:{...cd.scales.y.ticks,stepSize:1}}}},plugins:[ChartDataLabels]});
  // Forçar resize para garantir renderização correta em mobile
  if(ch) requestAnimationFrame(()=>{ try{ch.resize();}catch(e){} });
}
function chartPtsYear(){
  const anos=[...new Set(filteredData.map(r=>r.ano))].sort();
  const allA=aggData(filteredData);const nomes=sl(allA,'PtsYear').map(p=>p.nome);
  const cd=gc();
  // Guard de altura — mesmo padrão do chartEvol para garantir renderização no mobile
  const wrap=document.getElementById('cPtsYearWrap');
  if(wrap){const h=wrap.getBoundingClientRect().height;if(h<10)wrap.style.height='350px';}
  const ch=mc('cPtsYear',{type:'line',data:{labels:anos.map(String),datasets:nomes.map((n,i)=>({label:n,data:anos.map(a=>{const r=filteredData.find(x=>x.nome===n&&x.ano===a);return r?r.pts:null;}),borderColor:P[i%P.length],backgroundColor:P[i%P.length]+'22',tension:.4,fill:false,pointRadius:5,pointHoverRadius:7,pointBorderWidth:2,spanGaps:true}))},options:{responsive:true,maintainAspectRatio:false,plugins:{...cd.plugins,datalabels:{display:false}},scales:{x:{...cd.scales.x},y:{...cd.scales.y,beginAtZero:false}}},plugins:[ChartDataLabels]});
  // Forçar resize após render para garantir linhas visíveis no mobile
  if(ch) requestAnimationFrame(()=>{ try{ch.resize();}catch(e){} });
}
function renderRadar(){
  try{ if(window.renderAnalise) renderAnalise(); }catch(e){ console.error('analise', e); }
  const p1n=document.getElementById('rp1')?.value,p2n=document.getElementById('rp2')?.value;
  const a=aggData(filteredData);if(!p1n||!a.length)return;
  const mx=f=>Math.max(...a.map(f))||1;
  const mxG=mx(p=>p.g),mxAs=mx(p=>p.as),mxZmv=mx(p=>p.zmv),mxPts=mx(p=>p.pts),mxGpp=mx(p=>p.gpp),mxH=mx(p=>p.h715),mxPen=mx(p=>p.pen)||1;
  const toR=p=>[Math.round(p.g/mxG*100),Math.round(p.as/mxAs*100),Math.round(p.aprov),Math.round(p.zmv/mxZmv*100),Math.round(p.pts/mxPts*100),Math.round(p.gpp/mxGpp*100),Math.round((1-p.pen/mxPen)*100),Math.round(p.h715/mxH*100)];
  const p1=a.find(p=>p.nome===p1n),p2=p2n?a.find(p=>p.nome===p2n):null;
  const ds=[];if(p1)ds.push({label:p1.nome,data:toR(p1),borderColor:'#5aa81a',backgroundColor:'#5aa81a33',borderWidth:2,pointRadius:4});if(p2)ds.push({label:p2.nome,data:toR(p2),borderColor:'#60a5fa',backgroundColor:'#60a5fa33',borderWidth:2,pointRadius:4});
  const cd=gc();mc('cRadar',{type:'radar',data:{labels:['Gols','Assistências','Aproveit.','ZMV','Pontuação','Gols/Jogo','Disciplina','Presença'],datasets:ds},options:{responsive:true,maintainAspectRatio:false,plugins:{...cd.plugins,datalabels:{display:false}},scales:{r:{ticks:{color:isDark()?'#8d9be0':'#2b3a8c',font:{size:11},backdropColor:'transparent',stepSize:25},grid:{color:isDark()?'rgba(255,255,255,.08)':'rgba(0,0,0,.07)'},pointLabels:{color:isDark()?'#eef1ff':'#0b1233',font:{size:12}},min:0,max:100}}},plugins:[ChartDataLabels]});
}

// ════════════════════════════════════════════
// HEATMAP / LISTS
// ════════════════════════════════════════════
function renderHeatmap(a){
  if(!document.getElementById('heatmap'))return;
  const d=sl(a,'Heat');const metrics=['g','as','gas','zmv','aprov','gpp'];const labels=['G','AS','G+AS','ZMV','Aprov%','G/Jogo'];
  const mx=metrics.map(m=>Math.max(...a.map(p=>+p[m]||0))||1);
  const clr=(v,max)=>{const n=v/max;return n>=.75?{bg:'#2b3a8c',c:'#c9d1f3'}:n>=.5?{bg:'#5aa81a',c:'#fff'}:n>=.25?{bg:'#9be34a',c:'#0b1233'}:{bg:'#fde68a',c:'#78350f'};};
  let h=`<table style="min-width:500px"><thead><tr><th style="position:sticky;top:0;background:var(--surf2);text-align:left;padding:7px 12px">Jogador</th>${labels.map(l=>`<th style="position:sticky;top:0;background:var(--surf2);text-align:center;padding:7px 6px">${l}</th>`).join('')}</tr></thead><tbody>`;
  d.forEach(p=>{h+=`<tr><td style="padding:5px 12px;font-weight:700;font-size:.78rem;white-space:nowrap">${p.nome}</td>`;metrics.forEach((m,i)=>{const v=+(p[m]||0).toFixed(2);const{bg,c}=clr(v,mx[i]);h+=`<td style="text-align:center;padding:2px 4px"><div class="hcell" style="background:${bg};color:${c};margin:auto">${v}</div></td>`;});h+=`</tr>`;});
  document.getElementById('heatmap').innerHTML=h+`</tbody></table>`;
}
function renderIEG(a){
  const d=sl(a.map(p=>({...p,ieg:calcIEG(p,a)})).sort((x,y)=>y.ieg-x.ieg),'IEG');
  document.getElementById('iegList').innerHTML=d.map((p,i)=>`<div class="row-item"><div class="rb ${i===0?'r1':i===1?'r2':i===2?'r3':'rn'}">${i+1}</div><span style="font-size:.8rem;font-weight:700;flex:1">${p.nome}</span><span style="font-size:.73rem;font-weight:800;color:var(--grass)">${p.ieg}/100</span><div class="pbar"><div class="pfill" style="width:${p.ieg}%"></div></div></div>`).join('');
}
function chartGC(a){
  const wrap=document.getElementById('gcWrap'),nota=document.getElementById('gcNota');if(!wrap)return;
  const all=[...a].filter(p=>p.gc>0).sort((x,y)=>y.gc-x.gc||x.nome.localeCompare(y.nome,'pt-BR'));
  if(!all.length){wrap.style.display='none';if(nota)nota.style.display='block';if(charts.cGC){charts.cGC.destroy();delete charts.cGC;}return;}
  wrap.style.display='block';if(nota)nota.style.display='none';
  const d=sl(all,'GC'),cd=gc();wrap.style.height=Math.max(150,d.length*30+60)+'px';
  mc('cGC',{type:'bar',data:{labels:d.map(p=>p.nome),datasets:[{label:'Gols contra',data:d.map(p=>p.gc),backgroundColor:'#ec4899cc',borderRadius:3}]},options:{indexAxis:'y',responsive:true,maintainAspectRatio:false,plugins:{...cd.plugins,legend:{display:false},datalabels:{color:'#fff',anchor:'center',align:'center',font:{size:10,weight:'bold'},formatter:v=>v}},scales:{x:{...cd.scales.x,ticks:{...(cd.scales.x.ticks||{}),precision:0,stepSize:1}},y:{...cd.scales.y,ticks:{...(cd.scales.y.ticks||{}),font:{size:9}}}}},plugins:[ChartDataLabels]});
}
function renderFairPlay(a){
  const d=sl([...a].sort((x,y)=>x.pen-y.pen),'FP');const mx=Math.max(...a.map(p=>p.pen))||1;
  document.getElementById('fpList').innerHTML=d.map((p,i)=>`<div class="row-item"><div class="rb ${i===0?'r1':i===1?'r2':i===2?'r3':'rn'}">${i+1}</div><span style="font-size:.8rem;font-weight:700;flex:1">${p.nome}</span><span class="badge" style="background:${p.pen===0?'#5aa81a22':p.pen<4?'#f59e0b22':'#e63c4122'};color:${p.pen===0?'#5aa81a':p.pen<4?'#f59e0b':'#e63c41'}">${p.pen===0?'✅ Sem punições':'-'+p.pen+' pts'}</span><div class="pbar"><div style="height:100%;border-radius:3px;background:${p.pen===0?'#5aa81a':p.pen<4?'#f59e0b':'#e63c41'};width:${(p.pen/mx)*100}%"></div></div></div>`).join('');
}
function renderRegularity(){
  const nomes=[...new Set(filteredData.map(r=>r.nome))];
  const all=nomes.map(n=>{const rows=filteredData.filter(r=>r.nome===n);if(rows.length<2)return{n,std:0,avg:rows[0]?.pts||0,anos:1};const vals=rows.map(r=>r.pts),avg=vals.reduce((s,v)=>s+v,0)/vals.length;return{n,std:Math.round(Math.sqrt(vals.reduce((s,v)=>s+(v-avg)**2,0)/vals.length)*10)/10,avg:Math.round(avg),anos:rows.length};});
  // Ordenar: menor σ primeiro (mais consistente = melhor = topo)
  const reg=[...all].sort((a,b)=>a.std-b.std||(b.avg-a.avg));
  const d=sl(reg,'Reg');const mx=Math.max(...reg.map(p=>p.std),1);
  // Renderizar: índice 0 = melhor (menor σ) = posição 1 = topo da lista
  document.getElementById('regList').innerHTML=d.map((p,i)=>{
    const clr=p.std<20?'#5aa81a':p.std<50?'#f59e0b':'#e63c41';
    const bgClr=p.std<20?'#5aa81a22':p.std<50?'#f59e0b22':'#e63c4122';
    // Barra invertida: menor σ = barra maior (quanto mais consistente, mais cheio)
    const barW=mx>0?Math.round((1-(p.std/mx))*100):100;
    return `<div class="row-item"><div class="rb ${i===0?'r1':i===1?'r2':i===2?'r3':'rn'}">${i+1}</div><span style="font-size:.79rem;font-weight:700;flex:1">${p.n}</span><span style="font-size:.7rem;color:var(--muted)">Média ${p.avg}pts</span><span class="badge" style="background:${bgClr};color:${clr}">σ ${p.std}</span><div class="pbar"><div style="height:100%;border-radius:3px;background:${clr};width:${barW}%"></div></div></div>`;
  }).join('');
}

// ════════════════════════════════════════════
// TABLE
// ════════════════════════════════════════════
function filterTable(){searchQ=document.getElementById('search').value.toLowerCase();renderTable(1);}
function renderTable(pg){
  curPage=pg;
  const rpp=+document.getElementById('rpp').value;
  const a=aggData(filteredData);
  const base=TS.Table===0?a:a.slice(0,TS.Table);
  const src=searchQ?base.filter(r=>Object.values(r).some(v=>String(v).toLowerCase().includes(searchQ))):base;
  const tot=src.length,st=(pg-1)*rpp,en=Math.min(st+rpp,tot),rows=src.slice(st,en);

  const cols=['col','nome','pos','pts','g','as','gas','zmv','v4','e2','d1','pj','pg','aprov','cam','caz','cav','h715','men','gpp','pen'];
  const hdrs=['Col.','Jogador','Pos.','Pts','G','AS','G+AS','ZMV','V×4','E×2','D×1','PJ','PG','Aprov%','CAM','CAZ','CAV','7h15','MEN','G/Jogo','Punições'];

  const posBg ={ATA:'rgba(230,60,65,.15)',MEI:'rgba(245,158,11,.15)',ZAG:'rgba(14,165,233,.15)',ALA:'rgba(14,165,233,.15)',GOL:'rgba(124,58,237,.15)'};
  const posClr={ATA:'#e63c41',MEI:'#f59e0b',ZAG:'#0ea5e9',ALA:'#0ea5e9',GOL:'#a78bfa'};

  document.getElementById('tHead').innerHTML=
    '<tr>'+hdrs.map(function(h){return '<th>'+h+'</th>';}).join('')+'</tr>';

  document.getElementById('tBody').innerHTML=rows.map(function(r,ri){
    var ri2=st+ri;
    return '<tr>'+cols.map(function(col){
      var v=r[col];
      if(col==='col'){
        var med=ri2===0?'🥇':ri2===1?'🥈':ri2===2?'🥉':'';
        return '<td style="text-align:center"><b>'+(med||'')+(v||'-')+'</b></td>';
      }
      if(col==='nome'){
        var dot=ri2===0?'r1':ri2===1?'r2':ri2===2?'r3':'rn';
        return '<td><div style="display:flex;align-items:center;gap:.35rem"><div class="rb '+dot+'">'+(ri2+1)+'</div><span style="font-weight:700">'+(v||'')+'</span></div></td>';
      }
      if(col==='pos'){
        var p=String(v||'').trim();
        return '<td style="text-align:center">'+(p?'<span class="badge" style="background:'+(posBg[p]||'rgba(91,108,255,.12)')+';color:'+(posClr[p]||'var(--grass)')+'">'+p+'</span>':'')+'</td>';
      }
      if(col==='aprov'){
        var bg=v>=65?'#5aa81a22':v>=55?'#f59e0b22':'#e63c4122';
        var cl=v>=65?'#5aa81a':v>=55?'#f59e0b':'#e63c41';
        return '<td style="text-align:center"><span class="badge" style="background:'+bg+';color:'+cl+'">'+v+'%</span></td>';
      }
      if(col==='pen'){
        var bg2=v===0?'#5aa81a22':v<4?'#f59e0b22':'#e63c4122';
        var cl2=v===0?'#5aa81a':v<4?'#f59e0b':'#e63c41';
        return '<td style="text-align:center"><span class="badge" style="background:'+bg2+';color:'+cl2+'">'+(v>0?'-'+v:'✅')+'</span></td>';
      }
      if(col==='g'||col==='as'||col==='gas'){
        return '<td style="text-align:center;'+(v>0?'font-weight:700;color:var(--grass)':'')+'">'+((v!=null)?v:'')+'</td>';
      }
      if(col==='zmv'){
        return '<td style="text-align:center;'+(v>0?'font-weight:700;color:#0ea5e9':'')+'">'+((v!=null)?v:'')+'</td>';
      }
      if(col==='cam'||col==='caz'||col==='cav'||col==='men'){
        return '<td style="text-align:center;'+(v>0?'color:#e63c41;font-weight:700':'')+'">'+((v!=null)?v:'')+'</td>';
      }
      return '<td style="text-align:center">'+((v!=null)?v:'')+'</td>';
    }).join('')+'</tr>';
  }).join('');

  document.getElementById('tInfo').textContent=(st+1)+'–'+en+' de '+tot+' jogadores';
  var pgs=Math.ceil(tot/rpp);
  document.getElementById('tPag').innerHTML=Array.from({length:Math.min(pgs,8)},function(_,i){return i+1;})
    .map(function(p){return '<button class="btn '+(p===pg?'bp':'bg2')+'" style="padding:4px 8px;font-size:.71rem" onclick="renderTable('+p+')">'+p+'</button>';})
    .join('');
}
function switchTab(tab,btn){
  document.querySelectorAll('.panel').forEach(p=>p.classList.remove('active'));
  document.querySelectorAll('.tab-btn').forEach(b=>b.classList.remove('active'));
  const el=document.getElementById('p'+tab);
  if(el) el.classList.add('active');
  btn.classList.add('active');
  // Duplo rAF + microtask: garante que o browser fez reflow completo
  // antes de renderizar — crítico para gráficos de linha no mobile
  // onde height:0→auto causa timing issues
  requestAnimationFrame(()=>{
    requestAnimationFrame(()=>{
      renderTab(tab);
      // Para gráficos de linha: forçar resize após pequeno delay
      // para garantir que o canvas tem dimensões reais
      if(tab==='evolution'){
        setTimeout(()=>{
          if(charts['cEvol']) charts['cEvol'].resize();
          if(charts['cPtsYear']) charts['cPtsYear'].resize();
        }, 80);
      }
    });
  });
}

// Renderiza os gráficos/componentes da aba ativa
function renderTab(tab){
  const a = aggData(filteredData);
  if(tab==='overview'){
    renderKPIs(a);
    chartRanking(a);chartAprov(a);chartDist(a);
    renderHeatmap(a);renderIEG(a);
  }
  if(tab==='attack'){chartOff(a);chartEff(a);chartGoalYear();}
  if(tab==='defense'){chartZMV(a);renderRegularity();}
  if(tab==='discipline'){chartDisc(a);chartDiscImp(a);chartGC(a);renderFairPlay(a);}
  if(tab==='evolution'){chartEvol();chartPtsYear();}
  if(tab==='profile'){renderRadar();}
  if(tab==='table'){renderTable(1);}
  if(tab==='selecao'){renderSelecao();}
  if(tab==='jogos'&&window.JOGOS){JOGOS.abrirAba();}
}

// ════════════════════════════════════════════
// EXPORT
// ════════════════════════════════════════════

// ════════════════════════════════════════════
// VALIDATION & IMPORT
// ════════════════════════════════════════════
let _pendingImport = null; // dados prontos aguardando confirmação

const VAL_COLS_REQUIRED = ['ano','nome','pts','g','as','gas','pj','pg','aprov','gpp'];
const VAL_COLS_POS = ['pos','pago']; // campo de posição — texto, tratado separado
const VAL_COLS_OPTIONAL = ['col','zmv','v4','e2','d1','cam','caz','cav','h715','men'];
const VAL_COLS_ALL = [...VAL_COLS_REQUIRED, ...VAL_COLS_OPTIONAL, ...VAL_COLS_POS];

const VAL_RULES = {
  ano:   {type:'int',   min:2000, max:2100, label:'Ano'},
  col:   {type:'int',   min:1,    max:200,  label:'Colocação'},
  pts:   {type:'num',   min:0,    max:9999, label:'Pontos'},
  g:     {type:'int',   min:0,    max:999,  label:'Gols'},
  as:    {type:'int',   min:0,    max:999,  label:'Assistências'},
  gas:   {type:'int',   min:0,    max:1999, label:'G+AS'},
  zmv:   {type:'int',   min:0,    max:999,  label:'ZMV'},
  v4:    {type:'int',   min:0,    max:9999, label:'V+4'},
  e2:    {type:'int',   min:0,    max:9999, label:'E+2'},
  d1:    {type:'int',   min:0,    max:9999, label:'D+1'},
  pj:    {type:'int',   min:0,    max:999,  label:'PJ'},
  pg:    {type:'int',   min:0,    max:999,  label:'PG'},
  aprov: {type:'num',   min:0,    max:100,  label:'Aproveitamento %'},
  cam:   {type:'int',   min:0,    max:99,   label:'CAM'},
  caz:   {type:'int',   min:0,    max:99,   label:'CAZ'},
  cav:   {type:'int',   min:0,    max:99,   label:'CAV'},
  h715:  {type:'int',   min:0,    max:999,  label:'7h15'},
  men:   {type:'int',   min:0,    max:99,   label:'MEN'},
  gpp:   {type:'num',   min:0,    max:99,   label:'Gols/PJ'},
};

function importCSV(input){
  const file = input.files[0];
  if(!file) return;
  if(typeof XLSX==='undefined'){alert('⚠️ Biblioteca XLSX não carregou.\n\nVerifique sua conexão com a internet e recarregue a página.');input.value='';return;}
  const ext = file.name.split('.').pop().toLowerCase();
  // Mapa de aliases: todos em minúsculas (o header já é .toLowerCase() antes de mapear)
  const COL_MAP = {
    // Situação de pagamento: célula com o símbolo $ = adimplente; vazia = inadimplente
    '$':'pago', 'r$':'pago', 'pago':'pago', 'adimplente':'pago',
    // Ano
    'ano':'ano', 'ano dos dados':'ano', 'year':'ano',
    // Colocação (ranking numérico)
    'col':'col', 'colocação':'col', 'colocacao':'col', '#':'col',
    // Posição do jogador (ATA/MEI/ZAG/ALA/GOL)
    'posição':'pos', 'posicao':'pos', 'pos':'pos', 'position':'pos',
    // Nome / Jogador
    'nome':'nome', 'jogador':'nome', 'player':'nome', 'atleta':'nome', 'name':'nome',
    // Pontos
    'pts':'pts', 'pontos':'pts', 'points':'pts',
    // Gols
    'g':'g', 'gols':'g', 'goals':'g',
    // Assistências
    'as':'as', 'assist':'as', 'assistências':'as', 'assistencias':'as', 'assists':'as',
    // G+AS
    'gas':'gas', 'g+as':'gas', 'participações':'gas', 'participacoes':'gas',
    // ZMV
    'zmv':'zmv',
    // V+4, E+2, D+1
    'v4':'v4', 'v+4':'v4', 'v + 4':'v4', 'vitórias':'v4', 'vitorias':'v4',
    'e2':'e2', 'e+2':'e2', 'e + 2':'e2', 'empates':'e2',
    'd1':'d1', 'd+1':'d1', 'd + 1':'d1', 'derrotas':'d1',
    // PJ / PG
    'pj':'pj', 'pg':'pg',
    // Aproveitamento
    'aprov':'aprov', '%':'aprov', 'aproveitamento':'aprov', 'aprov.':'aprov',
    // Cartões
    'cam':'cam', 'cam-1':'cam', 'cam - 1':'cam',
    'caz':'caz', 'caz-2':'caz', 'caz - 2':'caz',
    'cav':'cav', 'cav-2':'cav', 'cav - 2':'cav', 'cav-3':'cav', 'cav - 3':'cav',
    // 7h15 / Presença
    'h715':'h715', '7h15':'h715', '7h15+1':'h715', '7h15 + 1':'h715', '7h15+1':'h715',
    // Menção
    'men':'men', 'men-1':'men', 'men - 1':'men',
    // Gols por partida
    'gpp':'gpp', 'gols/partida':'gpp', 'gols/jogo':'gpp', 'g/j':'gpp', 'g/p':'gpp',
    // Aliases sem acento (fallback encoding)
    'colocacao':'col','assistencias':'as',
    'participacoes':'gas','vitorias':'v4','gols/jogo':'gpp',
  };


  // ── Autocorreção de valores ──
  // Chamada célula a célula antes de qualquer validação
  function autoFix(val, key){
    if(val === null || val === undefined) return '';
    let v = String(val).trim();

    if(key === 'pago') return v; // coluna $: preservar o texto, sem conversões
    // Traço sozinho ("-", "–", "—") → zero (campos numéricos)
    if(/^[-–—]+$/.test(v)) return '0';

    // Para o campo 'aprov' e 'gpp': valor pode vir como "60,63%" ou "60.63%" ou "60%"
    // Remover o símbolo % e converter vírgula → ponto
    if(key === 'aprov' || key === 'gpp'){
      v = v.replace(/%/g, '').replace(',', '.').trim();
      return v;
    }

    // Para todos os campos numéricos: trocar vírgula por ponto decimal
    // (mas só se não for o campo nome/jogador)
    if(key !== 'nome'){
      v = v.replace(',', '.');
    }

    return v;
  }

  function processRows(rawRows){
    if(!rawRows || rawRows.length < 2){
      showVal({fatal:'Arquivo vazio ou com apenas cabeçalho.'}, [], null);
      return;
    }
    // Normalizar header: remover BOM, aspas, espaços extras, converter para minúsculas
    // Também normalizar acentos via NFD para evitar problemas de encoding
    const headers = rawRows[0].map(h => {
      let s = String(h||'').trim().replace(/\uFEFF/g,'').replace(/"/g,'').toLowerCase();
      // Normalizar caracteres acentuados: ã→ã, ç→ç etc. (NFD + recompose)
      try{ s = s.normalize('NFC'); }catch(e){}
      return s;
    });
    const rows = [];
    let fixCount = 0; // contador de autocorreções aplicadas
    const fixLog = []; // log das correções para exibir no modal
    for(let i=1; i<rawRows.length; i++){
      const vals = rawRows[i];
      if(!vals || vals.every(v => v==='' || v===null || v===undefined)) continue;
      const row = {_line: i+1};
      headers.forEach((h,idx) => {
        const key = COL_MAP[h] || h;
        const raw = (vals[idx] !== undefined && vals[idx] !== null) ? String(vals[idx]).trim().replace(/"/g,'') : '';
        const fixed = autoFix(raw, key);
        // Registrar autocorreção se o valor mudou
        if(fixed !== raw && raw !== '' && key !== '_line'){
          fixCount++;
          // Agrupar por tipo de correção
          const tipo = /^[-–—]+$/.test(raw) ? 'traço→0' : (raw.includes('%') ? '%→número' : 'vírgula→ponto');
          fixLog.push({line:i+1, col:key, de:raw, para:fixed, tipo});
        }
        let parsedVal;
        if(fixed === '') {
          parsedVal = fixed;
        } else {
          const numStr = String(fixed).replace(',','.');
          const n = Number(numStr);
          // Campo 'ano': forçar sempre inteiro para evitar "2,026" → 2.026
          parsedVal = isNaN(n) ? fixed : (key === 'ano' ? Math.round(n) : n);
        }
        row[key] = parsedVal;
      });
      rows.push(row);
    }
    const {errors, warnings, parsed} = validateRows(headers.map(h=>COL_MAP[h]||h), rows);
    showVal({errors, warnings, fixCount, fixLog}, parsed, file.name);
  }

  if(ext === 'csv'){
    const reader = new FileReader();
    reader.onload = function(e){
      // Parser CSV robusto: trata BOM, aspas, \r\n, separadores dentro de campos
      function parseCSVText(text){
        // Remover BOM UTF-8 se presente
        const t = text.replace(/^\uFEFF/, '').replace(/\r\n/g,'\n').replace(/\r/g,'\n');
        const lines = t.split('\n');
        if(!lines.length) return [];
        // Detectar separador: ; ou ,
        const sep = lines[0].includes(';') ? ';' : ',';
        const result = [];
        for(let li=0; li<lines.length; li++){
          const line = lines[li];
          if(line.trim()==='') continue;
          const row = [];
          let cur='', inQ=false;
          for(let i=0;i<line.length;i++){
            const ch=line[i];
            if(ch==='"'){
              if(inQ && line[i+1]==='"'){cur+='"';i++;} // aspas duplas escapadas
              else inQ=!inQ;
            } else if(ch===sep && !inQ){
              row.push(cur); cur=''; // novo campo
            } else {
              cur+=ch;
            }
          }
          row.push(cur); // último campo
          result.push(row);
        }
        return result;
      }
      processRows(parseCSVText(e.target.result));
    };
    reader.readAsText(file, 'UTF-8');
  } else {
    const reader = new FileReader();
    reader.onload = function(e){
      const wb = XLSX.read(e.target.result, {type:'array'});
      const ws = wb.Sheets[wb.SheetNames[0]];
      processRows(XLSX.utils.sheet_to_json(ws, {header:1, defval:''}));
    };
    reader.readAsArrayBuffer(file);
  }
  input.value = '';
}

function validateRows(headers, rows){
  const errors   = [];
  const warnings = [];
  const parsed   = [];

  // ── Colunas obrigatórias ausentes no cabeçalho ──
  // headers já chegam mapeados (jogador -> nome, etc.), então checar direto
  const missingReq = VAL_COLS_REQUIRED.filter(c => !headers.includes(c));
  if(missingReq.length){
    const hints = [];
    if(missingReq.includes('nome')) hints.push('"nome" aceita também: jogador, player');
    const hintStr = hints.length ? ' · Dica: ' + hints.join(' | ') : '';
    errors.push({type:'header', msg:'Colunas obrigatórias ausentes: ' + missingReq.join(', ') + hintStr});
  }
  // ── Colunas opcionais ausentes ──
  const missingOpt = VAL_COLS_OPTIONAL.filter(c => !headers.includes(c));
  if(missingOpt.length){
    warnings.push({type:'header', msg:'Colunas opcionais não encontradas (serão tratadas como 0): ' + missingOpt.join(', ')});
  }
  // ── Colunas desconhecidas (após mapeamento de aliases) ──
  const unknown = headers.filter(h => h && !VAL_COLS_ALL.includes(h) && h !== '_line');
  if(unknown.length){
    warnings.push({type:'header', msg:'Colunas não reconhecidas (serão ignoradas): ' + unknown.join(', ')});
  }

  // ── Controle de duplicatas (ano + nome) ──
  const seen = {};
  // ── Controle de colocação duplicada por ano ──
  const colByYear = {};

  rows.forEach(row => {
    const ln = row._line;

    // Nome obrigatório
    if(!row.nome || String(row.nome).trim() === ''){
      errors.push({type:'cell', line:ln, col:'nome', msg:'Nome do jogador vazio'});
      return; // linha inválida, pula
    }
    const nome = String(row.nome).trim();

    // Ano obrigatório e válido
    if(row.ano === '' || row.ano === undefined || row.ano === null){
      errors.push({type:'cell', line:ln, col:'ano', msg:`"${nome}" — ano vazio`});
      return;
    }
    if(isNaN(row.ano) || row.ano < 2000 || row.ano > 2100 || !Number.isInteger(Number(row.ano))){
      errors.push({type:'cell', line:ln, col:'ano', msg:`"${nome}" — ano inválido: ${row.ano}`});
      return;
    }
    const ano = Number(row.ano);

    // Duplicata ano+nome
    const dupKey = ano + '|' + nome.toLowerCase();
    if(seen[dupKey]){
      errors.push({type:'cell', line:ln, col:'nome', msg:`Duplicata: "${nome}" já aparece no ano ${ano} (linha ${seen[dupKey]})`});
    } else {
      seen[dupKey] = ln;
    }

    // Colocação duplicada por ano
    if(row.col !== undefined && row.col !== '' && row.col !== null){
      const ck = ano + '|' + row.col;
      if(colByYear[ck]){
        warnings.push({type:'cell', line:ln, col:'col', msg:`Colocação ${row.col} em ${ano} já usada na linha ${colByYear[ck]} — verifique`});
      } else {
        colByYear[ck] = ln;
      }
    }

    // Validações numéricas campo a campo
    VAL_COLS_ALL.filter(c=>c!=='ano'&&c!=='nome').forEach(col => {
      const rule = VAL_RULES[col];
      if(!rule) return;
      const v = row[col];
      if(v === '' || v === undefined || v === null){
        if(VAL_COLS_REQUIRED.includes(col)){
          warnings.push({type:'cell', line:ln, col, msg:`"${nome}" — campo "${rule.label}" vazio (será tratado como 0)`});
        }
        return;
      }
      const n = Number(v);
      if(isNaN(n)){
        errors.push({type:'cell', line:ln, col, msg:`"${nome}" — "${rule.label}" não é número: "${v}"`});
        return;
      }
      if(rule.type === 'int' && !Number.isFinite(n)){
        errors.push({type:'cell', line:ln, col, msg:`"${nome}" — "${rule.label}" deve ser inteiro`});
        return;
      }
      if(n < rule.min || n > rule.max){
        const level = (n < 0) ? 'error' : 'warn';
        const list  = level === 'error' ? errors : warnings;
        list.push({type:'cell', line:ln, col, msg:`"${nome}" — "${rule.label}" fora do intervalo esperado [${rule.min}–${rule.max}]: ${n}`});
      }
    });

    // Consistência G+AS = G + AS
    if(row.gas !== '' && row.gas !== undefined && row.g !== '' && row.g !== undefined && row.as !== '' && row.as !== undefined){
      const calc = Number(row.g) + Number(row.as);
      if(Number(row.gas) !== calc){
        warnings.push({type:'cell', line:ln, col:'gas', msg:`"${nome}" — G+AS (${row.gas}) ≠ G(${row.g}) + AS(${row.as}) = ${calc}`});
      }
    }

    // PG não pode ser maior que PJ
    if(row.pg !== '' && row.pj !== '' && row.pg !== undefined && row.pj !== undefined){
      if(Number(row.pg) > Number(row.pj)){
        errors.push({type:'cell', line:ln, col:'pg', msg:`"${nome}" — PG(${row.pg}) maior que PJ(${row.pj})`});
      }
    }

    // Aproveitamento inconsistente (tolerância 1%)
    if(row.pj > 0 && row.pg !== undefined && row.aprov !== undefined){
      const calc = (Number(row.pg)/Number(row.pj))*100;
      if(Math.abs(calc - Number(row.aprov)) > 1.5){
        warnings.push({type:'cell', line:ln, col:'aprov', msg:`"${nome}" — Aproveitamento declarado (${row.aprov}%) difere do calculado (${calc.toFixed(1)}%)`});
      }
    }

    // Gols/PJ inconsistente (tolerância)
    if(row.pj > 0 && row.g !== undefined && row.gpp !== undefined){
      const calc = Number(row.g)/Number(row.pj);
      if(Math.abs(calc - Number(row.gpp)) > 0.02){
        warnings.push({type:'cell', line:ln, col:'gpp', msg:`"${nome}" — Gols/PJ declarado (${row.gpp}) difere do calculado (${calc.toFixed(2)})`});
      }
    }

    // Nome suspeito (muito curto, apenas número, caracteres estranhos)
    if(nome.length < 2){
      warnings.push({type:'cell', line:ln, col:'nome', msg:`Nome muito curto: "${nome}"`});
    }
    if(/^\d+$/.test(nome)){
      warnings.push({type:'cell', line:ln, col:'nome', msg:`Nome parece ser um número: "${nome}" — verifique`});
    }

    // Linha válida: adicionar ao parsed com tipos corretos
    const clean = {};
    clean.nome = nome;
    clean.ano  = ano;
    // pos: campo texto — sempre preservar como string, nunca converter para número
    clean.pos  = String(row['pos'] || row['posição'] || row['posicao'] || '').trim().toUpperCase() || '';
    // Situação de pagamento (coluna $): contém o símbolo $ = adimplente (1); vazia ou sem $ = inadimplente (0).
    // Sem a coluna na planilha, o campo não é criado e o filtro $ fica desabilitado.
    if(headers.includes('pago')) clean.pago = /\$/.test(String(row.pago === undefined || row.pago === null ? '' : row.pago)) ? 1 : 0;
    // Campos numéricos
    const NUM_COLS = [...VAL_COLS_REQUIRED.filter(c=>c!=='nome'&&c!=='ano'), ...VAL_COLS_OPTIONAL];
    NUM_COLS.forEach(col => {
      const v = row[col];
      if(v === '' || v === undefined || v === null){ clean[col] = 0; return; }
      if(col === 'aprov'){
        const n = parseFloat(String(v).replace(/%/g,'').replace(',','.'));
        clean[col] = isNaN(n) ? 0 : n;
        return;
      }
      const n = parseFloat(String(v).replace(',','.'));
      clean[col] = isNaN(n) ? 0 : n;
    });
    parsed.push(clean);
  });

  return {errors, warnings, parsed};
}

function showVal(result, parsed, filename){
  const modal  = document.getElementById('valModal');
  const body   = document.getElementById('valBody');
  const title  = document.getElementById('valTitle');
  const sub    = document.getElementById('valSub');
  const icon   = document.getElementById('valIcon');
  const btnImp = document.getElementById('valImportBtn');
  const btnOk  = document.getElementById('valOkBtn');

  // Fatal (sem dados)
  if(result.fatal){
    icon.textContent = '🚫';
    title.textContent = 'Arquivo inválido';
    sub.textContent   = filename || '';
    body.innerHTML    = `<div class="val-section"><div class="val-sec-head val-sec-err">❌ Erro fatal</div><div class="val-row">${result.fatal}</div></div>`;
    btnImp.style.display = 'none';
    btnOk.style.display  = 'none';
    _pendingImport = null;
    modal.classList.add('open');
    return;
  }

  const {errors, warnings} = result;
  const hasErr  = errors && errors.length > 0;
  const hasWarn = warnings && warnings.length > 0;
  const total   = parsed ? parsed.length : 0;

  // Armazenar para confirmação
  _pendingImport = (total > 0) ? parsed : null;

  // Cabeçalho do modal
  if(hasErr && total === 0){
    icon.textContent  = '🚫';
    title.textContent = 'Importação bloqueada';
    sub.textContent   = `${errors.length} erro(s) crítico(s) encontrado(s)${filename ? ' — ' + filename : ''}`;
  } else if(hasErr){
    icon.textContent  = '⚠️';
    title.textContent = 'Atenção: erros encontrados';
    sub.textContent   = `${errors.length} erro(s) · ${warnings.length} aviso(s) · ${total} registros válidos${filename ? ' — ' + filename : ''}`;
  } else if(hasWarn){
    icon.textContent  = '⚠️';
    title.textContent = 'Avisos na base';
    const fcW = result.fixCount || 0;
    sub.textContent   = `${warnings.length} aviso(s)${fcW ? ' · 🔧 '+fcW+' autocorrigido(s)' : ''} · ${total} registros válidos${filename ? ' — ' + filename : ''}`;
  } else {
    const fcOk = result.fixCount || 0;
    icon.textContent  = fcOk ? '🔧' : '✅';
    title.textContent = fcOk ? 'Base importada com autocorreções' : 'Base validada com sucesso';
    sub.textContent   = `${total} registros prontos para importar${fcOk ? ' · 🔧 '+fcOk+' valor(es) corrigido(s) automaticamente' : ''}${filename ? ' — ' + filename : ''}`;
  }

  // Montar seções
  let html = '';

  // Seção OK (resumo)
  if(total > 0){
    const anos = [...new Set(parsed.map(r=>r.ano))].sort().join(', ');
    const jogs = [...new Set(parsed.map(r=>r.nome))].length;
    html += `<div class="val-section">
      <div class="val-sec-head val-sec-ok">✅ Registros válidos</div>
      <div class="val-row" style="flex-direction:column;gap:.3rem">
        <span><b>${total}</b> linhas processadas com sucesso</span>
        <span style="color:var(--muted);font-size:.74rem">📅 Anos: ${anos} &nbsp;|&nbsp; 👤 ${jogs} jogador(es) distintos</span>
      </div>
    </div>`;
  }

  // Seção autocorreções
  const fixCount = result.fixCount || 0;
  const fixLog   = result.fixLog   || [];
  if(fixCount > 0){
    // Agrupar por tipo para resumo
    const byTipo = {};
    fixLog.forEach(f => { byTipo[f.tipo] = (byTipo[f.tipo]||0)+1; });
    const resumo = Object.entries(byTipo).map(([t,n])=>`${n}× ${t}`).join(' · ');
    // Montar linhas detalhadas (máx 30 para não poluir)
    const fixRows = fixLog.slice(0,30).map(f =>
      `<div class="val-row"><span class="val-chip" style="background:#0ea5e922;color:#0ea5e9">${f.col}</span><span style="flex:1"><b>"${f.de}"</b> → <b style="color:#0ea5e9">"${f.para}"</b></span><span class="val-line">linha ${f.line}</span></div>`
    ).join('');
    const mais = fixLog.length > 30 ? `<div class="val-row" style="color:var(--muted);font-size:.73rem">… e mais ${fixLog.length-30} correção(ões) aplicada(s) automaticamente</div>` : '';
    html += `<div class="val-section" style="border-color:#0ea5e940">
      <div class="val-sec-head" style="background:#0ea5e918;border-color:#0ea5e940;color:#0ea5e9">🔧 Autocorrigidos (${fixCount}) — ${resumo}</div>
      ${fixRows}${mais}
    </div>`;
  }

  // Seção erros
  if(hasErr){
    const headerErrs = errors.filter(e=>e.type==='header');
    const cellErrs   = errors.filter(e=>e.type==='cell');
    html += `<div class="val-section">
      <div class="val-sec-head val-sec-err">❌ Erros (${errors.length}) — impedem linhas inválidas</div>`;
    headerErrs.forEach(e => {
      html += `<div class="val-row"><span class="val-chip val-badge-e">Cabeçalho</span><span style="flex:1">${e.msg}</span></div>`;
    });
    cellErrs.forEach(e => {
      html += `<div class="val-row"><span class="val-chip val-badge-e">${e.col}</span><span style="flex:1">${e.msg}</span><span class="val-line">linha ${e.line}</span></div>`;
    });
    html += '</div>';
  }

  // Seção avisos
  if(hasWarn){
    const headerW = warnings.filter(w=>w.type==='header');
    const cellW   = warnings.filter(w=>w.type==='cell');
    html += `<div class="val-section">
      <div class="val-sec-head val-sec-warn">⚠️ Avisos (${warnings.length}) — registros mantidos, mas confira</div>`;
    headerW.forEach(w => {
      html += `<div class="val-row"><span class="val-chip val-badge-w">Cabeçalho</span><span style="flex:1">${w.msg}</span></div>`;
    });
    cellW.forEach(w => {
      html += `<div class="val-row"><span class="val-chip val-badge-w">${w.col}</span><span style="flex:1">${w.msg}</span><span class="val-line">linha ${w.line}</span></div>`;
    });
    html += '</div>';
  }

  body.innerHTML = html;

  // Botões
  if(total > 0 && hasErr){
    // Tem registros válidos mas também erros: oferecer importar os válidos
    btnImp.style.display = 'inline-flex';
    btnOk.style.display  = 'none';
  } else if(total > 0 && !hasErr){
    // Tudo ok (com ou sem warnings)
    btnOk.style.display  = 'inline-flex';
    btnImp.style.display = 'none';
  } else {
    // Nenhum registro válido
    btnImp.style.display = 'none';
    btnOk.style.display  = 'none';
  }

  modal.classList.add('open');
}

function closeVal(){
  document.getElementById('valModal').classList.remove('open');
  _pendingImport = null;
}

function confirmImport(){
  if(!_pendingImport || !_pendingImport.length){ closeVal(); return; }
  rawData = recalcAprov(_pendingImport);  // recalcular com fórmula atual
  filteredData = [...rawData];
  _pendingImport = null;
  closeVal();
  init();
  // Registrar data e hora da importação
  const now = new Date();
  const fmt = now.toLocaleDateString('pt-BR') + ' ' + now.toLocaleTimeString('pt-BR',{hour:'2-digit',minute:'2-digit'});
  const badge = document.getElementById('updBadge');
  const updDate = document.getElementById('updDate');
  if(badge && updDate){ badge.style.display='inline-flex'; updDate.textContent=fmt; }
  // Resetar botão salvar (base nova, ainda não salva)
  const btn = document.getElementById('saveBtn');
  if(btn){ btn.classList.remove('saved'); btn.textContent = '💾 Salvar'; }
  // Toast de sucesso
  const anos = [...new Set(rawData.map(r=>r.ano))].sort().join(', ');
  showToast('✅ Base importada! ' + rawData.length + ' registros — Anos: ' + anos, '#5aa81a');
}

// Fechar modal ao clicar fora
document.addEventListener('click', function(e){
  const modal = document.getElementById('valModal');
  if(e.target === modal) closeVal();
});

function exportExcel(){if(!filteredData.length)return;const ws=XLSX.utils.json_to_sheet(filteredData);const wb=XLSX.utils.book_new();XLSX.utils.book_append_sheet(wb,ws,'Scouts');XLSX.writeFile(wb,'parebas_scouts.xlsx');}

function downloadModelo(){
  // Gera CSV modelo com cabeçalho exato e linhas de exemplo
  const sep=';';
  // Ordem das colunas conforme padrão da planilha
  // Ano · Colocação · Jogador · Pontos · G · AS · G+AS · ZMV · V+4 · E+2 · D+1 · PJ · PG · % · CAM-1 · CAZ-2 · CAV-2 · 7h15+1 · MEN-1 · Gols/Partida
  const header=['ano','Colocação','Jogador','Pontos','G','AS','G+AS','ZMV','V + 4','E + 2','D + 1','PJ','PG','%','CAM - 1','CAZ - 2','CAV - 2','7h15 + 1','MEN - 1','Gols/Partida'];
  const exemplos=[
  //  ano   col  jogador           pts   G   AS  G+AS ZMV  V+4  E+2  D+1   PJ   PG     %    CAM CAZ CAV h715 MEN  gpp
    [2024,   1, 'Jubrant',         374,  30,  58,  88,  20, 232,  60,  54, 142,  60, 60.92,   4,  0,  0,  32,  0, 0.21],
    [2024,   2, 'Geromel',         359,  17,  10,  27,  22, 224,  56,  53, 135,  56, 61.67,   4,  0,  0,  31,  1, 0.13],
    [2024,   3, 'Elvis',           359,  68,  54, 122,   0, 232,  52,  47, 130,  59, 63.65,   0,  0,  0,  29,  1, 0.52],
    [2025,   1, 'Elvis',           354,  84,  48, 132,   0, 236,  56,  36, 123,  58, 67.00,   1,  0,  0,  28,  1, 0.68],
    [2026,   1, 'Bruno Marcel',    219,  50,  40,  90,   0, 144,  30,  36,  87,  36, 60.00,   0,  0,  0,   9,  0, 0.57],
  ];
  const lines=[[...header,'$'].join(sep),...exemplos.map((r,i)=>[...r,i%2===0?'$':''].join(sep))];
  const blob=new Blob(['\uFEFF'+lines.join('\n')],{type:'text/csv;charset=utf-8;'});
  const url=URL.createObjectURL(blob);
  const a=document.createElement('a');
  a.href=url;
  a.download='parebas_modelo_base.csv';
  a.style.display='none';
  document.body.appendChild(a);
  a.click();
  setTimeout(()=>{document.body.removeChild(a);URL.revokeObjectURL(url);},200);
}

// ════════════════════════════════════════════
// ANO MULTI-SELECT DROPDOWN
// ════════════════════════════════════════════
let _anoDropdownOpen = false;

function buildAnoDropdown(anos) {
  const list = document.getElementById('anoList');
  if (!list) return;
  const _antes = {}; list.querySelectorAll('input[type=checkbox]').forEach(c => { _antes[c.value] = c.checked; });
  list.innerHTML = anos.map(a => `
    <label class="ano-check-item">
      <input type="checkbox" value="${String(Math.round(+a||a))}"${_antes[String(Math.round(+a||a))] === false ? '' : ' checked'} onchange="onAnoChange()">
      <span>${a}</span>
    </label>
  `).join('');
  updateAnoLabel();
}

function getSelectedAnos() {
  const checks = document.querySelectorAll('#anoList input[type=checkbox]:checked');
  return Array.from(checks).map(c => c.value);
}

function getAllAnos() {
  const checks = document.querySelectorAll('#anoList input[type=checkbox]');
  return Array.from(checks).map(c => c.value);
}

function onAnoChange() {
  updateAnoLabel();
  applyFilters();
}

function setAllAnos(checked) {
  document.querySelectorAll('#anoList input[type=checkbox]').forEach(c => c.checked = checked);
  updateAnoLabel();
  applyFilters();
}

function updateAnoLabel() {
  const all   = getAllAnos();
  const sel   = getSelectedAnos();
  const label = document.getElementById('anoLabel');
  if (!label) return;
  if (sel.length === 0) {
    label.textContent = '📅 Nenhum ano';
  } else if (sel.length === all.length) {
    label.textContent = '📅 Todos os anos';
  } else if (sel.length === 1) {
    label.textContent = '📅 ' + sel[0];
  } else {
    label.textContent = '📅 ' + sel.join(', ');
  }
}

function toggleAnoDropdown(e) {
  e.stopPropagation();
  const panel = document.getElementById('anoPanel');
  _anoDropdownOpen = !_anoDropdownOpen;
  panel.style.display = _anoDropdownOpen ? 'block' : 'none';
}

// Fechar dropdown ao clicar fora
document.addEventListener('click', function(e) {
  if (_anoDropdownOpen && !document.getElementById('anoDropdown').contains(e.target)) {
    document.getElementById('anoPanel').style.display = 'none';
    _anoDropdownOpen = false;
  }
});



// ════════════════════════════════════════════
// PROTEÇÃO POR SENHA — IMPORTAR BASE
// ════════════════════════════════════════════
const _PWD = 'lancer123';


// ════════════════════════════════════════════
// VINCULAÇÃO CSV ONLINE — AUTO-SYNC
// ════════════════════════════════════════════
const _LINK_SALVO    = 'parebas_csv_link';
const _LINK_TYPE_KEY = 'parebas_csv_type';
const _INTERVAL_KEY  = 'parebas_csv_interval';
const _LAST_SYNC_KEY = 'parebas_csv_last_sync';
let   _syncTimer     = null;
let   _syncRunning   = false;
let   _currentTab    = 'script';

// ── Abas do modal ──
function setLinkTab(tab){
  _currentTab = tab;
  ['direto','script'].forEach(t=>{
    const btn   = document.getElementById('tab'+t.charAt(0).toUpperCase()+t.slice(1));
    const panel = document.getElementById('panel'+t.charAt(0).toUpperCase()+t.slice(1));
    if(!btn||!panel) return;
    const on = t===tab;
    btn.style.background = on?'#5aa81a':'var(--surf2)';
    btn.style.color      = on?'#fff':'var(--muted)';
    btn.style.fontWeight = on?'700':'600';
    panel.style.display  = on?'flex':'none';
    if(on) panel.style.flexDirection='column';
  });
}

// ══════════════════════════════════════════════════════════
// JSONP — busca Apps Script SEM CORS (injeta <script> tag)
// Funciona em qualquer ambiente: browser, iframe, preview
// ══════════════════════════════════════════════════════════
function fetchScriptJSONP(scriptUrl){
  return new Promise((resolve, reject)=>{
    const cbName = '_parebas_cb_'+Date.now();
    const script = document.createElement('script');
    const timer  = setTimeout(()=>{
      cleanup();
      reject(new Error('TIMEOUT'));
    }, 20000);

    function cleanup(){
      clearTimeout(timer);
      if(script.parentNode) script.parentNode.removeChild(script);
      try{ delete window[cbName]; }catch(e){}
    }

    window[cbName] = function(data){
      cleanup();
      if(!data){ reject(new Error('EMPTY')); return; }
      // Converter JSON array → CSV
      try{
        if(Array.isArray(data) && data.length>0){
          const headers = Object.keys(data[0]);
          const rows = [headers, ...data.map(r=>headers.map(h=>String(r[h]===null||r[h]===undefined?'':r[h])))];
          const csv = rows.map(r=>r.map(v=>{
            const s=String(v); return (s.includes(',')||s.includes('"')||s.includes('\n'))?'"'+s.replace(/"/g,'""')+'"':s;
          }).join(',')).join('\n');
          resolve({ok:true, text:csv, via:'jsonp'});
        } else if(typeof data==='string'){
          resolve({ok:true, text:data, via:'jsonp-csv'});
        } else {
          reject(new Error('FORMATO_INVALIDO'));
        }
      }catch(e){ reject(e); }
    };

    // Adicionar parâmetro callback na URL
    const sep = scriptUrl.includes('?')?'&':'?';
    script.src = scriptUrl + sep + 'callback=' + cbName + '&_t=' + Date.now();
    script.onerror = ()=>{ cleanup(); reject(new Error('SCRIPT_ERROR')); };
    document.head.appendChild(script);
  });
}

// ── Fetch link direto /pub?output=csv (com fallback de proxy) ──
async function fetchCSV(rawUrl){
  const TO = 18000;
  function race(p){ return Promise.race([p, new Promise((_,r)=>setTimeout(()=>r(new Error('TO')),TO))]); }
  async function get(url,opts){
    try{
      const r=await race(fetch(url,Object.assign({cache:'no-store'},opts||{})));
      if(!r||!r.ok) return null;
      const t=await r.text();
      return (t&&t.trim().length>5)?t:null;
    }catch(e){ return null; }
  }
  const t1=await get(rawUrl);                                                               if(t1) return {ok:true,text:t1,via:'direto'};
  const t2=await get('https://corsproxy.io/?url='+encodeURIComponent(rawUrl));              if(t2) return {ok:true,text:t2,via:'corsproxy.io'};
  try{
    const r3=await race(fetch('https://api.allorigins.win/get?url='+encodeURIComponent(rawUrl),{cache:'no-store'}));
    if(r3&&r3.ok){const j=await r3.json();const t3=j&&j.contents;if(t3&&t3.trim().length>5)return{ok:true,text:t3,via:'allorigins'};}
  }catch(e3){}
  const t4=await get('https://api.allorigins.win/raw?url='+encodeURIComponent(rawUrl));     if(t4) return {ok:true,text:t4,via:'allorigins-raw'};
  return {ok:false};
}

// ── Wrapper unificado de busca ──
async function buscarPlanilha(url, tipo){
  if(tipo==='script'){
    try{
      return await fetchScriptJSONP(url);
    }catch(e){
      const msg = e.message==='TIMEOUT'
        ? 'Tempo limite (20s). Verifique se o Apps Script está implantado e acessível.'
        : e.message==='SCRIPT_ERROR'
        ? 'Não foi possível carregar o Apps Script. Verifique se a URL está correta e se o app está implantado com acesso <strong>Qualquer pessoa</strong>.'
        : e.message==='EMPTY'||e.message==='FORMATO_INVALIDO'
        ? 'O Apps Script retornou dados inválidos. Verifique o código no script.google.com.'
        : 'Erro ao acessar o Apps Script: '+e.message;
      return {ok:false, error:msg};
    }
  } else {
    const r = await fetchCSV(url);
    if(r.ok) return r;
    return {ok:false, error:
      'Não foi possível acessar a planilha após múltiplas tentativas.<br>'+
      'Certifique-se que está <strong>publicada na web</strong> (Arquivo → Compartilhar → Publicar na web → CSV)<br>'+
      'Ou use a aba <strong>⚙️ Apps Script</strong> para conexão garantida.'
    };
  }
}

// ── Validar CSV ──
function validarCSV(texto){
  const linhas=(texto||'').split('\n').filter(l=>l.trim());
  if(linhas.length<2) return {ok:false,error:'Planilha sem dados suficientes (menos de 2 linhas).'};
  const pri=linhas[0];
  if(!pri.includes(',')&&!pri.includes(';')) return {ok:false,error:'Conteúdo não reconhecido como CSV. Verifique o código do Apps Script.'};
  return {ok:true};
}

// ── Abrir modal ──
function openLinkImport(){
  const modal=document.getElementById('linkImportModal');
  if(!modal) return;
  const savedUrl  = localStorage.getItem(_LINK_SALVO)||'';
  const savedType = localStorage.getItem(_LINK_TYPE_KEY)||'script';
  const savedInt  = localStorage.getItem(_INTERVAL_KEY)||'10';
  const lastSync  = localStorage.getItem(_LAST_SYNC_KEY)||'';
  const selInt    = document.getElementById('syncIntervalSelect');
  if(selInt) selInt.value=savedInt;

  const inpD=document.getElementById('linkImportInput');
  const inpS=document.getElementById('scriptImportInput');
  if(savedType==='direto'&&inpD) inpD.value=savedUrl;
  if(savedType==='script'&&inpS) inpS.value=savedUrl;

  setLinkTab(savedType);

  const syncSt =document.getElementById('liSyncStatus');
  const desvBtn=document.getElementById('liDesvinculaBtn');
  const btn    =document.getElementById('linkImportBtn');
  if(savedUrl&&syncSt){
    const intMin=parseInt(savedInt)||0;
    const lbl=intMin===0?'manual':intMin<60?'a cada '+intMin+'min':'a cada 1h';
    syncSt.style.display='block';
    syncSt.innerHTML='✅ <strong>Planilha vinculada</strong> via '+(savedType==='script'?'Apps Script':'link direto')+' — atualização '+lbl+
      (lastSync?'<br><span style="color:var(--muted)">Última sync: '+lastSync+'</span>':'');
    if(desvBtn) desvBtn.style.display='inline-flex';
    if(btn) btn.textContent='🔄 Sincronizar agora';
  } else {
    if(syncSt)  syncSt.style.display='none';
    if(desvBtn) desvBtn.style.display='none';
    if(btn)     btn.textContent='🔗 Vincular e Importar';
  }
  document.getElementById('linkImportStatus').innerHTML='';
  document.getElementById('linkImportProgress').style.display='none';
  modal.style.display='flex';
  setTimeout(()=>{ const inp=document.getElementById(_currentTab==='script'?'scriptImportInput':'linkImportInput'); if(inp)inp.focus(); },120);
}

function closeLinkImport(){
  const m=document.getElementById('linkImportModal');
  if(m) m.style.display='none';
}

function setLinkStatus(msg,tipo){
  const el=document.getElementById('linkImportStatus');
  if(!el) return;
  el.style.color={info:'#0ea5e9',ok:'#5aa81a',err:'#e63c41',warn:'#f59e0b'}[tipo]||'#0ea5e9';
  el.innerHTML=msg;
}

function setLinkProgress(pct){
  const p=document.getElementById('linkImportProgress'),b=document.getElementById('linkImportBar');
  if(!p||!b) return;
  if(pct===null){p.style.display='none';b.style.width='0%';return;}
  p.style.display='block'; b.style.width=pct+'%';
}

// ── Confirmar vínculo ──
async function confirmLinkImport(){
  const tab=_currentTab;
  const btn=document.getElementById('linkImportBtn');
  const selInt=document.getElementById('syncIntervalSelect');
  const inpD=document.getElementById('linkImportInput');
  const inpS=document.getElementById('scriptImportInput');
  const rawUrl=((tab==='script'?inpS:inpD)||{value:''}).value.trim();
  const inp=tab==='script'?inpS:inpD;

  if(!rawUrl){
    setLinkStatus('❌ Cole o link antes de vincular.','err');
    if(inp) inp.style.borderColor='#e63c41';
    return;
  }
  if(inp) inp.style.borderColor='';

  let urlObj;
  try{ urlObj=new URL(rawUrl); }catch(e){
    setLinkStatus('❌ URL inválida. Deve começar com <code>https://</code>.','err');
    if(inp) inp.style.borderColor='#e63c41';
    return;
  }
  if(urlObj.protocol!=='https:'){
    setLinkStatus('❌ Use <code>https://</code>.','err');
    if(inp) inp.style.borderColor='#e63c41';
    return;
  }
  if(tab==='direto'){
    const isGS=rawUrl.includes('docs.google.com')||rawUrl.includes('spreadsheets.google.com');
    if(isGS&&!rawUrl.includes('output=csv')&&!rawUrl.endsWith('.csv')){
      setLinkStatus('⚠️ Falta <code>?output=csv</code> no link. Vá em <strong>Arquivo → Compartilhar → Publicar na web → CSV</strong>.','warn');
      if(inp) inp.style.borderColor='#f59e0b';
      return;
    }
  }

  if(inp) inp.style.borderColor='#0ea5e9';
  if(btn){btn.disabled=true;btn.textContent='⏳ Buscando...';}
  setLinkStatus(tab==='script'?'🔄 Carregando via Apps Script (JSONP)...':'🔄 Baixando planilha...','info');
  setLinkProgress(30);

  const result=await buscarPlanilha(rawUrl,tab);
  setLinkProgress(75);

  if(!result.ok){
    setLinkStatus('❌ '+(result.error||'Falha na conexão.'),'err');
    setLinkProgress(null);
    if(btn){btn.disabled=false;btn.textContent='🔗 Vincular e Importar';}
    return;
  }

  const val=validarCSV(result.text);
  if(!val.ok){
    setLinkStatus('❌ '+val.error,'err');
    setLinkProgress(null);
    if(btn){btn.disabled=false;btn.textContent='🔗 Vincular e Importar';}
    return;
  }

  // Salvar vínculo
  const intMin=parseInt(selInt&&selInt.value||'10')||0;
  localStorage.setItem(_LINK_SALVO,rawUrl);
  localStorage.setItem(_LINK_TYPE_KEY,tab);
  localStorage.setItem(_INTERVAL_KEY,String(intMin));
  const now=new Date();
  const fmt=now.toLocaleDateString('pt-BR')+' '+now.toLocaleTimeString('pt-BR',{hour:'2-digit',minute:'2-digit'});
  localStorage.setItem(_LAST_SYNC_KEY,fmt);

  iniciarAutoSync(rawUrl,tab,intMin);
  atualizarBadgeSync(fmt,intMin,tab);

  setLinkProgress(100);
  setLinkStatus('✅ Vinculado com sucesso! Carregando dados...','ok');

  setTimeout(()=>{
    closeLinkImport();
    setLinkProgress(null);
    if(btn){btn.disabled=false;btn.textContent='🔗 Vincular e Importar';}
    processCSVText(result.text);
  },500);
}

// ── Desvincular ──
function desvincularLink(){
  if(!confirm('Deseja remover o vínculo?\nO dashboard continuará com os dados locais.')) return;
  [_LINK_SALVO,_LINK_TYPE_KEY,_INTERVAL_KEY,_LAST_SYNC_KEY].forEach(k=>localStorage.removeItem(k));
  if(_syncTimer){clearInterval(_syncTimer);_syncTimer=null;}
  atualizarBadgeSync(null,0,'');
  closeLinkImport();
  showToast('🔗 Vínculo removido.','#f59e0b');
}

// ── Auto-sync ──
function iniciarAutoSync(url,tipo,intervalMin){
  if(_syncTimer){clearInterval(_syncTimer);_syncTimer=null;}
  if(!url||intervalMin<=0) return;
  _syncTimer=setInterval(async()=>{
    if(_syncRunning) return;
    _syncRunning=true;
    try{
      const r=await buscarPlanilha(url,tipo);
      if(r.ok&&validarCSV(r.text).ok){
        const now=new Date();
        const fmt=now.toLocaleDateString('pt-BR')+' '+now.toLocaleTimeString('pt-BR',{hour:'2-digit',minute:'2-digit'});
        localStorage.setItem(_LAST_SYNC_KEY,fmt);
        atualizarBadgeSync(fmt,intervalMin,tipo);
        processCSVText(r.text);
        showToast('🔄 Planilha sincronizada — '+fmt,'#0ea5e9');
      }
    }catch(e){}
    _syncRunning=false;
  },intervalMin*60*1000);
}

// ── Badge header ──
function atualizarBadgeSync(lastSync,intervalMin,tipo){
  let badge=document.getElementById('syncBadge');
  if(!badge){
    const upd=document.getElementById('updBadge');
    if(upd&&upd.parentNode){
      badge=document.createElement('div');
      badge.id='syncBadge';
      badge.style.cssText='display:none;align-items:center;gap:.35rem;font-size:.7rem;font-weight:600;padding:3px 10px;border-radius:20px;cursor:pointer;white-space:nowrap;border:1px solid #0ea5e940;background:rgba(14,165,233,.12);color:#0ea5e9';
      badge.onclick=()=>openLinkImport();
      badge.title='Clique para gerenciar a vinculação';
      upd.parentNode.insertBefore(badge,upd.nextSibling);
    }
  }
  if(!badge) return;
  if(!lastSync){badge.style.display='none';return;}
  const lbl=intervalMin<=0?'Manual':intervalMin<60?'Auto '+intervalMin+'min':'Auto 1h';
  badge.style.display='inline-flex';
  badge.innerHTML='🔗 '+lbl+' · '+lastSync;
}

// ── Restaurar ao abrir o dashboard ──
async function restaurarAutoSync(){
  const url    =localStorage.getItem(_LINK_SALVO)||'';
  const tipo   =localStorage.getItem(_LINK_TYPE_KEY)||'script';
  const intMin =parseInt(localStorage.getItem(_INTERVAL_KEY)||'0')||0;
  const last   =localStorage.getItem(_LAST_SYNC_KEY)||'';
  if(!url) return;
  atualizarBadgeSync(last||'–',intMin,tipo);
  if(intMin>0) iniciarAutoSync(url,tipo,intMin);
  if(!_syncRunning){
    _syncRunning=true;
    try{
      const r=await buscarPlanilha(url,tipo);
      if(r.ok&&validarCSV(r.text).ok){
        const now=new Date();
        const fmt=now.toLocaleDateString('pt-BR')+' '+now.toLocaleTimeString('pt-BR',{hour:'2-digit',minute:'2-digit'});
        localStorage.setItem(_LAST_SYNC_KEY,fmt);
        atualizarBadgeSync(fmt,intMin,tipo);
        processCSVText(r.text);
        showToast('🔗 Planilha sincronizada — '+fmt,'#0ea5e9');
      }
    }catch(e){ console.warn('Sync inicial:',e); }
    _syncRunning=false;
  }
}


// Wrapper global para processar texto CSV direto (usado pelo importador de link)
function processCSVText(csvText){
  // Cria um Blob com o texto CSV e faz o processo igual ao importCSV para .csv
  const blob = new Blob([csvText], {type:'text/csv;charset=utf-8'});
  const fakeFile = new File([blob], 'base_online.csv', {type:'text/csv'});

  // Simula o FileReader que importCSV usa para .csv
  const reader = new FileReader();
  reader.onload = function(e){
    const text = e.target.result;
    // ── Parse CSV (igual ao parseCSVText interno de importCSV) ──
    function parseCSV(rawText){
      const t = rawText.replace(/^\uFEFF/,'');
      const lines = t.split(/\r?\n/);
      const sep = (lines[0].indexOf(';')>lines[0].indexOf(',') && lines[0].indexOf(';')>-1)?';':',';
      const result=[];
      for(let li=0;li<lines.length;li++){
        const line=lines[li]; if(!line.trim())continue;
        const row=[]; let cur='',inQ=false;
        for(let i=0;i<line.length;i++){
          const ch=line[i];
          if(ch==='"'){ if(inQ&&line[i+1]==='"'){cur+='"';i++;}else inQ=!inQ; }
          else if(ch===sep&&!inQ){row.push(cur);cur='';}
          else{cur+=ch;}
        }
        row.push(cur); result.push(row);
      }
      return result;
    }

    const rows = parseCSV(text);
    if(!rows || rows.length < 2){
      showToast('❌ CSV vazio ou sem cabeçalho reconhecível.');
      return;
    }

    // Reutiliza importCSV internamente criando um DataTransfer com o arquivo
    const dt = new DataTransfer();
    dt.items.add(fakeFile);
    const fi = document.getElementById('importFileInput');
    if(fi){
      fi.files = dt.files;
      importCSV(fi);
    } else {
      showToast('❌ Erro interno: importFileInput não encontrado.');
    }
  };
  reader.readAsText(blob, 'UTF-8');
}

function openPwd(){
  const modal = document.getElementById('pwdModal');
  const inp   = document.getElementById('pwdInput');
  const err   = document.getElementById('pwdErr');
  if(!modal || !inp || !err) return;
  inp.value = '';
  err.textContent = '';
  inp.style.borderColor = '';
  modal.style.display = 'flex';
  // Aguarda o modal estar visível antes de focar
  requestAnimationFrame(()=>{ requestAnimationFrame(()=>{ inp.focus(); }); });
}

function closePwd(){
  const modal = document.getElementById('pwdModal');
  if(modal) modal.style.display = 'none';
}

function checkPwd(){
  const inp = document.getElementById('pwdInput');
  const err = document.getElementById('pwdErr');
  if(!inp || !err) return;
  if(inp.value === _PWD){
    closePwd();
    // Pequeno delay para o modal fechar antes de abrir o seletor de arquivo
    setTimeout(()=>{ document.getElementById('importFileInput').click(); }, 100);
  } else {
    err.textContent = '❌ Senha incorreta. Tente novamente.';
    inp.style.borderColor = '#e63c41';
    inp.style.animation = 'none';
    requestAnimationFrame(()=>{ inp.style.animation = 'pwdShake .3s'; });
    inp.value = '';
    inp.focus();
  }
}

// Fechar ao clicar fora do box
document.getElementById('pwdModal').addEventListener('click', function(e){
  if(e.target === this) closePwd();
});


// ════════════════════════════════════════════
// PERSISTÊNCIA — localStorage
// ════════════════════════════════════════════
const STORAGE_KEY  = 'parebas_rawData';
const STORAGE_DATE = 'parebas_updDate';
// ── STORAGE: localStorage primário, JSONBin opcional ao salvar ──
const JSONBIN_KEY = '$2a$10$BnFNmOr1UpP5HQJkHuF9W.6Y4Czo.G3TzJKBUOLxQfS6EuwC3tBJS';
let _binId = null;

function getBinId(){
  if(_binId) return _binId;
  try{ _binId = localStorage.getItem('parebas_binId'); }catch(e){}
  return _binId;
}

async function saveToStorage(){
  if(!rawData||rawData.length===0){
    showToast('\u26a0\ufe0f Nenhuma base importada para salvar.','#f59e0b');
    return;
  }
  const now = new Date();
  const fmt = now.toLocaleDateString('pt-BR')+' '+now.toLocaleTimeString('pt-BR',{hour:'2-digit',minute:'2-digit'});
  const payload = {data:(window.JOGOS?JOGOS.baseParaSalvar():rawData), date:fmt, total:rawData.length, baseSig:_embSig()};

  // Salvar no localStorage (sessão local)
  try{
    localStorage.setItem(STORAGE_KEY, JSON.stringify(payload));
    localStorage.setItem(STORAGE_DATE, fmt);
  }catch(e){}

  // ── GERAR HTML PUBLICÁVEL com EMBEDDED atualizado ──
  // Serializar rawData no formato compacto igual ao EMBEDDED original
  function fv(v){
    if(typeof v==='number'){
      if(Number.isInteger(v)) return String(v);
      return String(parseFloat(v.toFixed(2)));
    }
    return String(v);
  }
  const linhas = (window.JOGOS?JOGOS.baseParaSalvar():rawData).map(r => {
    const posStr = r.pos ? ',pos:"'+r.pos+'"' : '';
    return '{ano:'+r.ano+',col:'+(r.col||0)+',nome:"'+r.nome+'"'+posStr
      +',pts:'+fv(r.pts)+',g:'+fv(r.g)+',as:'+fv(r.as)+',gas:'+fv(r.gas)
      +',zmv:'+fv(r.zmv)+',v4:'+fv(r.v4)+',e2:'+fv(r.e2)+',d1:'+fv(r.d1)
      +',pj:'+fv(r.pj)+',pg:'+fv(r.pg)+',aprov:'+fv(r.aprov)
      +',cam:'+fv(r.cam)+',caz:'+fv(r.caz)+',cav:'+fv(r.cav)
      +',h715:'+fv(r.h715)+',men:'+fv(r.men)+',gpp:'+fv(r.gpp)+((r.pago===0||r.pago===1)?',pago:'+r.pago:'')+'}';
  });
  const novoEmbedded = 'const EMBEDDED=[\n' + linhas.join(',\n') + '\n];';

  // Pegar o HTML atual da página e substituir o EMBEDDED
  const htmlAtual = window.JOGOS ? JOGOS.limparHTML(document.documentElement.outerHTML) : document.documentElement.outerHTML;
  // Usar âncora de comentário única para localizar o bloco EMBEDDED
  const _ANCHOR_START = '// EMBEDDED DATA — Parebas';
  const _ANCHOR_END   = '\n];';
  const idxAnchor = htmlAtual.indexOf(_ANCHOR_START);
  const idxS = idxAnchor >= 0 ? htmlAtual.indexOf('const EMBEDDED=[', idxAnchor) : -1;
  const idxE = idxS >= 0 ? htmlAtual.indexOf(_ANCHOR_END, idxS) + _ANCHOR_END.length : -1;
  if(idxS === -1){
    showToast('\u274c Erro ao gerar arquivo. Tente reimportar.','#e63c41');
    return;
  }
  const htmlNovo = htmlAtual.substring(0,idxS) + novoEmbedded + htmlAtual.substring(idxE);

  // Download automático do HTML atualizado
  const blob = new Blob([htmlNovo], {type:'text/html;charset=utf-8'});
  const url  = URL.createObjectURL(blob);
  const a2   = document.createElement('a');
  a2.href    = url;
  a2.download= 'parebas_scouts_'+now.getFullYear()+('0'+(now.getMonth()+1)).slice(-2)+('0'+now.getDate()).slice(-2)+'.html';
  a2.click();
  URL.revokeObjectURL(url);

  updateSaveUI(fmt, rawData.length);
  showToast('\ud83d\udce5 Arquivo gerado! Publique este HTML — a base j\u00e1 est\u00e1 embutida. ('+rawData.length+' registros)','#5aa81a');
}


function recalcAprov(data){
  // Recalcula aprov e gpp usando sempre a fórmula correta:
  // aprov = (v4+e2+d1)/(pj*4)*100
  return data.map(r=>{
    const v4 = +(r.v4)||0, e2 = +(r.e2)||0, d1 = +(r.d1)||0;
    const pj = +(r.pj)||0, pg = +(r.pg)||0, g  = +(r.g)||0;
    let ptsRes = v4 + e2 + d1;
    // Se v4/e2/d1 estão todos zerados mas temos pg e pj,
    // estimar: vitórias=pg, derrotas=(pj-pg), empates=0
    if(ptsRes===0 && pj>0 && pg>0){
      ptsRes = pg*4 + (pj-pg)*1;
    }
    const aprov = pj>0 ? +(ptsRes/(pj*4)*100).toFixed(1) : 0;
    const gpp   = pj>0 ? +(g/pj).toFixed(2) : 0;
    return {...r, ano: r.ano ? Math.round(+r.ano) : r.ano, v4:v4||pg*4, e2:e2, d1:d1||(pj-pg), aprov, gpp};
  });
}

function renderKPIs(a){
  const sel = getSelectedAnos(); // strings ['2026']
  const anosNum = sel.length > 0
    ? sel.map(Number)
    : [...new Set(rawData.map(r=>+r.ano))].sort();

  // Base para KPIs = rawData filtrado por ano (sem filtro de jogador)
  const baseKPI = rawData.filter(r => anosNum.includes(+r.ano) && _okPago(r));
  // aggData já recalcula aprov com (v4+e2+d1)/(pj*4)*100 — igual aos outros indicadores
  const aKPI = aggData(baseKPI);

  // Filtro de assiduidade: mesmo critério do gráfico de aproveitamento
  // max PJ por ano em rawData = total de partidas do campeonato
  const maxPJAno = {};
  anosNum.forEach(ano => {
    const vals = rawData.filter(r => +r.ano === ano).map(r => r.pj||0);
    maxPJAno[ano] = Math.max(...vals, 0);
  });

  // Verifica se jogador tem ≥ 50% de presença em cada ano selecionado
  const temAssiduidade = p => {
    const anosJog = anosNum.filter(ano => rawData.find(r => r.nome===p.nome && +r.ano===ano));
    if(!anosJog.length) return false;
    return anosJog.every(ano => {
      const r = rawData.find(x => x.nome===p.nome && +x.ano===ano);
      const ref = maxPJAno[ano]||0;
      return r && ref>0 && (r.pj||0)/ref >= 0.5;
    });
  };

  // Todos os KPIs usam o mesmo padrão: sort sobre aKPI
  const s = (arr,f) => [...arr].sort(f)[0];
  const top   = aKPI[0];
  const art   = s(aKPI,(x,y)=>y.g-x.g);
  const ast   = s(aKPI,(x,y)=>y.as-x.as);
  const gasT  = s(aKPI,(x,y)=>y.gas-x.gas);
  const zmvT  = s(aKPI,(x,y)=>y.zmv-x.zmv);
  const presT = s(aKPI,(x,y)=>y.h715-x.h715);
  const fpT   = s(aKPI,(x,y)=>x.pen-y.pen);
  const mvp   = s(aKPI.map(p=>({...p,ieg:calcIEG(p,aKPI)})),(x,y)=>y.ieg-x.ieg);

  // Aproveitamento e Gols/Jogo: mesmo padrão dos outros, mas filtrado por assiduidade
  // aKPI já tem aprov recalculado com fórmula correta pelo aggData
  const comAssid = aKPI.filter(p => p.pj>0 && temAssiduidade(p));
  const base4ap  = comAssid.length ? comAssid : aKPI; // fallback sem filtro
  const apT  = s(base4ap,(x,y)=>y.aprov-x.aprov);
  const gppT = s(base4ap,(x,y)=>y.gpp-x.gpp);

  const ks=[
    {i:'🏆',l:'Líder',          n:top?.nome,  v:top?.pts+' pts',                         c:'#f59e0b'},
    {i:'⚽',l:'Artilheiro',     n:art?.nome,  v:art?.g+' gols',                           c:'#5aa81a'},
    {i:'🎯',l:'Assistências',   n:ast?.nome,  v:ast?.as+' assists',                       c:'#60a5fa'},
    {i:'🔥',l:'Melhor G+AS',    n:gasT?.nome, v:gasT?.gas+' partic.',                     c:'#f97316'},
    {i:'🛡️',l:'Melhor ZMV',    n:zmvT?.nome, v:zmvT?.zmv+' jogos',                       c:'#22d3ee'},
    {i:'📈',l:'Aproveitamento',  n:apT?.nome,  v:apT?.aprov+'%',                          c:'#a855f7'},
    {i:'⭐',l:'Gols/Jogo',      n:gppT?.nome, v:gppT?.gpp+'/j',                           c:'#ec4899'},
    {i:'👏',l:'Presença',       n:presT?.nome,v:presT?.h715+' pts',                       c:'#14b8a6'},
    {i:'🤝',l:'Fair Play',      n:fpT?.nome,  v:fpT?.pen===0?'Zero':'-'+fpT?.pen+' pts',  c:'#84cc16'},
    {i:'🎖️',l:'MVP / IEG',     n:mvp?.nome,  v:'IEG '+mvp?.ieg,                          c:'#f59e0b'},
  ];
  document.getElementById('kpiGrid').innerHTML=ks.map(k=>`<div class="kpi"><div style="display:flex;align-items:flex-start;justify-content:space-between;gap:3px"><span style="font-size:1.3rem">${k.i}</span><span class="badge" style="background:${k.c}22;color:${k.c}">${k.v}</span></div><p class="kpi-lbl" style="margin-top:5px">${k.l}</p><p class="kpi-name" style="color:${k.c}">${(window.JOGOS&&JOGOS.fotoHtml)?JOGOS.fotoHtml(k.n):''}<span class="kpi-nm">${k.n||'—'}</span></p></div>`).join('');
}

// ════════════════════════════════════════════
// CHARTS
// ════════════════════════════════════════════
function chartRanking(a){
  // Chart.js indexAxis:'y' sem reverse: índice 0 = topo, último = baixo
  // Queremos: maior pts no topo → array ordenado desc (maior primeiro = índice 0 = topo)
  const d=sl([...a].sort((x,y)=>y.pts-x.pts),'Ranking');
  const cd=gc();
  mc('cRanking',{type:'bar',data:{labels:d.map(p=>p.nome),datasets:[{label:'Pontos',data:d.map(p=>p.pts),backgroundColor:d.map((_,i)=>P[i%P.length]+'cc'),borderRadius:5,borderSkipped:false}]},options:{indexAxis:'y',responsive:true,maintainAspectRatio:false,plugins:{...cd.plugins,legend:{display:false},datalabels:{color:isDark()?'#eef1ff':'#0b1233',anchor:'end',align:'right',font:{size:11,weight:'bold'},formatter:v=>v}},scales:{x:{...cd.scales.x,beginAtZero:true},y:{...cd.scales.y,reverse:false,ticks:{...cd.scales.y.ticks,font:{size:11}}}}},plugins:[ChartDataLabels]});
}

function chartAprov(a){
  // Anos presentes nos dados filtrados
  const anos=[...new Set(filteredData.map(r=>r.ano))].sort();

  // Total de partidas por ano = max PJ em RAWDATA (não filteredData)
  // para garantir referência correta mesmo com filtro de jogador ativo
  const totalPartidasAno={};
  anos.forEach(ano=>{
    const vals=rawData.filter(r=>+r.ano===ano).map(r=>r.pj||0);
    totalPartidasAno[ano]=Math.max(...vals,0);
  });

  // Assiduidade: jogador precisa ter ≥ 50% do total em CADA ano que participou
  const passou=p=>{
    const anosJog=anos.filter(ano=>filteredData.find(r=>r.nome===p.nome&&+r.ano===ano));
    if(!anosJog.length) return false;
    return anosJog.every(ano=>{
      const row=filteredData.find(r=>r.nome===p.nome&&+r.ano===ano);
      const total=totalPartidasAno[ano]||0;
      return row && total>0 && (row.pj/total)>=0.5;
    });
  };

  // Recalcular aprov de cada jogador direto dos campos v4/e2/d1 agregados
  // (não confiar no campo aprov do rawData que pode estar no formato antigo)
  const aFresh = a.map(p=>{
    const ptsRes=(p.v4||0)+(p.e2||0)+(p.d1||0);
    const aprov = p.pj>0 ? +(ptsRes/(p.pj*4)*100).toFixed(1) : 0;
    return {...p, aprov};
  });

  const d=sl([...aFresh].filter(p=>p.pj>0&&passou(p)).sort((x,y)=>y.aprov-x.aprov),'Aprov');
  const dByNome={};
  d.forEach(p=>{dByNome[p.nome]=p;});
  const cd=gc();
  mc('cAprov',{type:'bar',data:{labels:d.map(p=>p.nome),datasets:[{label:'Aproveit. %',data:d.map(p=>p.aprov),backgroundColor:d.map(p=>p.aprov>=75?'#5aa81acc':p.aprov>=55?'#f59e0bcc':'#e63c41cc'),borderRadius:5,borderSkipped:false}]},options:{indexAxis:'y',responsive:true,maintainAspectRatio:false,plugins:{...cd.plugins,legend:{display:false},datalabels:{color:isDark()?'#eef1ff':'#0b1233',anchor:'end',align:'right',font:{size:11},formatter:v=>v+'%'},tooltip:{callbacks:{title:ctx=>ctx[0].label,label:ctx=>{const nome=ctx[0]?.label||'';const p=dByNome[nome]||d[ctx.dataIndex];if(!p)return'';return`Aproveitamento: ${p.aprov}%`;},afterLabel:ctx=>{const nome=ctx[0]?.label||'';const p=dByNome[nome]||d[ctx.dataIndex];if(!p)return[];const nV=Math.round((p.v4||0)/4),nE=Math.round((p.e2||0)/2),nD=p.d1||0;const ptsRes=(p.v4||0)+(p.e2||0)+(p.d1||0);return[`────────────────────`,`V: ${nV} × 4 = ${p.v4||0} pts`,`E: ${nE} × 2 = ${p.e2||0} pts`,`D: ${nD} × 1 = ${nD} pts`,`Resultado: ${ptsRes} ÷ ${p.pj*4} × 100`,`PJ: ${p.pj} | Ref: ${anos.map(an=>an+':'+totalPartidasAno[an]).join(' | ')}`];}}}},scales:{x:{...cd.scales.x,beginAtZero:true,max:100},y:{...cd.scales.y,reverse:false,ticks:{...cd.scales.y.ticks,font:{size:11}}}}},plugins:[ChartDataLabels]});
}
function chartDist(a){const d=sl([...a].sort((x,y)=>y.pts-x.pts),'Dist');const cd=gc();mc('cDist',{type:'bar',data:{labels:d.map(p=>p.nome),datasets:[{label:'Vitórias',data:d.map(p=>p.v4),backgroundColor:'#5aa81acc'},{label:'Empates',data:d.map(p=>p.e2),backgroundColor:'#60a5facc'},{label:'Derrotas',data:d.map(p=>p.d1),backgroundColor:'#e63c41cc'},{label:'Presença',data:d.map(p=>p.h715),backgroundColor:'#f59e0bcc'},{label:'Gols Bônus',data:d.map(p=>p.g*2),backgroundColor:'#a855f7cc'},{label:'Punições',data:d.map(p=>-p.pen),backgroundColor:'#f9731699'}]},options:{indexAxis:'y',responsive:true,maintainAspectRatio:false,plugins:{...cd.plugins,datalabels:{display:ctx=>ctx.dataset.data[ctx.dataIndex]!==0&&Math.abs(ctx.dataset.data[ctx.dataIndex])>=2,color:'#fff',anchor:'center',align:'center',font:{size:11,weight:'bold'},formatter:v=>v===0?'':v}},scales:{x:{...cd.scales.x,stacked:true},y:{...cd.scales.y,stacked:true,reverse:false,ticks:{...cd.scales.y.ticks,font:{size:11}}}}},plugins:[ChartDataLabels]});}
function chartScatter(a){const d=sl(a,'Scatter');const mxP=Math.max(...a.map(p=>p.pts))||1;const cd=gc();mc('cScatter',{type:'bubble',data:{datasets:[{label:'Jogadores',data:d.map((p,i)=>({x:p.pj,y:p.aprov,r:Math.max(4,p.pts/mxP*26),nome:p.nome,pts:p.pts})),backgroundColor:d.map((_,i)=>P[i%P.length]+'99'),borderColor:d.map((_,i)=>P[i%P.length]),borderWidth:1.5}]},options:{responsive:true,maintainAspectRatio:false,plugins:{...cd.plugins,legend:{display:false},datalabels:{display:false},tooltip:{callbacks:{label:c=>`${c.raw.nome}: ${c.raw.pts} pts (${c.parsed.x} PJ, ${c.parsed.y}%)`}}},scales:{x:{...cd.scales.x,title:{display:true,text:'Partidas Jogadas',color:isDark()?'#8d9be0':'#2b3a8c',font:{size:12}}},y:{...cd.scales.y,title:{display:true,text:'Aproveitamento %',color:isDark()?'#8d9be0':'#2b3a8c',font:{size:12}},min:0,max:100}}},plugins:[ChartDataLabels]});}
function chartOff(a){const d=sl([...a].sort((x,y)=>y.gas-x.gas),'Off');const cd=gc();mc('cOff',{type:'bar',data:{labels:d.map(p=>p.nome),datasets:[{label:'Gols',data:d.map(p=>p.g),backgroundColor:'#5aa81acc',borderRadius:4},{label:'Assistências',data:d.map(p=>p.as),backgroundColor:'#60a5facc',borderRadius:4}]},options:{indexAxis:'y',responsive:true,maintainAspectRatio:false,plugins:{...cd.plugins,datalabels:{display:ctx=>ctx.dataset.data[ctx.dataIndex]!==0&&Math.abs(ctx.dataset.data[ctx.dataIndex])>=2,color:'#fff',anchor:'center',align:'center',font:{size:11,weight:'bold'},formatter:v=>v===0?'':v}},scales:{x:{...cd.scales.x,stacked:true},y:{...cd.scales.y,stacked:true,reverse:false,ticks:{...cd.scales.y.ticks,font:{size:11}}}}},plugins:[ChartDataLabels]});}
function chartEff(a){const d=sl([...a].filter(p=>p.pj>=3).sort((x,y)=>y.gaspp-x.gaspp),'Eff');const cd=gc();mc('cEff',{type:'bar',data:{labels:d.map(p=>p.nome),datasets:[{label:'(G+AS)/Jogo',data:d.map(p=>p.gaspp),backgroundColor:d.map((_,i)=>P[i%P.length]+'cc'),borderRadius:5,borderSkipped:false}]},options:{indexAxis:'y',responsive:true,maintainAspectRatio:false,plugins:{...cd.plugins,legend:{display:false},datalabels:{color:isDark()?'#eef1ff':'#0b1233',anchor:'end',align:'right',font:{size:11},formatter:v=>v.toFixed(2)}},scales:{x:{...cd.scales.x,beginAtZero:true},y:{...cd.scales.y,reverse:false,ticks:{...cd.scales.y.ticks,font:{size:11}}}}},plugins:[ChartDataLabels]});}
function chartGoalYear(){
  const anos=[...new Set(filteredData.map(r=>r.ano))].sort();
  const allA=aggData(filteredData);
  const top=sl([...allA].sort((a,b)=>b.g-a.g).filter(p=>p.g>0),'GoalYear').map(p=>p.nome);
  const cd=gc();mc('cGoalYear',{type:'bar',data:{labels:top,datasets:anos.map((a,i)=>({label:String(a),data:top.map(n=>{const r=filteredData.find(x=>x.nome===n&&x.ano===a);return r?r.g:0;}),backgroundColor:P[i]+'cc',borderRadius:4}))},options:{responsive:true,maintainAspectRatio:false,plugins:{...cd.plugins,datalabels:{display:ctx=>ctx.dataset.data[ctx.dataIndex]>0,color:isDark()?'#eef1ff':'#0b1233',anchor:'end',align:'top',font:{size:11,weight:'bold'},formatter:v=>v>0?v:''}},scales:{x:{...cd.scales.x,ticks:{...cd.scales.x.ticks,maxRotation:35,font:{size:11}}},y:{...cd.scales.y,beginAtZero:true}}},plugins:[ChartDataLabels]});
}
function chartZMV(a){const d=sl([...a].filter(p=>p.zmv>0).sort((x,y)=>y.zmv-x.zmv),'ZMV');const cd=gc();mc('cZMV',{type:'bar',data:{labels:d.map(p=>p.nome),datasets:[{label:'ZMV',data:d.map(p=>p.zmv),backgroundColor:d.map((_,i)=>P[i%P.length]+'cc'),borderRadius:5,borderSkipped:false}]},options:{indexAxis:'y',responsive:true,maintainAspectRatio:false,plugins:{...cd.plugins,legend:{display:false},datalabels:{color:isDark()?'#eef1ff':'#0b1233',anchor:'end',align:'right',font:{size:11},formatter:v=>v}},scales:{x:{...cd.scales.x,beginAtZero:true},y:{...cd.scales.y,reverse:false,ticks:{...cd.scales.y.ticks,font:{size:11}}}}},plugins:[ChartDataLabels]});}
function chartMatrix(a){const d=sl(a,'Matrix');const mxP=Math.max(...a.map(p=>p.pts))||1;const cd=gc();mc('cMatrix',{type:'bubble',data:{datasets:[{label:'Jogadores',data:d.map((p,i)=>({x:p.gas,y:p.zmv,r:Math.max(5,p.pts/mxP*22),nome:p.nome})),backgroundColor:d.map((_,i)=>P[i%P.length]+'99'),borderColor:d.map((_,i)=>P[i%P.length]),borderWidth:1.5}]},options:{responsive:true,maintainAspectRatio:false,plugins:{...cd.plugins,legend:{display:false},datalabels:{display:false},tooltip:{callbacks:{label:c=>`${c.raw.nome}: G+AS=${c.parsed.x}, ZMV=${c.parsed.y}`}}},scales:{x:{...cd.scales.x,title:{display:true,text:'G+AS (Ataque)',color:isDark()?'#8d9be0':'#2b3a8c',font:{size:12}}},y:{...cd.scales.y,title:{display:true,text:'ZMV (Defesa)',color:isDark()?'#8d9be0':'#2b3a8c',font:{size:12}}}}},plugins:[ChartDataLabels]});}
function chartDisc(a){const d=sl([...a].sort((x,y)=>y.pen-x.pen),'Disc');const cd=gc();mc('cDisc',{type:'bar',data:{labels:d.map(p=>p.nome),datasets:[{label:'Amarelo',data:d.map(p=>p.cam),backgroundColor:'#f59e0bcc',borderRadius:3},{label:'Azul',data:d.map(p=>p.caz),backgroundColor:'#60a5facc',borderRadius:3},{label:'Vermelho',data:d.map(p=>p.cav),backgroundColor:'#e63c41cc',borderRadius:3},{label:'MEN',data:d.map(p=>p.men),backgroundColor:'#a855f7cc',borderRadius:3}]},options:{indexAxis:'y',responsive:true,maintainAspectRatio:false,plugins:{...cd.plugins,datalabels:{display:ctx=>ctx.dataset.data[ctx.dataIndex]!==0&&Math.abs(ctx.dataset.data[ctx.dataIndex])>=2,color:'#fff',anchor:'center',align:'center',font:{size:11,weight:'bold'},formatter:v=>v===0?'':v}},scales:{x:{...cd.scales.x,stacked:true},y:{...cd.scales.y,stacked:true,reverse:false,ticks:{...cd.scales.y.ticks,font:{size:11}}}}},plugins:[ChartDataLabels]});}
function chartDiscImp(a){const d=sl([...a].sort((x,y)=>y.pen-x.pen),'DiscImp');const cd=gc();mc('cDiscImp',{type:'bar',data:{labels:d.map(p=>p.nome),datasets:[{label:'Pts Perdidos',data:d.map(p=>p.pen),backgroundColor:d.map(p=>p.pen>8?'#e63c41cc':p.pen>3?'#f59e0bcc':'#5aa81acc'),borderRadius:5,borderSkipped:false}]},options:{indexAxis:'y',responsive:true,maintainAspectRatio:false,plugins:{...cd.plugins,legend:{display:false},datalabels:{color:isDark()?'#eef1ff':'#0b1233',anchor:'end',align:'right',font:{size:11},formatter:v=>'-'+v}},scales:{x:{...cd.scales.x,beginAtZero:true},y:{...cd.scales.y,reverse:false,ticks:{...cd.scales.y.ticks,font:{size:11}}}}},plugins:[ChartDataLabels]});}
function chartEvol(){
  const anos=[...new Set(rawData.map(r=>r.ano))].sort();
  if(anos.length<2){mc('cEvol',{type:'bar',data:{labels:['Apenas 1 ano'],datasets:[]},options:{responsive:true,maintainAspectRatio:false,plugins:{legend:{display:false},title:{display:true,text:'Precisamos de 2+ anos',color:'#8d9be0'}}}});return;}
  const allA=aggData(filteredData);const nomes=sl(allA,'Evol').map(p=>p.nome);
  const cd=gc();
  const wrap=document.getElementById('cEvolWrap');
  if(wrap){const h=wrap.getBoundingClientRect().height;if(h<10)wrap.style.height='400px';}
  const ch=mc('cEvol',{type:'line',data:{labels:anos.map(String),datasets:nomes.map((n,i)=>({label:n,data:anos.map(a=>{const row=rawData.find(r=>r.nome===n&&r.ano===a);return (row&&_okPago(row))?_colPop(row):null;}),borderColor:P[i%P.length],backgroundColor:P[i%P.length]+'33',tension:.4,fill:false,pointRadius:5,pointHoverRadius:7,pointBorderWidth:2,spanGaps:true}))},options:{responsive:true,maintainAspectRatio:false,plugins:{...cd.plugins,datalabels:{display:false},tooltip:{callbacks:{label:c=>`${c.dataset.label}: ${c.parsed.y}º`}}},scales:{x:{...cd.scales.x},y:{...cd.scales.y,reverse:true,title:{display:true,text:'Colocação',color:isDark()?'#8d9be0':'#2b3a8c',font:{size:12}},ticks:{...cd.scales.y.ticks,stepSize:1}}}},plugins:[ChartDataLabels]});
  if(ch) requestAnimationFrame(()=>{ try{ch.resize();}catch(e){} });
}
function chartPtsYear(){
  const anos=[...new Set(filteredData.map(r=>r.ano))].sort();
  const allA=aggData(filteredData);const nomes=sl(allA,'PtsYear').map(p=>p.nome);
  const cd=gc();
  // Guard de altura — mesmo padrão do chartEvol para garantir renderização no mobile
  const wrap=document.getElementById('cPtsYearWrap');
  if(wrap){const h=wrap.getBoundingClientRect().height;if(h<10)wrap.style.height='350px';}
  const ch=mc('cPtsYear',{type:'line',data:{labels:anos.map(String),datasets:nomes.map((n,i)=>({label:n,data:anos.map(a=>{const r=filteredData.find(x=>x.nome===n&&x.ano===a);return r?r.pts:null;}),borderColor:P[i%P.length],backgroundColor:P[i%P.length]+'22',tension:.4,fill:false,pointRadius:5,pointHoverRadius:7,pointBorderWidth:2,spanGaps:true}))},options:{responsive:true,maintainAspectRatio:false,plugins:{...cd.plugins,datalabels:{display:false}},scales:{x:{...cd.scales.x},y:{...cd.scales.y,beginAtZero:false}}},plugins:[ChartDataLabels]});
  // Forçar resize após render para garantir linhas visíveis no mobile
  if(ch) requestAnimationFrame(()=>{ try{ch.resize();}catch(e){} });
}
function renderRadar(){
  try{ if(window.renderAnalise) renderAnalise(); }catch(e){ console.error('analise', e); }
  const p1n=document.getElementById('rp1')?.value,p2n=document.getElementById('rp2')?.value;
  const a=aggData(filteredData);if(!p1n||!a.length)return;
  const mx=f=>Math.max(...a.map(f))||1;
  const mxG=mx(p=>p.g),mxAs=mx(p=>p.as),mxZmv=mx(p=>p.zmv),mxPts=mx(p=>p.pts),mxGpp=mx(p=>p.gpp),mxH=mx(p=>p.h715),mxPen=mx(p=>p.pen)||1;
  const toR=p=>[Math.round(p.g/mxG*100),Math.round(p.as/mxAs*100),Math.round(p.aprov),Math.round(p.zmv/mxZmv*100),Math.round(p.pts/mxPts*100),Math.round(p.gpp/mxGpp*100),Math.round((1-p.pen/mxPen)*100),Math.round(p.h715/mxH*100)];
  const p1=a.find(p=>p.nome===p1n),p2=p2n?a.find(p=>p.nome===p2n):null;
  const ds=[];if(p1)ds.push({label:p1.nome,data:toR(p1),borderColor:'#5aa81a',backgroundColor:'#5aa81a33',borderWidth:2,pointRadius:4});if(p2)ds.push({label:p2.nome,data:toR(p2),borderColor:'#60a5fa',backgroundColor:'#60a5fa33',borderWidth:2,pointRadius:4});
  const cd=gc();mc('cRadar',{type:'radar',data:{labels:['Gols','Assistências','Aproveit.','ZMV','Pontuação','Gols/Jogo','Disciplina','Presença'],datasets:ds},options:{responsive:true,maintainAspectRatio:false,plugins:{...cd.plugins,datalabels:{display:false}},scales:{r:{ticks:{color:isDark()?'#8d9be0':'#2b3a8c',font:{size:11},backdropColor:'transparent',stepSize:25},grid:{color:isDark()?'rgba(255,255,255,.08)':'rgba(0,0,0,.07)'},pointLabels:{color:isDark()?'#eef1ff':'#0b1233',font:{size:12}},min:0,max:100}}},plugins:[ChartDataLabels]});
}

// ════════════════════════════════════════════
// HEATMAP / LISTS
// ════════════════════════════════════════════
function renderHeatmap(a){
  if(!document.getElementById('heatmap'))return;
  const d=sl(a,'Heat');const metrics=['g','as','gas','zmv','aprov','gpp'];const labels=['G','AS','G+AS','ZMV','Aprov%','G/Jogo'];
  const mx=metrics.map(m=>Math.max(...a.map(p=>+p[m]||0))||1);
  const clr=(v,max)=>{const n=v/max;return n>=.75?{bg:'#2b3a8c',c:'#c9d1f3'}:n>=.5?{bg:'#5aa81a',c:'#fff'}:n>=.25?{bg:'#9be34a',c:'#0b1233'}:{bg:'#fde68a',c:'#78350f'};};
  let h=`<table style="min-width:500px"><thead><tr><th style="position:sticky;top:0;background:var(--surf2);text-align:left;padding:7px 12px">Jogador</th>${labels.map(l=>`<th style="position:sticky;top:0;background:var(--surf2);text-align:center;padding:7px 6px">${l}</th>`).join('')}</tr></thead><tbody>`;
  d.forEach(p=>{h+=`<tr><td style="padding:5px 12px;font-weight:700;font-size:.78rem;white-space:nowrap">${p.nome}</td>`;metrics.forEach((m,i)=>{const v=+(p[m]||0).toFixed(2);const{bg,c}=clr(v,mx[i]);h+=`<td style="text-align:center;padding:2px 4px"><div class="hcell" style="background:${bg};color:${c};margin:auto">${v}</div></td>`;});h+=`</tr>`;});
  document.getElementById('heatmap').innerHTML=h+`</tbody></table>`;
}
function renderIEG(a){
  const d=sl(a.map(p=>({...p,ieg:calcIEG(p,a)})).sort((x,y)=>y.ieg-x.ieg),'IEG');
  document.getElementById('iegList').innerHTML=d.map((p,i)=>`<div class="row-item"><div class="rb ${i===0?'r1':i===1?'r2':i===2?'r3':'rn'}">${i+1}</div><span style="font-size:.8rem;font-weight:700;flex:1">${p.nome}</span><span style="font-size:.73rem;font-weight:800;color:var(--grass)">${p.ieg}/100</span><div class="pbar"><div class="pfill" style="width:${p.ieg}%"></div></div></div>`).join('');
}
function renderFairPlay(a){
  const d=sl([...a].sort((x,y)=>x.pen-y.pen),'FP');const mx=Math.max(...a.map(p=>p.pen))||1;
  document.getElementById('fpList').innerHTML=d.map((p,i)=>`<div class="row-item"><div class="rb ${i===0?'r1':i===1?'r2':i===2?'r3':'rn'}">${i+1}</div><span style="font-size:.8rem;font-weight:700;flex:1">${p.nome}</span><span class="badge" style="background:${p.pen===0?'#5aa81a22':p.pen<4?'#f59e0b22':'#e63c4122'};color:${p.pen===0?'#5aa81a':p.pen<4?'#f59e0b':'#e63c41'}">${p.pen===0?'✅ Sem punições':'-'+p.pen+' pts'}</span><div class="pbar"><div style="height:100%;border-radius:3px;background:${p.pen===0?'#5aa81a':p.pen<4?'#f59e0b':'#e63c41'};width:${(p.pen/mx)*100}%"></div></div></div>`).join('');
}
function renderRegularity(){
  const nomes=[...new Set(filteredData.map(r=>r.nome))];
  const all=nomes.map(n=>{const rows=filteredData.filter(r=>r.nome===n);if(rows.length<2)return{n,std:0,avg:rows[0]?.pts||0,anos:1};const vals=rows.map(r=>r.pts),avg=vals.reduce((s,v)=>s+v,0)/vals.length;return{n,std:Math.round(Math.sqrt(vals.reduce((s,v)=>s+(v-avg)**2,0)/vals.length)*10)/10,avg:Math.round(avg),anos:rows.length};});
  // Ordenar: menor σ primeiro (mais consistente = melhor = topo)
  const reg=[...all].sort((a,b)=>a.std-b.std||(b.avg-a.avg));
  const d=sl(reg,'Reg');const mx=Math.max(...reg.map(p=>p.std),1);
  // Renderizar: índice 0 = melhor (menor σ) = posição 1 = topo da lista
  document.getElementById('regList').innerHTML=d.map((p,i)=>{
    const clr=p.std<20?'#5aa81a':p.std<50?'#f59e0b':'#e63c41';
    const bgClr=p.std<20?'#5aa81a22':p.std<50?'#f59e0b22':'#e63c4122';
    // Barra invertida: menor σ = barra maior (quanto mais consistente, mais cheio)
    const barW=mx>0?Math.round((1-(p.std/mx))*100):100;
    return `<div class="row-item"><div class="rb ${i===0?'r1':i===1?'r2':i===2?'r3':'rn'}">${i+1}</div><span style="font-size:.79rem;font-weight:700;flex:1">${p.n}</span><span style="font-size:.7rem;color:var(--muted)">Média ${p.avg}pts</span><span class="badge" style="background:${bgClr};color:${clr}">σ ${p.std}</span><div class="pbar"><div style="height:100%;border-radius:3px;background:${clr};width:${barW}%"></div></div></div>`;
  }).join('');
}

// ════════════════════════════════════════════
// TABLE
// ════════════════════════════════════════════
function filterTable(){searchQ=document.getElementById('search').value.toLowerCase();renderTable(1);}

// Assinatura da base embutida (EMBEDDED): muda quando o HTML é republicado com dados diferentes.
function _embSig(){
  try{
    const s=JSON.stringify(EMBEDDED);let h=2166136261;
    for(let i=0;i<s.length;i++){h^=s.charCodeAt(i);h=Math.imul(h,16777619)>>>0;}
    return s.length+':'+h.toString(16);
  }catch(e){return '';}
}
function loadFromStorage(){
  // Apenas localStorage — zero chamadas de rede ao abrir a página
  try{
    const stored = localStorage.getItem(STORAGE_KEY);
    if(stored && stored.length > 10){
      const obj = JSON.parse(stored);
      // A cópia salva no navegador só vale se foi salva sobre esta mesma base embutida.
      // Se o HTML foi republicado com dados novos, ou a cópia é antiga (sem assinatura), a base embutida prevalece.
      if(!obj || obj.baseSig !== _embSig()){
        try{ localStorage.removeItem(STORAGE_KEY); localStorage.removeItem(STORAGE_DATE); }catch(e){}
        return false;
      }
      const parsed = obj.data || obj;
      const storedDate = obj.date || localStorage.getItem(STORAGE_DATE);
      if(parsed && parsed.length > 0){
        rawData = recalcAprov(parsed);
        filteredData = [...rawData];
        setTimeout(function(){
          init();
          if(storedDate) updateSaveUI(storedDate, rawData.length);
        }, 80);
        return true;
      }
    }
  }catch(e){ console.warn('loadFromStorage erro:',e); }
  return false;
}

function clearStorage(){
  if(!confirm('Tem certeza que deseja apagar a base salva?')) return;
  try{
    localStorage.removeItem(STORAGE_KEY);
    localStorage.removeItem(STORAGE_DATE);
    localStorage.removeItem('parebas_binId');
  }catch(e){}
  _binId = null;
  const btn = document.getElementById('saveBtn');
  if(btn){ btn.classList.remove('saved'); btn.textContent='\ud83d\udcbe Salvar'; }
  showToast('\ud83d\uddd1\ufe0f Base local removida.','#f59e0b');
}
function updateSaveUI(dateStr, total){
  // Atualizar botão salvar
  const btn = document.getElementById('saveBtn');
  if(btn){ btn.classList.add('saved'); btn.textContent = '💾 Salvo'; }
  // Atualizar badge de data
  const badge = document.getElementById('updBadge');
  const updDate = document.getElementById('updDate');
  if(badge && updDate){ badge.style.display='inline-flex'; updDate.textContent = dateStr; }
  // Atualizar badge de storage se existir
  const sb = document.getElementById('storageBadge');
  if(sb){ sb.style.display='inline-flex'; sb.title = total + ' registros salvos'; }
}

function showToast(msg, bg){
  const t = document.createElement('div');
  t.textContent = msg;
  t.style.cssText = 'position:fixed;bottom:1.5rem;right:1.5rem;background:'+bg+';color:#fff;padding:.75rem 1.2rem;border-radius:.65rem;font-weight:700;font-size:.85rem;z-index:9999;box-shadow:0 4px 20px #0005;max-width:340px';
  document.body.appendChild(t);
  setTimeout(()=>t.remove(), 4000);
}


// ════════════════════════════════════════════
// SELEÇÃO PEREBAS DO ANO
// ════════════════════════════════════════════
function renderSelecao(){
  const a=aggData(filteredData);
  const selRank=document.getElementById('selRanking');
  if(!a.length){
    if(selRank)selRank.innerHTML='<p style="color:var(--muted);font-size:.8rem;padding:.5rem">Nenhum dado disponível.</p>';
    return;
  }

  // Rankear todos pelo IEG
  const comIEG=a.map(p=>({...p,ieg:calcIEG(p,a)})).sort((x,y)=>y.ieg-x.ieg);

  // ── GOLEIRO: melhor GOL pelo IEG, ou placeholder ──
  const goleiros=comIEG.filter(p=>p.pos==='GOL');
  const melhorGol=goleiros[0]||null;
  const elGol=document.getElementById('jGol');
  if(elGol){
    if(melhorGol){
      const nomeG=melhorGol.nome.replace('Goleiro - ','').replace('Goleiro ','');
      const nomeShort=nomeG.substring(0,8);
      elGol.innerHTML=`<div class="jcard-avatar" style="width:34px;height:34px;font-size:.42rem;background:linear-gradient(145deg,#7c3aed,#a78bfa)">${nomeShort}<div class="jcard-num">1</div></div><div class="jcard-nome" style="font-size:.48rem">${nomeG}</div><div class="jcard-pos">GOL · IEG ${melhorGol.ieg}</div>`;
    } else {
      // Sem goleiro na base filtrada → placeholder fixo
      elGol.innerHTML=`<div class="jcard-avatar" style="width:34px;height:34px;font-size:.42rem;background:linear-gradient(145deg,#7c3aed,#a78bfa);opacity:.5">GOL</div><div class="jcard-nome" style="font-size:.48rem;opacity:.6">Goleiro</div><div class="jcard-pos" style="opacity:.5">GOL</div>`;
    }
  }

  // ── JOGADORES DE LINHA: apenas posições do campo (ATA, MEI, ZAG, ALA) ──
  // ZAG e ALA competem juntos pelas 3 vagas de defensor
  const posValidas=['ATA','MEI','ZAG','ALA'];
  const linha=comIEG.filter(p=>posValidas.includes(p.pos));

  // Separar por posição, ordenado por IEG (já está ordenado)
  const atas  = linha.filter(p=>p.pos==='ATA');
  const meis  = linha.filter(p=>p.pos==='MEI');
  const defes = linha.filter(p=>p.pos==='ZAG'||p.pos==='ALA'); // ZAG e ALA juntos

  // Pegar os melhores de cada posição (puro IEG, sem fallback cross-posição)
  const atacantes = atas.slice(0,2);
  const meias     = meis.slice(0,2);
  const zagueiros = defes.slice(0,3); // melhor defensor no centro

  // ── Preencher slots do campo ──
  function fillSlot(id,p,pos,posLabel,num){
    const el=document.getElementById(id);
    if(!el)return;
    if(!p){
      // Slot vazio — mostrar placeholder
      el.innerHTML=`<div class="jcard-avatar" style="opacity:.25;background:#334155">?</div><div class="jcard-pos" style="opacity:.35">${posLabel}</div>`;
      return;
    }
    const stat=pos==='ata'
      ?`${p.g||0}G · ${p.as||0}AS`
      :pos==='meia'
      ?`${p.aprov||0}% · IEG ${p.ieg}`
      :`ZMV ${p.zmv||0} · ${p.aprov||0}%`;
    const av=(p.nome.split(' ')[0]).substring(0,8);
    const posReal=p.pos||posLabel;
    el.innerHTML=`<div class="jcard-avatar">${av}<div class="jcard-num">${num}</div></div><div class="jcard-nome">${p.nome}</div><div class="jcard-pos">${posReal} · IEG ${p.ieg}</div><div class="jcard-stat">${stat}</div>`;
  }

  // Melhor defensor (zagueiros[0]) vai para o centro
  fillSlot('jZagC', zagueiros[0], 'zag', 'ZAG/ALA', 3);
  fillSlot('jZagE', zagueiros[1], 'zag', 'ZAG/ALA', 4);
  fillSlot('jZagD', zagueiros[2], 'zag', 'ZAG/ALA', 5);
  fillSlot('jMeiE', meias[0],     'meia','MEI',      6);
  fillSlot('jMeiD', meias[1],     'meia','MEI',      7);
  fillSlot('jAtaE', atacantes[0], 'ata', 'ATA',      1);
  fillSlot('jAtaD', atacantes[1], 'ata', 'ATA',      2);

  // ── Ranking lateral ──
  const selecionados=new Set([
    ...atacantes,...meias,...zagueiros,
    ...(melhorGol?[melhorGol]:[])
  ].filter(Boolean).map(p=>p.nome));

  const posNome={};
  atacantes.forEach(p=>{ if(p) posNome[p.nome]='⚡ ATA'; });
  meias.forEach(p=>{ if(p) posNome[p.nome]='🎯 MEI'; });
  zagueiros.forEach(p=>{ if(p) posNome[p.nome]='🛡️ '+p.pos; });
  if(melhorGol) posNome[melhorGol.nome]='🥅 GOL';

  const clr=i=>i===0?'#f59e0b':i===1?'#94a3b8':i===2?'#cd7f32':'var(--grass)';
  const cls=i=>i===0?'r1':i===1?'r2':i===2?'r3':'rn';
  const posBg={ATA:'rgba(230,60,65,.15)',MEI:'rgba(245,158,11,.15)',ZAG:'rgba(14,165,233,.15)',ALA:'rgba(14,165,233,.15)',GOL:'rgba(124,58,237,.15)'};
  const posClr={ATA:'#e63c41',MEI:'#f59e0b',ZAG:'#0ea5e9',ALA:'#0ea5e9',GOL:'#a78bfa'};

  if(selRank)selRank.innerHTML=comIEG.map((p,i)=>{
    const naSel=selecionados.has(p.nome);
    const posTag=p.pos?`<span style="padding:1px 5px;border-radius:6px;font-size:.56rem;font-weight:700;background:${posBg[p.pos]||'rgba(91,108,255,.15)'};color:${posClr[p.pos]||'var(--grass)'};">${p.pos}</span>`:'';
    return `<div class="sel-rank-item" style="${naSel?'border-color:var(--grass);background:rgba(91,108,255,.08)':''}">
      <div class="sel-rank-pos ${cls(i)}" style="background:${clr(i)};color:${i<3?'#000':'#fff'}">${i+1}</div>
      <span class="sel-rank-nome">${p.nome}</span>${posTag}
      ${naSel?`<span class="sel-rank-badge">${posNome[p.nome]}</span>`:''}
      <span class="sel-rank-score">IEG ${p.ieg}</span>
    </div>`;
  }).join('');
}


// ════════════════════════════════════════════
// IMPRESSÃO / PDF — RELATÓRIO PEREBAS
// ════════════════════════════════════════════

// ── Menu dropdown ──
function openPrintMenu(e){
  const menu = document.getElementById('printMenu');
  const overlay = document.getElementById('printOverlay');
  if(!menu) return;
  // Posicionar abaixo do botão
  const btn = document.getElementById('printBtn');
  const rect = btn.getBoundingClientRect();
  menu.style.top  = (rect.bottom + 6) + 'px';
  menu.style.right = (window.innerWidth - rect.right) + 'px';
  menu.style.left = 'auto';
  menu.style.display = 'flex';
  overlay.style.display = 'block';
  e.stopPropagation();
}

function closePrintMenu(){
  const menu = document.getElementById('printMenu');
  const overlay = document.getElementById('printOverlay');
  if(menu) menu.style.display = 'none';
  if(overlay) overlay.style.display = 'none';
}

// ── Gerar análise textual do Top 5 por seção ──
function gerarAnalise(a, secao){
  const top5 = a.slice(0, 5);
  const max = f => Math.max(...a.map(f)) || 1;

  const linhas = [];

  if(secao === 'pontuacao'){
    top5.forEach((p, i) => {
      const posStr = i===0 ? 'Lidera' : `${i+1}º lugar`;
      const diff = i > 0 ? ` (${top5[0].pts - p.pts} pts atrás do líder)` : '';
      linhas.push(`${i+1}. <strong>${p.nome}</strong> — ${p.pts} pts. ${posStr} com aproveitamento de ${p.aprov}% em ${p.pj} jogos${diff}.`);
    });
  }
  else if(secao === 'aproveitamento'){
    const anos = [...new Set(filteredData.map(r=>r.ano))].sort();
    const totalMax = {};
    anos.forEach(ano=>{
      const vals = rawData.filter(r=>+r.ano===ano).map(r=>r.pj||0);
      totalMax[ano] = Math.max(...vals, 0);
    });
    const passou = p => anos.some(ano => {
      const row = filteredData.find(r=>r.nome===p.nome&&+r.ano===ano);
      const total = totalMax[ano]||0;
      return row && total>0 && (row.pj/total)>=0.5;
    });
    const base = a.filter(p=>p.pj>0&&passou(p)).sort((x,y)=>y.aprov-x.aprov).slice(0,5);
    base.forEach((p, i) => {
      const nivel = p.aprov>=75 ? 'excelente' : p.aprov>=55 ? 'regular' : 'abaixo da média';
      linhas.push(`${i+1}. <strong>${p.nome}</strong> — ${p.aprov}% de aproveitamento (${nivel}). Disputou ${p.pj} partidas com ${Math.round(p.v4/4)} vitórias.`);
    });
  }
  else if(secao === 'ofensiva'){
    const base = [...a].sort((x,y)=>y.gas-x.gas).slice(0,5);
    base.forEach((p, i) => {
      const ratio = p.pj>0 ? (p.gas/p.pj).toFixed(2) : 0;
      linhas.push(`${i+1}. <strong>${p.nome}</strong> — ${p.gas} participações (${p.g}G + ${p.as}AS), média de ${ratio} por jogo.`);
    });
  }
  else if(secao === 'eficiencia'){
    const base = [...a].filter(p=>p.pj>=3).sort((x,y)=>y.gaspp-x.gaspp).slice(0,5);
    base.forEach((p, i) => {
      linhas.push(`${i+1}. <strong>${p.nome}</strong> — ${p.gaspp.toFixed(2)} G+AS por jogo em ${p.pj} partidas. Rendimento ${p.gaspp>=1.5?'muito alto':p.gaspp>=1?'alto':p.gaspp>=0.5?'médio':'baixo'}.`);
    });
  }
  else if(secao === 'artilharia'){
    const base = [...a].sort((x,y)=>y.g-x.g).slice(0,5);
    base.forEach((p, i) => {
      const gpp = p.pj>0 ? (p.g/p.pj).toFixed(2) : 0;
      linhas.push(`${i+1}. <strong>${p.nome}</strong> — ${p.g} gols (${gpp}/jogo). ${i===0?'Artilheiro da seleção.':''}`);
    });
  }
  else if(secao === 'zmv'){
    const base = [...a].filter(p=>p.zmv>0).sort((x,y)=>y.zmv-x.zmv).slice(0,5);
    base.forEach((p, i) => {
      const pct = p.pj>0 ? Math.round(p.zmv/p.pj*100) : 0;
      linhas.push(`${i+1}. <strong>${p.nome}</strong> — ${p.zmv} ZMV em ${p.pj} jogos (${pct}% de eficiência defensiva).`);
    });
  }
  else if(secao === 'regularidade'){
    const nomes = [...new Set(filteredData.map(r=>r.nome))];
    const reg = nomes.map(nome => {
      const rows = filteredData.filter(r=>r.nome===nome);
      if(rows.length<2) return null;
      const vals = rows.map(r=>r.pts);
      const avg = vals.reduce((s,v)=>s+v,0)/vals.length;
      const std = Math.round(Math.sqrt(vals.reduce((s,v)=>s+(v-avg)**2,0)/vals.length)*10)/10;
      return {nome, std, avg: Math.round(avg)};
    }).filter(Boolean).sort((a,b)=>a.std-b.std).slice(0,5);
    reg.forEach((p, i) => {
      const nivel = p.std<20 ? 'muito consistente' : p.std<50 ? 'regular' : 'oscilante';
      linhas.push(`${i+1}. <strong>${p.nome}</strong> — σ ${p.std} pts (${nivel}), média de ${p.avg} pts/temporada.`);
    });
  }
  else if(secao === 'disciplina'){
    const base = [...a].sort((x,y)=>y.pen-x.pen).slice(0,5);
    base.forEach((p, i) => {
      const desc = `${p.cam>0?p.cam+'×Amarelo ':''}${p.caz>0?p.caz+'×Azul ':''}${p.cav>0?p.cav+'×Vermelho ':''}${p.men>0?p.men+'×MEN':''}`.trim();
      linhas.push(`${i+1}. <strong>${p.nome}</strong> — ${p.pen} pts em punições. ${desc||'Sem infrações registradas.'}`);
    });
  }
  else if(secao === 'fairplay'){
    const base = [...a].sort((x,y)=>x.pen-y.pen).slice(0,5);
    base.forEach((p, i) => {
      linhas.push(`${i+1}. <strong>${p.nome}</strong> — ${p.pen===0?'✅ Sem punições.':'-'+p.pen+' pts em punições.'} ${p.pj} jogos disputados.`);
    });
  }
  else if(secao === 'evolucao'){
    const anos = [...new Set(rawData.map(r=>r.ano))].sort();
    const base = a.slice(0,5);
    base.forEach((p, i) => {
      const cols = anos.map(ano => {
        const row = rawData.find(r=>r.nome===p.nome&&r.ano===ano);
        return (row&&_okPago(row)) ? `${ano}:${_colPop(row)}º` : null;
      }).filter(Boolean);
      const trend = cols.length>=2 ? (()=>{
        const first = parseInt(cols[0].split(':')[1]);
        const last  = parseInt(cols[cols.length-1].split(':')[1]);
        return first > last ? '📈 evoluiu' : first < last ? '📉 regrediu' : '➡️ estável';
      })() : '';
      linhas.push(`${i+1}. <strong>${p.nome}</strong> — ${cols.join(' → ')}. ${trend}`);
    });
  }
  else if(secao === 'pontuacaoAno'){
    const anos = [...new Set(filteredData.map(r=>r.ano))].sort();
    const base = a.slice(0,5);
    base.forEach((p, i) => {
      const pts = anos.map(ano => {
        const row = filteredData.find(r=>r.nome===p.nome&&r.ano===ano);
        return row ? `${ano}:${row.pts}pts` : null;
      }).filter(Boolean);
      linhas.push(`${i+1}. <strong>${p.nome}</strong> — ${pts.join(' → ')}.`);
    });
  }
  else if(secao === 'ieg'){
    const base = a.map(p=>({...p, ieg:calcIEG(p,a)})).sort((x,y)=>y.ieg-x.ieg).slice(0,5);
    base.forEach((p, i) => {
      const destaque = i===0?'MVP da temporada. ':i===1?'Vice-MVP. ':i===2?'3º no IEG geral. ':'';
      linhas.push(`${i+1}. <strong>${p.nome}</strong> — IEG ${p.ieg}/100. ${destaque}${p.pts}pts, ${p.aprov}% aproveit., ${p.gas} G+AS.`);
    });
  }
  else if(secao === 'heatmap'){
    const base = a.slice(0,5);
    base.forEach((p,i)=>{
      linhas.push(`${i+1}. <strong>${p.nome}</strong> — ${p.g}G, ${p.as}AS, ${p.gas}G+AS, ZMV:${p.zmv}, Aprov:${p.aprov}%, G/Jogo:${p.gpp}.`);
    });
  }

  if(linhas.length===0) return '';
  return '<ul style="margin:.4rem 0 0 .2rem;padding:0;list-style:none;display:flex;flex-direction:column;gap:.2rem">'
    + linhas.map(l=>`<li style="font-size:7.5pt;color:#0f1740;line-height:1.5;padding:.15rem 0;border-bottom:1px solid #e6eaff">${l}</li>`).join('')
    + '</ul>';
}

// ── Construir HTML da página do relatório ──
function buildReportHTML(modo){
  const comentado = modo === 'comentado';
  const a   = aggData(filteredData);
  const anos = [...new Set(filteredData.map(r=>r.ano))].sort();
  const anoLabel = anos.length === [...new Set(rawData.map(r=>r.ano))].sort().length
    ? 'Todos os anos' : anos.join(' · ');
  const geradoEm = new Date().toLocaleString('pt-BR');
  const LOGO = (document.getElementById('hdr-logo')||{}).src||'';

  // ── Canvas → base64 ──
  function cImg(id, h){
    if(!id) return '';
    const el = document.getElementById(id);
    if(!el || el.tagName!=='CANVAS') return '';
    try{
      return `<img src="${el.toDataURL('image/png')}"
        style="width:100%;height:${h}px;object-fit:contain;display:block;border-radius:3px">`;
    }catch(e){ return ''; }
  }

  // ── 10 KPIs (idênticos ao dashboard) ──
  const anosNum = anos.map(Number);
  const baseK   = rawData.filter(r=>anosNum.includes(+r.ano)&&_okPago(r));
  const aK      = aggData(baseK);
  const sk      = (arr,f)=>[...arr].sort(f)[0];
  const maxPJ   = {};
  anosNum.forEach(ano=>{
    maxPJ[ano]=Math.max(...rawData.filter(r=>+r.ano===ano).map(r=>r.pj||0),0);
  });
  const temAs = p=>anosNum.filter(ano=>rawData.find(r=>r.nome===p.nome&&+r.ano===ano))
    .every(ano=>{const r=rawData.find(x=>x.nome===p.nome&&+x.ano===ano);const m=maxPJ[ano]||0;return r&&m>0&&(r.pj||0)/m>=0.5;});
  const kTop  = aK[0];
  const kArt  = sk(aK,(x,y)=>y.g-x.g);
  const kAst  = sk(aK,(x,y)=>y.as-x.as);
  const kGas  = sk(aK,(x,y)=>y.gas-x.gas);
  const kZmv  = sk(aK,(x,y)=>y.zmv-x.zmv);
  const kPres = sk(aK,(x,y)=>y.h715-x.h715);
  const kFp   = sk(aK,(x,y)=>x.pen-y.pen);
  const kMvp  = sk(aK.map(p=>({...p,ieg:calcIEG(p,aK)})),(x,y)=>y.ieg-x.ieg);
  const b4ap  = aK.filter(p=>p.pj>0&&temAs(p));
  const base4 = b4ap.length?b4ap:aK;
  const kAp   = sk(base4,(x,y)=>y.aprov-x.aprov);
  const kGpp  = sk(base4,(x,y)=>y.gpp-x.gpp);

  const KPS = [
    {i:'🏆',l:'Líder de Pontos',   n:kTop?.nome,  v:kTop?.pts+' pts',                       c:'#f59e0b'},
    {i:'⚽',l:'Artilheiro',        n:kArt?.nome,  v:kArt?.g+' gols',                        c:'#5aa81a'},
    {i:'🎯',l:'Assistências',      n:kAst?.nome,  v:kAst?.as+' assists',                    c:'#60a5fa'},
    {i:'🔥',l:'Melhor G+AS',       n:kGas?.nome,  v:kGas?.gas+' partic.',                   c:'#f97316'},
    {i:'🛡️',l:'Melhor ZMV',       n:kZmv?.nome,  v:kZmv?.zmv+' jogos',                    c:'#22d3ee'},
    {i:'📈',l:'Aproveitamento',    n:kAp?.nome,   v:(kAp?.aprov||0)+'%',                    c:'#a855f7'},
    {i:'⭐',l:'Gols / Jogo',       n:kGpp?.nome,  v:(kGpp?.gpp||0)+'/j',                    c:'#ec4899'},
    {i:'👏',l:'Presença',          n:kPres?.nome, v:kPres?.h715+' pts',                     c:'#14b8a6'},
    {i:'🤝',l:'Fair Play',         n:kFp?.nome,   v:kFp?.pen===0?'Zero':'-'+kFp?.pen+' pts',c:'#84cc16'},
    {i:'🎖️',l:'MVP / IEG',        n:kMvp?.nome,  v:'IEG '+(kMvp?.ieg||0),                  c:'#f59e0b'},
  ];

  const kpiHTML = `
  <table style="width:100%;border-collapse:collapse;margin-bottom:12px">
    <tr>
      ${KPS.slice(0,5).map(k=>`
      <td style="width:20%;background:#121b4a;border:1.5px solid #26337a;border-radius:7px;
                 padding:5px 3px;text-align:center;vertical-align:top">
        <div style="font-size:13pt;line-height:1">${k.i}</div>
        <div style="font-size:5.8pt;color:#8d9be0;font-weight:700;margin:2px 0;
                    text-transform:uppercase;letter-spacing:.02em">${k.l}</div>
        <div style="font-size:6.8pt;font-weight:800;color:#eef1ff;
                    white-space:nowrap;overflow:hidden;text-overflow:ellipsis">${k.n||'—'}</div>
        <div style="font-size:6.5pt;font-weight:700;color:${k.c}">${k.v||''}</div>
      </td>`).join('<td style="width:2px"></td>')}
    </tr>
    <tr><td colspan="9" style="height:5px"></td></tr>
    <tr>
      ${KPS.slice(5).map(k=>`
      <td style="width:20%;background:#121b4a;border:1.5px solid #26337a;border-radius:7px;
                 padding:5px 3px;text-align:center;vertical-align:top">
        <div style="font-size:13pt;line-height:1">${k.i}</div>
        <div style="font-size:5.8pt;color:#8d9be0;font-weight:700;margin:2px 0;
                    text-transform:uppercase;letter-spacing:.02em">${k.l}</div>
        <div style="font-size:6.8pt;font-weight:800;color:#eef1ff;
                    white-space:nowrap;overflow:hidden;text-overflow:ellipsis">${k.n||'—'}</div>
        <div style="font-size:6.5pt;font-weight:700;color:${k.c}">${k.v||''}</div>
      </td>`).join('<td style="width:2px"></td>')}
    </tr>
  </table>`;

  // ── Separador de seção ──
  function sep(t){
    return `<div style="background:#0b1233;color:#fff;font-size:8pt;font-weight:800;
      padding:4px 10px;border-radius:4px;margin:10px 0 6px;letter-spacing:.04em">${t}</div>`;
  }

  // ── Bloco canvas escuro ──
  function bCanvas(titulo,id,h,secao){
    const img=cImg(id,h); if(!img) return '';
    const analise=comentado?gerarAnalise(a,secao):'';
    return `<div style="margin-bottom:8px;page-break-inside:avoid">
      <div style="background:#5aa81a;color:#fff;font-size:7pt;font-weight:700;
                  padding:3px 8px;border-radius:4px 4px 0 0">${titulo}</div>
      <div style="background:#0b1233;border:1.5px solid #26337a;border-top:none;
                  border-radius:0 0 4px 4px;padding:4px">${img}</div>
      ${analise?`<div style="margin-top:3px;padding:4px 7px;background:#eef1fb;
        border-radius:4px;border-left:3px solid #5aa81a">
        <div style="font-size:6.5pt;font-weight:800;color:#0b1233;margin-bottom:2px">📊 Top 5 — ${titulo}</div>
        ${analise}</div>`:''}
    </div>`;
  }

  // ── Bloco tabela branca ──
  function bTab(titulo,html,secao){
    const analise=comentado?gerarAnalise(a,secao):'';
    return `<div style="margin-bottom:8px;page-break-inside:avoid">
      <div style="background:#5aa81a;color:#fff;font-size:7pt;font-weight:700;
                  padding:3px 8px;border-radius:4px 4px 0 0">${titulo}</div>
      <div style="border:1.5px solid #c9d1f3;border-top:none;border-radius:0 0 4px 4px;
                  padding:5px;background:#f7f8ff">${html}</div>
      ${analise?`<div style="margin-top:3px;padding:4px 7px;background:#eef1fb;
        border-radius:4px;border-left:3px solid #5aa81a">
        <div style="font-size:6.5pt;font-weight:800;color:#0b1233;margin-bottom:2px">📊 Top 5 — ${titulo}</div>
        ${analise}</div>`:''}
    </div>`;
  }

  // ── Grid 2 colunas ──
  function g2(a,b){
    return `<table style="width:100%;border-collapse:collapse;margin-bottom:0">
      <tr><td style="width:49%;vertical-align:top;padding-right:4px">${a}</td>
          <td style="width:49%;vertical-align:top;padding-left:4px">${b}</td></tr>
    </table>`;
  }

  // ── Helper tabela ──
  function mkTab(ths,rows){
    return `<table style="width:100%;border-collapse:collapse;font-size:7pt">
      <thead><tr style="background:#0b1233;color:#fff">
        ${ths.map(h=>`<th style="padding:2px 5px;text-align:${h.c?'center':'left'};
          font-weight:700;white-space:nowrap">${h.l}</th>`).join('')}
      </tr></thead>
      <tbody>${rows.map((r,i)=>`
        <tr style="background:${i%2===0?'#eef1fb':'#fff'}">
          ${r.map((v,j)=>`<td style="padding:2px 5px;text-align:${ths[j]?.c?'center':'left'};
            ${v.b?'font-weight:700;':''}${v.cl?'color:'+v.cl+';':''}">${v.t??v}</td>`).join('')}
        </tr>`).join('')}
      </tbody>
    </table>`;
  }

  // ══════════════════════════════════════════════════
  // DADOS DAS TABELAS
  // ══════════════════════════════════════════════════

  // IEG
  const iegList = a.map(p=>({...p,ieg:calcIEG(p,a)})).sort((x,y)=>y.ieg-x.ieg);
  const tabIEG  = mkTab(
    [{l:'#',c:1},{l:'Jogador'},{l:'Pos.',c:1},{l:'IEG',c:1},
     {l:'Pts',c:1},{l:'G+AS',c:1},{l:'G',c:1},{l:'AS',c:1},
     {l:'ZMV',c:1},{l:'PJ',c:1},{l:'Aprov%',c:1},{l:'Pun.',c:1}],
    iegList.map((p,i)=>[
      {t:i+1,b:1,cl:i===0?'#f59e0b':i<3?'#5aa81a':''},
      {t:p.nome,b:1},
      {t:p.pos||'—',cl:'#8d9be0'},
      {t:p.ieg,b:1,cl:'#5aa81a'},
      {t:p.pts,b:1},{t:p.gas},{t:p.g},{t:p.as},
      {t:p.zmv},{t:p.pj},
      {t:p.aprov+'%',cl:p.aprov>=65?'#5aa81a':p.aprov>=45?'#92400e':'#991b1b'},
      {t:p.pen===0?'✅':'-'+p.pen,cl:p.pen===0?'#5aa81a':'#991b1b'}
    ])
  );

  // Regularidade
  const regNm = [...new Set(filteredData.map(r=>r.nome))];
  const regD  = regNm.map(nome=>{
    const rows=filteredData.filter(r=>r.nome===nome);
    if(rows.length<2) return null;
    const vals=rows.map(r=>r.pts),avg=vals.reduce((s,v)=>s+v,0)/vals.length;
    return {nome,std:+(Math.sqrt(vals.reduce((s,v)=>s+(v-avg)**2,0)/vals.length).toFixed(1)),avg:Math.round(avg)};
  }).filter(Boolean).sort((a,b)=>a.std-b.std);
  const tabReg = mkTab(
    [{l:'Jogador'},{l:'σ Desvio',c:1},{l:'Média pts',c:1},{l:'Nível',c:1}],
    regD.map(p=>[
      {t:p.nome,b:1},
      {t:p.std,b:1,cl:p.std<20?'#5aa81a':p.std<50?'#f59e0b':'#e63c41'},
      {t:p.avg},
      {t:p.std<20?'Consistente':p.std<50?'Regular':'Oscilante',
       cl:p.std<20?'#5aa81a':p.std<50?'#92400e':'#991b1b'}
    ])
  );

  // Fair Play
  const fpD = [...a].sort((x,y)=>x.pen-y.pen);
  const tabFP = mkTab(
    [{l:'#',c:1},{l:'Jogador'},{l:'Punições',c:1},
     {l:'CAM',c:1},{l:'CAZ',c:1},{l:'CAV',c:1},{l:'MEN',c:1}],
    fpD.map((p,i)=>[
      {t:i+1},{t:p.nome,b:1},
      {t:p.pen===0?'✅ Zero':'-'+p.pen,b:1,
       cl:p.pen===0?'#5aa81a':p.pen<4?'#92400e':'#991b1b'},
      {t:p.cam},{t:p.caz},{t:p.cav},{t:p.men}
    ])
  );

  // Tabela geral completa
  const tabGeral = mkTab(
    [{l:'#',c:1},{l:'Jogador'},{l:'Pos.',c:1},
     {l:'Pts',c:1},{l:'G',c:1},{l:'AS',c:1},{l:'G+AS',c:1},
     {l:'ZMV',c:1},{l:'PJ',c:1},{l:'Aprov%',c:1},
     {l:'G/J',c:1},{l:'V4',c:1},{l:'E2',c:1},{l:'D1',c:1},{l:'Pun.',c:1}],
    a.map((p,i)=>[
      {t:i+1,b:i<3,cl:i===0?'#f59e0b':i===1?'#9ca3af':i===2?'#cd7f32':''},
      {t:p.nome,b:1},
      {t:p.pos||'—',cl:'#8d9be0'},
      {t:p.pts,b:1,cl:i<3?'#5aa81a':''},
      {t:p.g},{t:p.as},{t:p.gas,b:1},
      {t:p.zmv},{t:p.pj},
      {t:p.aprov+'%',cl:p.aprov>=65?'#5aa81a':p.aprov>=45?'#92400e':'#e63c41'},
      {t:p.gpp},{t:p.v4},{t:p.e2},{t:p.d1},
      {t:p.pen===0?'✅':'-'+p.pen,cl:p.pen===0?'#5aa81a':'#991b1b'}
    ])
  );

  // Heatmap

  // ══════════════════════════════════════════════════
  // CAPA (background escuro)
  // ══════════════════════════════════════════════════
  const capa = `
  <div style="background:#050816;border-radius:8px;padding:14px;
              text-align:center;margin-bottom:12px">
    ${LOGO?`<img src="${LOGO}" style="height:50px;display:block;margin:0 auto 8px">`:''}
    <div style="font-size:14pt;font-weight:900;color:#eef1ff;letter-spacing:.04em">
      PEREBAS SOCIETY LAGUNA</div>
    <div style="font-size:9pt;color:#8d9be0;font-weight:600;margin-top:3px">
      Dashboard de Scouts — ${anoLabel}</div>
    <div style="font-size:7.5pt;color:#8d9be0;margin-top:4px">
      ${comentado?'📝 Relatório Comentado':'📊 Somente Gráficos'} &nbsp;·&nbsp; Gerado em ${geradoEm}
    </div>
  </div>`;

  // ══════════════════════════════════════════════════
  // PÁGINAS
  // ══════════════════════════════════════════════════

  // PÁG 1 — Capa + KPIs + Visão Geral
  const pag1 = `
  ${capa}
  ${kpiHTML}
  ${sep('📊 VISÃO GERAL')}
  ${g2(
    bCanvas('🏆 Ranking de Pontuação','cRanking',210,'pontuacao'),
    bCanvas('📉 Aproveitamento (%)','cAprov',210,'aproveitamento')
  )}
  ${bCanvas('📊 Origem dos Pontos','cDist',190,'pontuacao')}
  <div style="page-break-after:always"></div>`;

  // PÁG 2 — IEG
  const pag2 = `
  ${sep('⭐ ÍNDICE DE EFICIÊNCIA GERAL (IEG)')}
  ${bTab('⭐ IEG — Ranking Completo',tabIEG,'ieg')}
  <div style="page-break-after:always"></div>`;

  // PÁG 3 — Ataque
  const pag3 = `
  ${sep('⚽ ATAQUE')}
  ${g2(
    bCanvas('⚽ Participação Ofensiva (G+AS)','cOff',210,'ofensiva'),
    bCanvas('🎯 Eficiência Ofensiva (G+AS/Jogo)','cEff',210,'eficiencia')
  )}
  ${bCanvas('📈 Artilharia por Ano','cGoalYear',195,'artilharia')}
  <div style="page-break-after:always"></div>`;

  // PÁG 4 — Defesa + Disciplina
  const pag4 = `
  ${sep('🛡️ DEFESA')}
  ${bCanvas('🛡️ Ranking ZMV','cZMV',200,'zmv')}
  ${bTab('📊 Regularidade por Temporada',tabReg,'regularidade')}
  ${sep('🟨 DISCIPLINA')}
  ${g2(
    bCanvas('🟨 Cartões por Jogador','cDisc',200,'disciplina'),
    bCanvas('🚨 Impacto das Punições','cDiscImp',200,'disciplina')
  )}
  ${bTab('🤝 Fair Play — Ranking Disciplinar',tabFP,'fairplay')}
  <div style="page-break-after:always"></div>`;

  // PÁG 5 — Evolução
  const pag5 = `
  ${sep('📈 EVOLUÇÃO')}
  ${bCanvas('📈 Evolução de Colocação por Ano','cEvol',250,'evolucao')}
  ${bCanvas('📊 Pontuação por Ano','cPtsYear',230,'pontuacaoAno')}
  <div style="page-break-after:always"></div>`;

  // PÁG 6 — Tabela geral completa
  const pag6 = `
  ${sep('📋 TABELA GERAL — TODOS OS JOGADORES')}
  ${bTab('📋 Dados Completos',tabGeral,'pontuacao')}
  <div style="page-break-after:always"></div>`;

  // PÁG 7 — Seleção do Momento
  const pag7 = (()=>{
    // Replicar a lógica de renderSelecao
    const comIEG = a.map(p=>({...p,ieg:calcIEG(p,a)})).sort((x,y)=>y.ieg-x.ieg);
    const goleiros  = comIEG.filter(p=>p.pos==='GOL');
    const melhorGol = goleiros[0]||null;
    const posValidas= ['ATA','MEI','ZAG','ALA'];
    const linha     = comIEG.filter(p=>posValidas.includes(p.pos));
    const atacantes = linha.filter(p=>p.pos==='ATA').slice(0,2);
    const meias     = linha.filter(p=>p.pos==='MEI').slice(0,2);
    const zagueiros = linha.filter(p=>p.pos==='ZAG'||p.pos==='ALA').slice(0,3);

    // Construir card de jogador para o campo SVG
    function card(p, pos, num){
      if(!p){
        return `<div style="text-align:center;opacity:.35">
          <div style="width:34px;height:34px;border-radius:50%;background:#334155;
                      margin:0 auto;display:flex;align-items:center;justify-content:center;
                      font-size:7pt;color:#fff">?</div>
          <div style="font-size:5pt;color:#8d9be0;margin-top:2px">${pos}</div>
        </div>`;
      }
      const cores = {ATA:'#e63c41',MEI:'#f59e0b',ZAG:'#0ea5e9',ALA:'#0ea5e9',GOL:'#7c3aed'};
      const bg = cores[p.pos]||'#5aa81a';
      const av = p.nome.split(' ')[0].substring(0,8);
      const stat = p.pos==='ATA'||p.pos==='MEI'
        ? `${p.g}G·${p.as}AS`
        : p.pos==='GOL' ? `IEG ${p.ieg}`
        : `ZMV ${p.zmv}`;
      return `<div style="text-align:center">
        <div style="position:relative;width:36px;height:36px;margin:0 auto">
          <div style="width:36px;height:36px;border-radius:50%;
                      background:linear-gradient(145deg,${bg},${bg}aa);
                      border:2px solid rgba(255,255,255,.7);
                      display:flex;align-items:center;justify-content:center;
                      font-size:6pt;color:#fff;font-weight:700;
                      box-shadow:0 2px 6px #0006">${av}</div>
          <div style="position:absolute;top:-4px;right:-4px;
                      width:14px;height:14px;border-radius:50%;
                      background:#f59e0b;color:#000;
                      font-size:5.5pt;font-weight:900;
                      display:flex;align-items:center;justify-content:center;
                      border:1px solid #fff">${num}</div>
        </div>
        <div style="font-size:5.5pt;color:#eef1ff;font-weight:700;
                    margin-top:2px;white-space:nowrap;
                    overflow:hidden;text-overflow:ellipsis;max-width:52px">${p.nome.split(' ')[0]}</div>
        <div style="font-size:5pt;color:#8d9be0">${stat}</div>
      </div>`;
    }

    // Campo SVG com overlay de posições absolutas
    // Usar um SVG estendido com foreignObject para os cards
    // (mais confiável para impressão do que position:absolute)
    // Montar o campo como tabela de posições com o SVG de fundo

    // Posições em % do campo (380x520)
    // Para o PDF: campo com 190px de largura, 260px de altura (proporção 380:520)
    const W = 190, H = 260;
    const pos2px = (lPct, tPct) => ({
      x: Math.round(lPct/100 * W),
      y: Math.round(tPct/100 * H)
    });

    const slots = [
      {p: melhorGol,    num:1, lp:50, tp:7},
      {p: zagueiros[0], num:3, lp:50, tp:30},
      {p: zagueiros[1], num:4, lp:17, tp:30},
      {p: zagueiros[2], num:5, lp:83, tp:30},
      {p: meias[0],     num:6, lp:28, tp:51},
      {p: meias[1],     num:7, lp:72, tp:51},
      {p: atacantes[0], num:1, lp:32, tp:71},
      {p: atacantes[1], num:2, lp:68, tp:71},
    ];

    // Construir os cards como elementos SVG foreignObject
    const foreignObjects = slots.map(s=>{
      if(!s.p) return '';
      const cores = {ATA:'#e63c41',MEI:'#f59e0b',ZAG:'#0ea5e9',ALA:'#0ea5e9',GOL:'#7c3aed'};
      const bg = cores[s.p.pos]||'#5aa81a';
      const av = s.p.nome.split(' ')[0].substring(0,6);
      const stat = s.p.pos==='ATA'||s.p.pos==='MEI'
        ? `${s.p.g}G·${s.p.as}AS`
        : s.p.pos==='GOL' ? `IEG ${s.p.ieg}`
        : `ZMV ${s.p.zmv}`;
      // x,y em coordenadas do viewBox 380x520
      const cx = s.lp/100*380;
      const cy = s.tp/100*520;
      return `
      <!-- Card ${s.p.nome} -->
      <g transform="translate(${cx},${cy})">
        <circle r="22" fill="${bg}" fill-opacity=".9"
          stroke="rgba(255,255,255,.8)" stroke-width="1.5"/>
        <circle r="22" fill="url(#shimmer)" fill-opacity=".15"/>
        <text text-anchor="middle" dy="-5" font-size="9" font-weight="700"
          fill="white" font-family="Arial">${av}</text>
        <text text-anchor="middle" dy="5" font-size="7"
          fill="rgba(255,255,255,.85)" font-family="Arial">${stat}</text>
        <!-- Número da camisa -->
        <circle cx="16" cy="-16" r="7" fill="#f59e0b" stroke="white" stroke-width="1"/>
        <text x="16" y="-16" text-anchor="middle" dy="2.5" font-size="7"
          font-weight="900" fill="#000" font-family="Arial">${s.num}</text>
        <!-- Nome abaixo do círculo -->
        <text text-anchor="middle" dy="33" font-size="8" font-weight="700"
          fill="white" font-family="Arial"
          style="text-shadow:0 1px 3px #000">${s.p.nome.split(' ')[0]}</text>
      </g>`;
    }).join('');

    // SVG do campo com os cards integrados
    const campoSVG = `<svg viewBox="0 0 380 520" xmlns="http://www.w3.org/2000/svg"
        style="width:100%;max-width:240px;display:block;margin:0 auto;
               border-radius:8px;box-shadow:0 4px 20px #0008">
      <defs>
        <pattern id="gr2" x="0" y="0" width="38" height="520" patternUnits="userSpaceOnUse">
          <rect width="19" height="520" fill="#5aa81a"/>
          <rect x="19" width="19" height="520" fill="#3f7d10"/>
        </pattern>
        <radialGradient id="shimmer" cx="50%" cy="30%">
          <stop offset="0%" stop-color="white" stop-opacity=".3"/>
          <stop offset="100%" stop-color="white" stop-opacity="0"/>
        </radialGradient>
      </defs>
      <!-- Gramado -->
      <rect width="380" height="520" fill="url(#gr2)"/>
      <!-- Linha externa -->
      <rect x="16" y="14" width="348" height="492" fill="none"
        stroke="white" stroke-width="2.5" rx="2"/>
      <!-- Linha do meio -->
      <line x1="16" y1="260" x2="364" y2="260" stroke="white" stroke-width="2"/>
      <!-- Círculo central -->
      <circle cx="190" cy="260" r="46" fill="none" stroke="white" stroke-width="2"/>
      <circle cx="190" cy="260" r="3" fill="white"/>
      <!-- GOL superior -->
      <rect x="130" y="14" width="120" height="40" fill="none" stroke="white" stroke-width="2"/>
      <rect x="155" y="14" width="70" height="22" fill="none" stroke="white" stroke-width="1.5"/>
      <rect x="124" y="8" width="132" height="10" rx="2"
        fill="rgba(230,230,230,.95)" stroke="white" stroke-width="1.5"/>
      <circle cx="190" cy="80" r="3" fill="white"/>
      <path d="M130,54 Q190,96 250,54" fill="none" stroke="white" stroke-width="1.5"/>
      <!-- GOL inferior -->
      <rect x="130" y="466" width="120" height="40" fill="none" stroke="white" stroke-width="2"/>
      <rect x="155" y="484" width="70" height="22" fill="none" stroke="white" stroke-width="1.5"/>
      <rect x="124" y="502" width="132" height="10" rx="2"
        fill="rgba(230,230,230,.95)" stroke="white" stroke-width="1.5"/>
      <circle cx="190" cy="440" r="3" fill="white"/>
      <path d="M130,466 Q190,424 250,466" fill="none" stroke="white" stroke-width="1.5"/>
      <!-- Cards dos jogadores -->
      ${foreignObjects}
    </svg>`;

    // Tabela de selecionados
    const todosSelec = [
      ...(melhorGol?[{...melhorGol, posLabel:'🥅 GOL'}]:[]),
      ...zagueiros.filter(Boolean).map(p=>({...p, posLabel:'🛡️ '+p.pos})),
      ...meias.filter(Boolean).map(p=>({...p, posLabel:'🎯 MEI'})),
      ...atacantes.filter(Boolean).map(p=>({...p, posLabel:'⚡ ATA'})),
    ];

    const tabSelec = mkTab(
      [{l:'#',c:1},{l:'Jogador'},{l:'Posição',c:1},{l:'IEG',c:1},
       {l:'Pts',c:1},{l:'G',c:1},{l:'AS',c:1},{l:'ZMV',c:1},{l:'Aprov%',c:1}],
      todosSelec.map((p,i)=>[
        {t:i+1,b:1,cl:'#5aa81a'},
        {t:p.nome,b:1},
        {t:p.posLabel||p.pos,b:1,cl:'#5aa81a'},
        {t:p.ieg,b:1,cl:'#f59e0b'},
        {t:p.pts},{t:p.g},{t:p.as},{t:p.zmv},
        {t:p.aprov+'%',cl:p.aprov>=65?'#5aa81a':p.aprov>=45?'#92400e':'#e63c41'}
      ])
    );

    // Análise comentada da seleção
    const analSelec = comentado ? (()=>{
      const itens = todosSelec.slice(0,8).map((p,i)=>{
        const papel = p.posLabel||p.pos;
        const destaques = [];
        if(p.g>0) destaques.push(`${p.g} gols`);
        if(p.as>0) destaques.push(`${p.as} assistências`);
        if(p.zmv>0) destaques.push(`${p.zmv} ZMV`);
        return `${i+1}. <strong>${p.nome}</strong> (${papel}) — IEG ${p.ieg}, ${p.pts}pts, ${p.aprov}% de aproveitamento. ${destaques.length?'Destaques: '+destaques.join(', ')+'.':''}`;
      });
      return '<ul style="margin:.3rem 0;padding:0;list-style:none;display:flex;flex-direction:column;gap:.2rem">'
        + itens.map(l=>`<li style="font-size:7pt;color:#0f1740;line-height:1.5;padding:.1rem 0;border-bottom:1px solid #e6eaff">${l}</li>`).join('')
        + '</ul>';
    })() : '';

    return `
    ${sep('🏆 SELEÇÃO DO MOMENTO')}
    <table style="width:100%;border-collapse:collapse;margin-bottom:8px">
      <tr>
        <td style="width:52%;vertical-align:top;padding-right:8px">
          ${campoSVG}
        </td>
        <td style="width:48%;vertical-align:top;padding-left:4px">
          <div style="background:#5aa81a;color:#fff;font-size:7pt;font-weight:700;
                      padding:3px 8px;border-radius:4px 4px 0 0">⭐ Selecionados por IEG</div>
          <div style="border:1.5px solid #c9d1f3;border-top:none;border-radius:0 0 4px 4px;
                      padding:4px;background:#f7f8ff">
            ${tabSelec}
          </div>
          ${analSelec?`<div style="margin-top:5px;padding:5px 7px;background:#eef1fb;
            border-radius:4px;border-left:3px solid #5aa81a">
            <div style="font-size:6.5pt;font-weight:800;color:#0b1233;margin-bottom:3px">
              📊 Análise da Seleção</div>
            ${analSelec}
          </div>`:''}
        </td>
      </tr>
    </table>`;
  })();

  // Rodapé
  const rodape = `
  <div style="text-align:center;margin-top:12px;padding-top:8px;
              border-top:1px solid #d1fae5;font-size:6.5pt;color:#6b7280">
    Perebas Society Laguna · Dashboard de Scouts · ${geradoEm}
  </div>`;

  // ══════════════════════════════════════════════════
  // HTML FINAL
  // ══════════════════════════════════════════════════
  return `<!DOCTYPE html>
<html lang="pt-BR">
<head>
<meta charset="UTF-8">
<title>Relatório Perebas Society Laguna — ${anoLabel}</title>
<style>
  *{box-sizing:border-box;margin:0;padding:0}
  body{font-family:Arial,Helvetica,sans-serif;background:#fff;color:#0f1740;
       font-size:9pt;line-height:1.45}
  @page{size:A4 portrait;margin:10mm 10mm 10mm 10mm}
  table{border-collapse:collapse;width:100%}
  img{max-width:100%;display:block}
  #printBar{
    position:sticky;top:0;z-index:999;background:#0b1233;color:#fff;
    padding:8px 16px;display:flex;align-items:center;justify-content:space-between;
    font-family:Arial,sans-serif;font-size:10pt;box-shadow:0 2px 8px #0004
  }
  #printBar button{
    background:#5aa81a;color:#fff;border:none;padding:6px 16px;
    border-radius:6px;font-size:10pt;font-weight:700;cursor:pointer
  }
  #printBar .hint{font-size:8pt;opacity:.85;margin-left:10px}
  @media print{
    *{-webkit-print-color-adjust:exact!important;print-color-adjust:exact!important}
    #printBar{display:none!important}
    body{width:190mm;margin:0;padding:0}
    tr{page-break-inside:avoid}
  }
</style>
</head>
<body>
<div id="printBar">
  <span>📄 Relatório Perebas Society Laguna — ${anoLabel}</span>
  <div style="display:flex;align-items:center;gap:10px">
    <span class="hint">Escolha "Salvar como PDF" no destino</span>
    <button onclick="window.print()">🖨️ Imprimir / Salvar PDF</button>
  </div>
</div>
<div style="width:190mm;margin:0 auto;padding:4px">
  ${pag1}${pag2}${pag3}${pag4}${pag5}${pag6}${pag7}${rodape}
</div>
</body>
</html>`;
}


// ── Função principal: gerar PDF ──
function gerarPDF(modo){
  closePrintMenu();
  showToast('⏳ Preparando relatório...', '#7c3aed');

  const eraEscuro = document.documentElement.classList.contains('dark');

  // Ativar tema escuro para capturar canvas com fundo escuro
  if(!eraEscuro){
    document.documentElement.classList.add('dark');
    const tb = document.getElementById('themeBtn');
    if(tb) tb.textContent = '🌙';
  }

  // Re-renderizar charts com tema escuro
  dc();
  renderAll();

  // Aguardar Chart.js terminar de desenhar (requestAnimationFrame duplo + delay)
  requestAnimationFrame(()=>{ requestAnimationFrame(()=>{
    setTimeout(()=>{
      try{
        // Capturar HTML com os canvas já renderizados no tema escuro
        const html = buildReportHTML(modo);

        // Restaurar tema original APÓS capturar
        if(!eraEscuro){
          document.documentElement.classList.remove('dark');
          const tb = document.getElementById('themeBtn');
          if(tb) tb.textContent = '☀️';
          dc();
          renderAll();
        }

        // Criar Blob URL e abrir em nova aba
        // (chamado dentro do handler de click = sem bloqueio de popup)
        const blob = new Blob([html], {type:'text/html;charset=utf-8'});
        const url  = URL.createObjectURL(blob);
        const win  = window.open(url, '_blank');

        if(!win){
          // Browser bloqueou popup — oferecer download direto
          const a = document.createElement('a');
          a.href = url;
          const now = new Date();
          const dt  = now.getFullYear()+('0'+(now.getMonth()+1)).slice(-2)+('0'+now.getDate()).slice(-2);
          a.download = 'relatorio_perebas_'+dt+'.html';
          document.body.appendChild(a);
          a.click();
          document.body.removeChild(a);
          showToast('📥 Relatório baixado! Abra o arquivo e use Ctrl+P para imprimir em PDF.', '#5aa81a');
        } else {
          // Nova aba aberta com sucesso — disparar print automaticamente
          win.onload = function(){
            setTimeout(()=>{
              try{ win.print(); }catch(e){}
              // Revogar URL após uso
              setTimeout(()=>{ URL.revokeObjectURL(url); }, 60000);
            }, 500);
          };
          showToast('✅ Relatório aberto! Use Ctrl+P ou o menu do browser para salvar em PDF.', '#5aa81a');
        }

      }catch(err){
        // Garantir restauração do tema em caso de erro
        if(!eraEscuro){
          document.documentElement.classList.remove('dark');
          const tb = document.getElementById('themeBtn');
          if(tb) tb.textContent = '☀️';
          dc(); renderAll();
        }
        showToast('❌ Erro ao gerar relatório: '+err.message, '#e63c41');
        console.error('gerarPDF erro:', err);
      }
    }, 900);
  }); });
}


window.addEventListener('load',()=>{
  try{ if(window.Chart&&Chart.defaults&&Chart.defaults.font&&window.innerWidth>768){Chart.defaults.font.size=Math.round(13*(window.innerWidth>=3200?1.7:window.innerWidth>=2200?1.25:1));} }catch(e){}
  try{ if(window.Chart&&Chart.defaults&&Chart.defaults.font&&window.innerWidth<=768){Chart.defaults.font.size=12;} }catch(e){}
  try{ const found=loadFromStorage(); if(!found) loadEmbedded(); }catch(e){ loadEmbedded(); }
  // Pré-preencher link do Apps Script se não houver vínculo salvo
  (function(){
    const saved = localStorage.getItem(_LINK_SALVO)||'';
    if(!saved){
      const defaultUrl = 'https://script.google.com/macros/s/AKfycbzHwYQmXmrz-ki7br7mNqdZa_g-6136w64xx9mb4t_YipMOQs64mbo7t8WA6bGzBPg/exec';
      const inp = document.getElementById('scriptImportInput');
      if(inp) inp.value = defaultUrl;
    }
  })();
  // Restaurar vínculo de planilha online e auto-sync (se configurado)
  setTimeout(restaurarAutoSync, 500);
});
</script>

<div id="jgModal" class="jg-modal"><div id="jgSheet" class="jg-sheet"></div></div>
<script id="jogosScript">
/* ══════════════════════════════════════════════════════════════
   JOGOS DO ANO — núcleo: utilitários, SHA-256, agregação e mescla
   Pontos = V×4 + E×2 + D×1 + 7h15 − CAM − CAZ×2 − CAV×3 − MEN
   (fórmula conferida contra as 262 linhas da planilha rev01)
   ══════════════════════════════════════════════════════════════ */
(function(){
'use strict';

const JG = window.JOGOS = {
  dados: null, ano: null, per: 'mes', met: 'aprov', jog: '',
  admin: false, baseSnap: {}, ui: null, form: null, mf: null,
  pend: {dias: [], del: [], meta: false},
  fonte: 'nenhuma', sync: {estado: 'ocioso', msg: ''},
  PASS_HASH: 'f1d8d8afb781553e714b8a3530032f6d3db5be29eee3709e41a634546bd1977a',
  KEYS: {cache: 'parebas_jogos_cache', cfg: 'parebas_gh_cfg', tok: 'parebas_gh_token', auth: 'parebas_jogos_auth'},
  CFG_PADRAO: {owner: 'diretoria01lancer', repo: 'perebas', branch: 'main', path: 'jogos.json'},
  MIN_JOGOS: 5
};

const $ = id => document.getElementById(id);
const esc = s => String(s == null ? '' : s).replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const norm = s => String(s == null ? '' : s).normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase().replace(/\s+/g, ' ').trim();
const MESES = ['Janeiro','Fevereiro','Março','Abril','Maio','Junho','Julho','Agosto','Setembro','Outubro','Novembro','Dezembro'];
const MES3 = ['Jan','Fev','Mar','Abr','Mai','Jun','Jul','Ago','Set','Out','Nov','Dez'];
const DSEM = ['Dom','Seg','Ter','Qua','Qui','Sex','Sáb'];
const fmtData = iso => iso ? iso.slice(8,10) + '/' + iso.slice(5,7) + '/' + iso.slice(0,4) : '';
const diaSemana = iso => DSEM[new Date(iso + 'T12:00:00').getDay()];
const nf = (v, d) => Number(v).toLocaleString('pt-BR', {minimumFractionDigits: d == null ? 1 : d, maximumFractionDigits: d == null ? 1 : d});
const hoje = () => { const d = new Date(); return d.getFullYear() + '-' + String(d.getMonth()+1).padStart(2,'0') + '-' + String(d.getDate()).padStart(2,'0'); };
const dataValida = s => /^\d{4}-\d{2}-\d{2}$/.test(s) && !isNaN(new Date(s + 'T12:00:00')) && new Date(s + 'T12:00:00').toISOString().slice(0,10) === s;
Object.assign(JG, {$, esc, norm, MESES, MES3, fmtData, diaSemana, nf, hoje, dataValida});

JG.vazio = () => ({versao: 1, atualizadoEm: null, senhaHash: '', jogadores: {}, pagos: {}, aplicados: [], telSalt: '', dias: []});
JG.dados = JG.vazio();
/* textos que mudam conforme o destino dos dados (GitHub no modo antigo, banco no modo Supabase) */
JG.TXT = {em: ' no GitHub', conecte: 'Conecte o GitHub para publicar.', alvo: 'GitHub', conecteCurto: 'conecte o GitHub'};
JG.semAdmin = null;
JG.SBCFG = {url: 'https://jsdflkvpslehinzbmrzp.supabase.co', key: 'sb_publishable_D_nXa79QvbK19SdXvHSYnQ_nvN_ihc4'}; // preenchido na montagem; vazio = modo GitHub

/* ── SHA-256 (independente de crypto.subtle: funciona em file:// e http) ── */
JG.sha256 = function(str){
  const rotr = (x, n) => (x >>> n) | (x << (32 - n));
  const frac = x => ((x - Math.floor(x)) * 4294967296) | 0;
  const K = [], H = [];
  for (let n = 2, c = 0; c < 64; n++) {
    let p = true; for (let d = 2; d * d <= n; d++) if (n % d === 0) { p = false; break; }
    if (p) { if (c < 8) H.push(frac(Math.sqrt(n))); K.push(frac(Math.cbrt(n))); c++; }
  }
  const b = Array.from(new TextEncoder().encode(str)), l = b.length * 8;
  b.push(0x80); while (b.length % 64 !== 56) b.push(0);
  for (let i = 7; i >= 0; i--) b.push(i > 3 ? 0 : (l >>> (i * 8)) & 255);
  let h = H.slice(); const w = new Array(64);
  for (let i = 0; i < b.length; i += 64) {
    for (let t = 0; t < 16; t++) w[t] = (b[i+4*t] << 24) | (b[i+4*t+1] << 16) | (b[i+4*t+2] << 8) | b[i+4*t+3];
    for (let t = 16; t < 64; t++) {
      const s0 = rotr(w[t-15],7) ^ rotr(w[t-15],18) ^ (w[t-15] >>> 3);
      const s1 = rotr(w[t-2],17) ^ rotr(w[t-2],19) ^ (w[t-2] >>> 10);
      w[t] = (w[t-16] + s0 + w[t-7] + s1) | 0;
    }
    let [a, bb, c, d, e, f, g, hh] = h;
    for (let t = 0; t < 64; t++) {
      const S1 = rotr(e,6) ^ rotr(e,11) ^ rotr(e,25), ch = (e & f) ^ (~e & g);
      const t1 = (hh + S1 + ch + K[t] + w[t]) | 0;
      const S0 = rotr(a,2) ^ rotr(a,13) ^ rotr(a,22), mj = (a & bb) ^ (a & c) ^ (bb & c);
      const t2 = (S0 + mj) | 0;
      hh = g; g = f; f = e; e = (d + t1) | 0; d = c; c = bb; bb = a; a = (t1 + t2) | 0;
    }
    h = [h[0]+a|0, h[1]+bb|0, h[2]+c|0, h[3]+d|0, h[4]+e|0, h[5]+f|0, h[6]+g|0, h[7]+hh|0];
  }
  return h.map(x => ('00000000' + (x >>> 0).toString(16)).slice(-8)).join('');
};

/* ── Dados auxiliares ── */
JG.diasDoAno = ano => JG.dados.dias.filter(d => +d.data.slice(0,4) === +ano).sort((a,b) => a.data < b.data ? -1 : 1);
JG.anos = () => [...new Set(JG.dados.dias.map(d => +d.data.slice(0,4)))].sort((a,b) => a - b);
/* Temporadas: 2027 é a primeira temporada nova prevista na estrutura (botão, cadastro e dashboard já existem antes do primeiro jogo).
   Depois dela a lista cresce com o ano do calendário e com as datas lançadas. */
JG.ANO_NOVO = 2027;
JG.anosNovos = () => { const o = [], f = Math.max(JG.ANO_NOVO, new Date().getFullYear()); for (let a = JG.ANO_NOVO; a <= f; a++) o.push(a); return o; };
JG.anosAba = () => [...new Set(JG.anos().concat(JG.anosNovos()))].sort((a, b) => a - b);
JG.anoPadrao = () => { const c = new Date().getFullYear(); if (c >= JG.ANO_NOVO) return c; const d = JG.anos(); return d.length ? d[d.length - 1] : JG.ANO_NOVO; };

// linhas do dashboard que NÃO vieram das partidas (base importada/embutida), mais as guardadas em snapshot
JG.baseRows = () => {
  const b = (typeof rawData !== 'undefined' ? rawData : []).filter(r => !r._jg);
  const anos = new Set(b.map(r => +r.ano));
  Object.keys(JG.baseSnap).forEach(a => { if (!anos.has(+a)) JG.baseSnap[a].forEach(r => b.push(r)); });
  return b;
};
JG.baseParaSalvar = () => JG.baseRows();

/* Convidado: vaga avulsa de quem jogou só naquele dia ("Convidado 1", "Convidado 2"...). Entra na partida e no placar, mas não tem ranking. */
JG.ehConvidado = n => /^convidado(\s+\d+)?$/i.test(String(n == null ? '' : n).trim());
JG.proxConvidado = usados => { const u = new Set((usados || []).map(x => String(x).trim().toLowerCase())); let i = 1; while (u.has('convidado ' + i)) i++; return 'Convidado ' + i; };
JG.roster = () => {
  const s = new Set(Object.keys(JG.dados.jogadores));
  JG.baseRows().forEach(r => r.nome && s.add(r.nome));
  JG.dados.dias.forEach(d => {
    (d.chegaram||[]).concat(d.men||[], (d.chegada||[]).map(e => e.n)).forEach(n => s.add(n));
    Object.keys(d.times||{}).forEach(l => (d.times[l]||[]).forEach(n => s.add(n)));
    (d.partidas||[]).forEach(p => (p.A||[]).concat(p.B||[]).forEach(n => s.add(n)));
  });
  return [...s].filter(n => !JG.ehConvidado(n)).sort((a,b) => a.localeCompare(b, 'pt-BR'));
};
JG.canon = nome => {
  const n = norm(nome); if (!n) return '';
  const hit = JG.roster().find(x => norm(x) === n);
  return hit || String(nome).replace(/\s+/g, ' ').trim();
};
JG.posDe = nome => {
  if (JG.ehConvidado(nome)) return '—';
  const j = JG.dados.jogadores[nome]; if (j && j.pos) return j.pos;
  const rs = JG.baseRows().filter(r => r.nome === nome && r.pos).sort((a,b) => b.ano - a.ano);
  return rs.length ? String(rs[0].pos).toUpperCase() : 'MEI';
};
/* situação do ano: 1 = adimplente, 0 = inadimplente, 2 = convidado (não mensalista) */
JG.pagoMarcado = (nome, ano) => { const p = JG.dados.pagos[ano] && JG.dados.pagos[ano][nome]; return (p === 0 || p === 1 || p === 2) ? p : null; };
JG.pagoDe = (nome, ano) => {
  const p = JG.pagoMarcado(nome, ano);
  if (p !== null) return p;
  const r = JG.baseRows().find(r => r.nome === nome && +r.ano === +ano && (r.pago === 0 || r.pago === 1));
  return r ? r.pago : 1; // regra atual: todos adimplentes, salvo marcação contrária
};

/* ── Agregação: partidas → totais por jogador ── */
JG.agregar = function(dias){
  const P = {};
  const get = n => JG.ehConvidado(n) ? {} : P[n] || (P[n] = {nome: n, pj: 0, v: 0, e: 0, d: 0, g: 0, as: 0, cam: 0, caz: 0, cav: 0, h715: 0, zmv: 0, men: 0, menp: 0, gc: 0, dias: 0});
  dias.forEach(dia => {
    const pres = new Set();
    (dia.partidas || []).forEach(p => {
      if (p.wo) return; // WO não conta jogo nem estatística individual
      ['A','B'].forEach(t => (p[t] || []).forEach(n => {
        const x = get(n); x.pj++; pres.add(n);
        if (p.res === 'E') x.e++; else if (p.res === t) x.v++; else if (p.res === 'A' || p.res === 'B') x.d++;
      }));
      (p.zmv || []).forEach(n => { get(n).zmv++; }); // ZMV vale por partida
      Object.keys(p.ev || {}).forEach(n => {
        const e = p.ev[n], x = get(n);
        x.g += +e.g || 0; x.gc += +e.gc || 0; x.as += +e.as || 0; x.cam += +e.cam || 0; x.caz += +e.caz || 0; x.cav += +e.cav || 0;
      });
    });
    (dia.chegaram || []).forEach(n => { get(n).h715++; pres.add(n); });
    (dia.men || []).forEach(n => { const x = get(n); x.men++; x.menp += JG.pesoMen(String(dia.data).slice(0, 4)); });
    pres.forEach(n => get(n).dias++);
  });
  return P;
};
/* Placar da partida. Regra do racha para gol contra (GC): tira 1 gol do time de quem fez e soma 1 ao adversário.
   JG.REGRA_GC = 'padrao' passa a só somar 1 ao adversário (regra oficial do futebol). O GC nunca desconta pontos do jogador. */
JG.REGRA_GC = 'liquido';
JG.placar = p => {
  if (p.wo) return [p.res === 'A' ? 1 : 0, p.res === 'B' ? 1 : 0]; // WO: 1×0, sem gol de jogador
  const soma = (t, k) => (p[t] || []).reduce((a, n) => a + ((p.ev && p.ev[n] && +p.ev[n][k]) || 0), 0);
  const ga = soma('A', 'g'), gb = soma('B', 'g'), ca = soma('A', 'gc'), cb = soma('B', 'gc');
  return JG.REGRA_GC === 'padrao' ? [ga + cb, gb + ca] : [Math.max(0, ga - ca + cb), Math.max(0, gb - cb + ca)]; // placar nunca fica negativo
};
/* MEN (marcou e não foi): −2 pontos em 2024 e 2025; −3 a partir de 2026. */
JG.pesoMen = ano => +ano <= 2025 ? 2 : 3;
JG.pontos = x => 4*x.v + 2*x.e + x.d + x.h715 - x.cam - 2*x.caz - 3*x.cav - (x.menp !== undefined ? x.menp : x.men * 3);
JG.aprov = x => x.pj ? (4*x.v + 2*x.e + x.d) / (4*x.pj) * 100 : 0;

// linhas no formato interno do dashboard (mesmos campos do EMBEDDED)
JG.linhasDash = function(ano){
  const P = JG.agregar(JG.diasDoAno(ano));
  const arr = Object.values(P).map(x => {
    const v4 = 4*x.v, e2 = 2*x.e, d1 = x.d;
    return {
      ano: +ano, col: 0, nome: x.nome, pos: JG.posDe(x.nome), pts: JG.pontos(x), g: x.g, as: x.as, gas: x.g + x.as,
      zmv: x.zmv, v4, e2, d1, pj: x.pj, pg: x.v, aprov: x.pj ? +((v4+e2+d1)/(x.pj*4)*100).toFixed(1) : 0,
      cam: x.cam, caz: x.caz, cav: x.cav, h715: x.h715, men: x.men, gc: x.gc, gpp: x.pj ? +(x.g/x.pj).toFixed(2) : 0,
      pago: JG.pagoDe(x.nome, ano), _jg: 1
    };
  });
  arr.sort((a,b) => b.pts - a.pts || b.aprov - a.aprov || b.gas - a.gas || a.nome.localeCompare(b.nome, 'pt-BR'));
  arr.forEach((r,i) => r.col = i + 1);
  return arr;
};

/* ── Mescla com o dashboard (idempotente) ── */
JG.anoAplicado = ano => JG.dados.aplicados.includes(+ano);
JG.mergeRaw = function(raw){
  let base = raw.filter(r => !r._jg);
  const anosBase = new Set(base.map(r => +r.ano));
  // snapshots: se a base importada trouxe o ano de volta, o snapshot é atualizado
  Object.keys(JG.baseSnap).forEach(a => { if (anosBase.has(+a)) delete JG.baseSnap[a]; });
  const anosJogos = JG.anos();
  const aplicar = anosJogos.filter(a => {
    const temBase = anosBase.has(a) || !!JG.baseSnap[a];
    return !temBase || JG.anoAplicado(a);
  });
  const out = [];
  base.forEach(r => {
    if (aplicar.includes(+r.ano)) { (JG.baseSnap[r.ano] = JG.baseSnap[r.ano] || []).push(r); }
    else out.push(r);
  });
  // anos que deixaram de ser aplicados voltam do snapshot
  Object.keys(JG.baseSnap).forEach(a => {
    if (!aplicar.includes(+a)) { JG.baseSnap[a].forEach(r => out.push(r)); delete JG.baseSnap[a]; }
  });
  aplicar.forEach(a => JG.linhasDash(a).forEach(r => out.push(r)));
  return out;
};

/* ── Conferência: números das partidas × resumo anterior ── */
JG.conferir = function(ano){
  const antes = (JG.baseSnap[ano] || (typeof rawData !== 'undefined' ? rawData.filter(r => !r._jg && +r.ano === +ano) : []));
  const novas = JG.linhasDash(ano);
  const campos = [['pts','Pontos'],['pj','PJ'],['pg','PG'],['g','G'],['as','AS'],['zmv','ZMV'],['h715','7h15'],['cam','CAM'],['caz','CAZ'],['cav','CAV'],['men','MEN']];
  const A = {}, N = {};
  antes.forEach(r => A[norm(r.nome)] = r); novas.forEach(r => N[norm(r.nome)] = r);
  const difs = []; let iguais = 0;
  Object.keys(Object.assign({}, A, N)).forEach(k => {
    const a = A[k], n = N[k];
    if (!a) { difs.push({nome: n.nome, so: 'partidas', campos: []}); return; }
    if (!n) { difs.push({nome: a.nome, so: 'resumo', campos: []}); return; }
    const cs = campos.filter(c => (+a[c[0]] || 0) !== (+n[c[0]] || 0)).map(c => ({c: c[1], antes: +a[c[0]] || 0, depois: +n[c[0]] || 0}));
    if (cs.length) difs.push({nome: n.nome, so: '', campos: cs}); else iguais++;
  });
  difs.sort((x,y) => y.campos.length - x.campos.length);
  return {temAntes: antes.length > 0, totalAntes: antes.length, totalNovas: novas.length, iguais, difs};
};


/* ── Prêmios: Maestro do ano e melhor da posição ──
   Índice = média de 3 notas (0 a 100, posto percentil entre os elegíveis):
   Só concorre quem disputou ao menos JG.ASSID (50%) das partidas do jogador que mais jogou no ano.
   1) pontos por jogo, comparado na mesma posição; 2) saldo de gols em campo por jogo; 3) % de jogos vencidos com gol ou assistência. */
JG.ASSID = 0.5; // assiduidade mínima: fração das partidas do jogador que mais jogou no ano
JG.premios = function(ano, pct){
  if (pct == null) pct = JG.ASSID;
  const dias = JG.diasDoAno(ano), S = {};
  const total = dias.reduce((a, d) => a + (d.partidas || []).length, 0);
  const get = n => JG.ehConvidado(n) ? {} : S[n] || (S[n] = {nome: n, pj: 0, sal: 0, dec: 0});
  dias.forEach(d => (d.partidas || []).forEach(p => {
    const [sa, sb] = JG.placar(p);
    ['A', 'B'].forEach(t => (p[t] || []).forEach(n => {
      const x = get(n); x.pj++; x.sal += (t === 'A' ? sa - sb : sb - sa);
      if (p.res === t) { const e = (p.ev || {})[n] || {}; if ((+e.g || 0) > 0 || (+e.as || 0) > 0) x.dec++; }
    }));
  }));
  const ag = JG.agregar(dias);
  const ref = Object.values(S).reduce((m, x) => Math.max(m, x.pj), 0); // jogador que mais disputou partidas
  const min = ref ? Math.max(1, Math.ceil(pct * ref - 1e-9)) : 0;
  const fora = Object.values(S).filter(x => x.pj < min).length;
  const all = Object.values(S).filter(x => min > 0 && x.pj >= min).map(x => ({
    nome: x.nome, pos: JG.posDe(x.nome), pj: x.pj,
    ptj: JG.pontos(ag[x.nome]) / x.pj, salj: x.sal / x.pj, dec: x.dec / x.pj * 100
  }));
  const pr = (arr, v) => { let l = 0, e = 0; arr.forEach(a => { if (Math.abs(a - v) < 1e-9) e++; else if (a < v) l++; }); return (l + e / 2) / arr.length * 100; };
  const porPos = {}; all.forEach(x => (porPos[x.pos] = porPos[x.pos] || []).push(x));
  all.forEach(x => {
    const g = porPos[x.pos].length >= 3 ? porPos[x.pos] : all;
    x.fallback = porPos[x.pos].length < 3;
    x.n1 = pr(g.map(y => y.ptj), x.ptj); x.n2 = pr(all.map(y => y.salj), x.salj); x.n3 = pr(all.map(y => y.dec), x.dec);
    x.indice = (x.n1 + x.n2 + x.n3) / 3;
  });
  const ord = (a, b) => b.indice - a.indice || b.ptj - a.ptj || a.nome.localeCompare(b.nome, 'pt-BR');
  all.sort(ord);
  const melhores = {};
  Object.keys(porPos).forEach(p => { if (porPos[p].length >= 5) melhores[p] = porPos[p].slice().sort(ord)[0]; });
  const qtd = {}; Object.keys(porPos).forEach(p => qtd[p] = porPos[p].length);
  return {pct, total, ref, min, fora, lista: all, maestro: all[0] || null, melhores, qtd};
};
})();

/* ══════════════════════════════════════════════════════════════
   JOGOS DO ANO — persistência: cache local + jogos.json no GitHub
   Leitura pública: jogos.json servido pelo GitHub Pages.
   Escrita: API de contents do GitHub com token do próprio usuário
   (guardado só neste aparelho; nunca vai para o código da página).
   ══════════════════════════════════════════════════════════════ */
(function(){
'use strict';
const JG = window.JOGOS, {esc} = JG;

const b64enc = s => { const by = new TextEncoder().encode(s); let bin = ''; const CH = 0x8000;
  for (let i = 0; i < by.length; i += CH) bin += String.fromCharCode.apply(null, by.subarray(i, i + CH)); return btoa(bin); };
const b64dec = s => { const bin = atob(String(s).replace(/\s/g, '')); return new TextDecoder().decode(Uint8Array.from(bin, c => c.charCodeAt(0))); };
const clone = o => JSON.parse(JSON.stringify(o));

JG.cfg = () => { let c = {}; try { c = JSON.parse(localStorage.getItem(JG.KEYS.cfg) || '{}'); } catch (e) {} return Object.assign({}, JG.CFG_PADRAO, c); };
JG.token = () => { try { return localStorage.getItem(JG.KEYS.tok) || ''; } catch (e) { return ''; } };
JG.temPend = () => JG.pend.dias.length > 0 || JG.pend.del.length > 0 || JG.pend.meta;

/* nomes unificados: dados antigos (inclusive os guardados em aparelhos) passam para o nome vigente */
JG.RENOMES = {'Leandro Bittencourt': 'Leandro Miranda', 'Juju': 'Juliano', 'Dudu': 'Eduardo', 'Bruninho': 'Bruninho - Dudu', 'Cláudio': 'Cláudio Pirulito',
  'Gabriel Canuto': 'Gabriel Neves', 'Diogo': 'Diogo Prata', 'Gilson': 'Gilson - Geromel',
  'Davi Friass': 'Davi irmão Marcão', 'Henrique': 'Henrique Vasconcellos', 'Marcão Irmão Moisés': 'Marcão', 'Marcão irmão Moisés': 'Marcão',
  'Mateus Friass': 'Matheus irmão Marcão', 'Moisés Friass': 'Moisés', 'Rapahel Kapazi': 'Raphael Kapazi', 'Rodrigo - Ranufo': 'Rodrigo Uchôa',
  'Sérgio': 'Sérgio Ludmer', 'Zé Pressão': 'Zé Luis', 'Zé Vaqueiro': 'Zé Luis'};
JG.RENOMES_ATE = '2026-12-23'; /* dias lançados depois disso mantêm o nome como foi escrito */
JG.renomear = n => (typeof n === 'string' && JG.RENOMES[n]) || n;
JG.normalizar = function(j){
  const d = JG.vazio(); if (!j || typeof j !== 'object') return d;
  const RN = JG.renomear, RL = l => Array.isArray(l) ? l.map(RN) : l, RO = o => { if (!o || typeof o !== 'object') return o; const r = {}; Object.keys(o).forEach(k => { r[RN(k)] = o[k]; }); return r; };
  if (j.jogadores) j = Object.assign({}, j, {jogadores: RO(j.jogadores)});
  if (j.pagos) { const pg = {}; Object.keys(j.pagos).forEach(a => { pg[a] = RO(j.pagos[a]); }); j = Object.assign({}, j, {pagos: pg}); }
  if (Array.isArray(j.dias)) j = Object.assign({}, j, {dias: j.dias.map(x => (!x || String(x.data) > JG.RENOMES_ATE) ? x : Object.assign({}, x, {
    chegaram: RL(x.chegaram), men: RL(x.men), zmv: RL(x.zmv),
    times: x.times ? Object.keys(x.times).reduce((r, k) => { r[k] = RL(x.times[k]); return r; }, {}) : x.times,
    partidas: (x.partidas || []).map(p => Object.assign({}, p, {A: RL(p.A), B: RL(p.B), zmv: RL(p.zmv), ev: RO(p.ev)}))}))});
  d.versao = 1; d.atualizadoEm = j.atualizadoEm || null; d.senhaHash = j.senhaHash || ''; d.telSalt = typeof j.telSalt === 'string' ? j.telSalt : '';
  d.jogadores = j.jogadores && typeof j.jogadores === 'object' ? j.jogadores : {};
  d.pagos = j.pagos && typeof j.pagos === 'object' ? j.pagos : {};
  d.aplicados = Array.isArray(j.aplicados) ? j.aplicados.map(Number) : [];
  d.dias = (Array.isArray(j.dias) ? j.dias : []).filter(x => x && JG.dataValida(x.data)).map(x => ({
    data: x.data, chegaram: x.chegaram || [], men: x.men || [], chegada: Array.isArray(x.chegada) ? x.chegada.filter(e => e && e.n).map(e => Object.assign({}, e)) : [],
    partidas: (x.partidas || []).map((p, i) => Object.assign({n: p.n || i + 1, tA: /^[A-D]$/.test(p.tA) ? p.tA : 'A', tB: /^[A-D]$/.test(p.tB) ? p.tB : 'B', A: p.A || [], B: p.B || [], res: p.res || '', zmv: (p.zmv || []).slice(), ev: p.ev || {}}, p.fim ? {fim: 1} : {}, p.wo ? {wo: 1} : {}, p.golA ? {golA: String(p.golA)} : {}, p.golB ? {golB: String(p.golB)} : {}, p.nA ? {nA: String(p.nA), nB: String(p.nB || '')} : {}, (p.pen === 'A' || p.pen === 'B') ? {pen: p.pen} : {}, p.id ? {id: String(p.id), c: +p.c || 0} : {}, p.por ? {por: String(p.por).slice(0, 40)} : {}, p.ed ? {ed: String(p.ed).slice(0, 40)} : {})),
    _times: x.times, _torneio: x.torneio,
    _zmvDia: x.zmv || []
  , ...(x.sync ? {sync: x.sync} : {})})).map(x => { // formato antigo (ZMV por dia) passa para a 1ª partida
    if (x._zmvDia.length && x.partidas.length) x.partidas[0].zmv = [...new Set(x.partidas[0].zmv.concat(x._zmvDia))];
    delete x._zmvDia;
    const tm = {}; ['A', 'B', 'C', 'D'].forEach(l => { const a = x._times && Array.isArray(x._times[l]) ? x._times[l] : []; if (a.length) tm[l] = a.slice(); });
    delete x._times; if (Object.keys(tm).length) x.times = tm;
    if (x._torneio && typeof x._torneio === 'object') x.torneio = {nome: String(x._torneio.nome || 'Torneio'), nomes: Object.assign({}, x._torneio.nomes), gols: Object.assign({}, x._torneio.gols), desp: (x._torneio.desp || []).slice(), ...(x._torneio.por ? {por: String(x._torneio.por).slice(0, 40)} : {})};
    delete x._torneio;
    return x;
  }).sort((a, b) => a.data < b.data ? -1 : 1);
  return d;
};

JG.serializar = d => {
  const topo = {versao: 1, atualizadoEm: d.atualizadoEm, senhaHash: d.senhaHash || '', telSalt: d.telSalt || '', jogadores: d.jogadores, pagos: d.pagos, aplicados: d.aplicados};
  const t = JSON.stringify(topo); // remove a chave final e acrescenta uma linha por dia
  return t.slice(0, -1) + ',"dias":[\n' + d.dias.map(x => JSON.stringify(x)).join(',\n') + '\n]}\n';
};

/* ── cache local ── */
JG.salvarCache = function(){
  try { localStorage.setItem(JG.KEYS.cache, JSON.stringify({dados: JG.dados, pend: JG.pend})); } catch (e) {}
};
JG.carregarCache = function(){
  try {
    const c = JSON.parse(localStorage.getItem(JG.KEYS.cache) || 'null');
    if (c && c.dados) { JG.dados = JG.normalizar(c.dados); JG.pend = Object.assign({dias: [], del: [], meta: false}, c.pend || {}); JG.fonte = 'cache'; }
  } catch (e) {}
};

/* ── marcações de alteração pendente ── */
JG.marcarDia = dt => { if (!JG.pend.dias.includes(dt)) JG.pend.dias.push(dt); JG.pend.del = JG.pend.del.filter(x => x !== dt); };
JG.marcarDel = dt => { if (!JG.pend.del.includes(dt)) JG.pend.del.push(dt); JG.pend.dias = JG.pend.dias.filter(x => x !== dt); };
JG.marcarMeta = () => { JG.pend.meta = true; };

// aplica as pendências locais por cima de uma versão remota
JG.aplicarPend = function(remoto){
  const m = JG.normalizar(clone(remoto)), loc = JG.dados;
  const tira = dt => { m.dias = m.dias.filter(x => x.data !== dt); };
  JG.pend.dias.forEach(dt => { const d = loc.dias.find(x => x.data === dt); tira(dt); if (d) m.dias.push(clone(d)); });
  JG.pend.del.forEach(tira);
  if (JG.pend.meta) {
    m.jogadores = Object.assign({}, m.jogadores, loc.jogadores);
    Object.keys(loc.pagos).forEach(a => { m.pagos[a] = Object.assign({}, m.pagos[a] || {}, loc.pagos[a]); });
    m.aplicados = loc.aplicados.slice();
    if (loc.senhaHash) m.senhaHash = loc.senhaHash;
    if (loc.telSalt) m.telSalt = loc.telSalt;
  }
  m.dias.sort((a, b) => a.data < b.data ? -1 : 1);
  return m;
};

/* ── leitura pública (GitHub Pages) ── */
JG.buscarRemoto = async function(){
  try {
    const cfg = JG.cfg();
    const url = cfg.path + (cfg.path.includes('?') ? '&' : '?') + 'v=' + Date.now();
    const r = await fetch(url, {cache: 'no-store'});
    if (!r.ok) throw new Error('HTTP ' + r.status);
    const remoto = JG.normalizar(await r.json());
    JG.dados = JG.temPend() ? JG.aplicarPend(remoto) : remoto;
    JG.fonte = 'github'; JG.salvarCache(); return true;
  } catch (e) { if (JG.fonte !== 'cache') JG.fonte = 'nenhuma'; return false; }
};

/* ── escrita (API do GitHub) ── */
async function erroGH(res){
  let msg = ''; try { msg = (await res.json()).message || ''; } catch (e) {}
  if (res.status === 401) return 'Token inválido ou expirado. Gere um novo e reconecte.';
  if (res.status === 403 || res.status === 404) return 'Sem permissão neste repositório. O token precisa de "Contents: Read and write" no repositório correto.';
  return 'GitHub respondeu ' + res.status + (msg ? ': ' + msg : '');
}
const hdrs = (tok, raw) => ({Authorization: 'Bearer ' + tok, Accept: raw ? 'application/vnd.github.raw+json' : 'application/vnd.github+json', 'X-GitHub-Api-Version': '2022-11-28'});
const urlC = cfg => 'https://api.github.com/repos/' + cfg.owner + '/' + cfg.repo + '/contents/' + cfg.path.split('/').map(encodeURIComponent).join('/');

async function ghGet(cfg, tok){
  const u = urlC(cfg) + '?ref=' + encodeURIComponent(cfg.branch);
  const r = await fetch(u, {headers: hdrs(tok), cache: 'no-store'});
  if (r.status === 404) return {sha: null, dados: null};
  if (!r.ok) throw new Error(await erroGH(r));
  const j = await r.json(); let txt;
  if (j.content && j.encoding === 'base64') txt = b64dec(j.content);
  else { const r2 = await fetch(u, {headers: hdrs(tok, true), cache: 'no-store'}); if (!r2.ok) throw new Error(await erroGH(r2)); txt = await r2.text(); }
  return {sha: j.sha, dados: JSON.parse(txt)};
}

JG.testarConexao = async function(cfg, tok){
  const r = await fetch('https://api.github.com/repos/' + cfg.owner + '/' + cfg.repo, {headers: hdrs(tok), cache: 'no-store'});
  if (!r.ok) throw new Error(await erroGH(r));
  const j = await r.json();
  return {nome: j.full_name, privado: !!j.private, push: !(j.permissions && j.permissions.push === false)};
};

JG.setSync = function(estado, msg){ JG.sync = {estado, msg: msg || ''}; if (JG.atualizarStatus) JG.atualizarStatus(); };

JG.sincronizar = async function(msg){
  const tok = JG.token(), cfg = JG.cfg();
  if (!tok) { JG.setSync('local', 'Salvo só neste aparelho. Conecte o GitHub para publicar.'); return {ok: false, motivo: 'sem-token'}; }
  if (!JG.temPend()) { JG.setSync('ok', 'Tudo sincronizado.'); return {ok: true, nada: true}; }
  JG.setSync('enviando', 'Enviando ao GitHub…');
  try {
    for (let t = 0; t < 4; t++) {
      const {sha, dados} = await ghGet(cfg, tok);
      const m = JG.aplicarPend(dados || JG.vazio());
      m.atualizadoEm = new Date().toISOString();
      const body = {message: msg || 'Jogos: atualização pelo dashboard', content: b64enc(JG.serializar(m)), branch: cfg.branch};
      if (sha) body.sha = sha;
      const res = await fetch(urlC(cfg), {method: 'PUT', headers: Object.assign({'Content-Type': 'application/json'}, hdrs(tok)), body: JSON.stringify(body)});
      if (res.ok) {
        JG.dados = m; JG.pend = {dias: [], del: [], meta: false}; JG.fonte = 'github'; JG.salvarCache();
        JG.setSync('ok', 'Publicado no GitHub.'); return {ok: true};
      }
      if (res.status === 409 || res.status === 422) continue; // alguém gravou antes: busca de novo e refaz
      throw new Error(await erroGH(res));
    }
    throw new Error('Não consegui gravar após 4 tentativas: o arquivo mudou várias vezes. Tente de novo.');
  } catch (e) {
    let m = e.message || String(e);
    if (e instanceof TypeError || /failed to fetch|networkerror|load failed/i.test(m)) m = 'Sem conexão com o GitHub. O lançamento ficou salvo neste aparelho e será enviado quando houver internet (toque em "Enviar agora").';
    JG.setSync('erro', m); return {ok: false, motivo: 'erro', msg: m};
  }
};

// grava localmente, atualiza o dashboard e tenta publicar
JG.persistir = async function(msg){
  JG.dados.atualizadoEm = new Date().toISOString();
  JG.salvarCache();
  JG.reaplicar();
  return JG.sincronizar(msg);
};

JG.reaplicar = function(){
  try { if (typeof init === 'function' && typeof rawData !== 'undefined') init(); } catch (e) { console.warn('reaplicar:', e); }
  if (JG.render) JG.render();
};

})();

/* ══════════════════════════════════════════════════════════════
   JOGOS DO ANO — aba: botões por ano, resumo, períodos e partidas
   ══════════════════════════════════════════════════════════════ */
(function(){
'use strict';
const JG = window.JOGOS, {$, esc, nf, fmtData, diaSemana, MES3, MESES} = JG;
JG.ACTS = {}; JG.CHG = {};

document.addEventListener('click', e => { const b = e.target.closest('[data-jg]'); if (b && JG.ACTS[b.dataset.jg]) { if (b.tagName !== 'INPUT') e.preventDefault(); JG.ACTS[b.dataset.jg](b.dataset, b, e); } });
document.addEventListener('change', e => { const n = e.target && e.target.dataset && e.target.dataset.jgch; if (n && JG.CHG[n]) JG.CHG[n](e.target.value, e.target); });
document.addEventListener('input', e => { const n = e.target && e.target.dataset && e.target.dataset.jgin; if (n && JG.CHG[n]) JG.CHG[n](e.target.value, e.target); });

/* ── Períodos e métricas ── */
const PERS = {
  mes: {nome: 'Mensal', n: 12, lab: i => MES3[i] + '/' + JG.ano, idx: m => m},
  bim: {nome: 'Bimestral', n: 6, lab: i => MES3[2*i] + '–' + MES3[2*i+1] + '/' + JG.ano, idx: m => m >> 1},
  tri: {nome: 'Trimestral', n: 4, lab: i => (i+1) + 'º tri/' + JG.ano, idx: m => Math.floor(m / 3)},
  sem: {nome: 'Semestral', n: 2, lab: i => (i+1) + 'º sem/' + JG.ano, idx: m => m >= 6 ? 1 : 0}
};
const sum = (o, k) => Object.values(o).reduce((s, x) => s + (x[k] || 0), 0);
const MET = {
  aprov: {nome: 'Aproveitamento (%)', fn: x => x.pj ? JG.aprov(x) : null, fmt: v => nf(v, 1) + '%', melhor: 'max'},
  ptj:   {nome: 'Pontos por jogo', fn: x => x.pj ? JG.pontos(x) / x.pj : null, fmt: v => nf(v, 2), melhor: 'max'},
  pts:   {nome: 'Pontos', fn: x => (x.pj || x.h715 || x.men) ? JG.pontos(x) : null, fmt: v => nf(v, 0), melhor: 'max'},
  gpj:   {nome: 'Gols por jogo', fn: x => x.pj ? x.g / x.pj : null, fmt: v => nf(v, 2), melhor: 'max'},
  gaspj: {nome: 'G+AS por jogo', fn: x => x.pj ? (x.g + x.as) / x.pj : null, fmt: v => nf(v, 2), melhor: 'max'},
  pres:  {nome: 'Presença antes das 7h15 (%)', fn: x => x.dias ? x.h715 / x.dias * 100 : null, fmt: v => nf(v, 0) + '%', melhor: 'max'},
  disc:  {nome: 'Cartões por jogo', fn: x => x.pj ? (x.cam + x.caz + x.cav) / x.pj : null, fmt: v => nf(v, 2), melhor: 'min'}
};
JG.MET = MET; JG.PERS = PERS;

JG.porPeriodo = function(ano, per){
  const P = PERS[per], dias = JG.diasDoAno(ano), blocos = {};
  dias.forEach(d => { const i = P.idx(+d.data.slice(5, 7) - 1); (blocos[i] = blocos[i] || []).push(d); });
  const ids = Object.keys(blocos).map(Number).sort((a, b) => a - b);
  const jog = {}, grupo = {};
  ids.forEach(i => {
    const A = JG.agregar(blocos[i]);
    Object.keys(A).forEach(n => { (jog[n] = jog[n] || {})[i] = A[n]; });
    const g = {pj: 0, v: 0, e: 0, d: 0, g: 0, as: 0, cam: 0, caz: 0, cav: 0, h715: 0, zmv: 0, men: 0, menp: 0, dias: 0};
    Object.keys(g).forEach(k => g[k] = sum(A, k)); grupo[i] = g;
  });
  return {ids, labels: ids.map(i => P.lab(i)), jog, grupo, nDias: dias.length};
};

// melhor/pior período de uma série (usa só períodos com amostra mínima, se houver)
function extremos(serie, met){
  const ok = serie.filter(s => s.v != null && s.pj >= JG.MIN_JOGOS), base = ok.length ? ok : serie.filter(s => s.v != null);
  if (!base.length) return {};
  const melhor = MET[met].melhor === 'min' ? (a, b) => a.v < b.v : (a, b) => a.v > b.v;
  let best = base[0], worst = base[0];
  base.forEach(s => { if (melhor(s, best)) best = s; if (melhor(worst, s)) worst = s; });
  return {best, worst, amostraOk: ok.length > 0};
}

/* ── Topo: status, barra de admin, botões de ano ── */
JG.atualizarStatus = function(){
  const el = $('jgStatus'); if (!el) return;
  const s = JG.sync || {}; let txt = '', cls = '';
  const quant = JG.pend.dias.length + JG.pend.del.length + (JG.pend.meta ? 1 : 0);
  if (s.estado === 'enviando') { txt = '⏳ Enviando ao ' + JG.TXT.alvo + '…'; cls = 'warn'; }
  else if (s.estado === 'erro') { txt = '⚠️ ' + s.msg; cls = 'err'; }
  else if (s.estado === 'aviso') { txt = '⚠️ ' + s.msg; cls = 'warn'; }
  else if (quant) { txt = '⏳ ' + quant + ' alteração(ões) só neste aparelho' + (JG.token() ? '' : ' · ' + JG.TXT.conecteCurto); cls = 'warn'; }
  else if (JG.fonte === 'github' || JG.fonte === 'nuvem') { txt = '✅ Dados do ' + (JG.fonte === 'nuvem' ? 'banco' : 'GitHub') + (JG.dados.atualizadoEm ? ' · ' + new Date(JG.dados.atualizadoEm).toLocaleString('pt-BR', {dateStyle: 'short', timeStyle: 'short'}) : ''); cls = 'ok'; }
  else if (JG.fonte === 'cache') { txt = 'Dados guardados neste aparelho'; }
  else { txt = 'Nenhuma partida publicada ainda'; }
  el.className = 'jg-status ' + cls; el.textContent = txt;
  const bs = $('jgBtnSync'); if (bs) bs.style.display = (quant && JG.token()) ? '' : 'none';
};

JG.render = function(){
  if (JG.atualizarFotos) JG.atualizarFotos();
  const root = $('jgConteudo'); if (!root) return;
  const anos = JG.anosAba();
  if (!JG.anoManual || !anos.includes(JG.ano)) JG.ano = JG.anoPadrao(); // enquanto ninguém escolheu um ano, o padrão é recalculado (os dados podem ainda não ter chegado)
  document.body.classList.toggle('jg-admin-on', !!JG.admin);
  JG.atualizarStatus();
  $('jgAnos').innerHTML = anos.map(a => '<button class="jg-ano' + (a === JG.ano ? ' on' : '') + '" data-jg="ano" data-a="' + a + '">' + a + '</button>').join('');
  if (!JG.ano) {
    root.innerHTML = '<div class="jg-vazio">Nenhuma partida registrada ainda.<span class="jg-adm"> Toque no botão da sua conta, no topo, e use <b>Lançar partidas do dia</b> ou <b>Importar Excel</b> para começar.</span></div>';
    return;
  }
  if (!JG.diasDoAno(JG.ano).length) {
    root.innerHTML = blocoTorneios(JG.ano) + '<div class="jg-vazio">Temporada ' + JG.ano + ' ainda sem partidas.<span class="jg-adm"> Toque no botão da sua conta, no topo, e use <b>Lançar partidas do dia</b> para começar. Antes do primeiro jogo, ajuste a situação dos jogadores em <b>Jogadores</b> (ano ' + JG.ano + '). O ano já aparece no dashboard e entra nos rankings assim que o primeiro dia for salvo.</span></div>';
    return;
  }
  root.innerHTML = resumoAno(JG.ano) + blocoAplicacao(JG.ano) + blocoTorneios(JG.ano) + listaPartidas(JG.ano) + blocoPeriodos(JG.ano);
  desenharGrafico();
};

const nomeT = (d, l) => (d.torneio && d.torneio.nomes && String(d.torneio.nomes[l] || '').trim()) || 'Time ' + l;
const timesDe = d => ['A', 'B', 'C', 'D'].filter(l => d.times && (d.times[l] || []).length);
/* Fair Play do torneio, por jogador e por partida (regulamento): amarelo 1, azul 2, vermelho indireto 3, vermelho direto 5 (amarelo + direto = 5). */
const penDisc = e => (+e.cvi > 0 ? 3 : (+e.cav > 0 ? 5 : (+e.cam || 0))) + 2 * (+e.caz || 0);
const chaveEmpate = t => [t.pts, t.gp - t.gc, t.gp, t.fp].join('|');
/* empate total na linha de corte da final (2º e 3º): decide-se nos pênaltis, informado em torneio.desp */
function empateCorte(d){
  const C = classificacao(d);
  if (C.length < 3 || paresFaltando(d).length || chaveEmpate(C[1]) !== chaveEmpate(C[2])) return null;
  const grupo = C.filter(t => chaveEmpate(t) === chaveEmpate(C[1])).map(t => t.l), vagas = 2 - C.findIndex(t => t.l === grupo[0]);
  const desp = (d.torneio && d.torneio.desp) || [];
  return {grupo, vagas, resolvido: desp.slice(0, vagas).filter(l => grupo.includes(l)).length === vagas};
}
const REGRAS = [
  ['Disputa', ['Pontos corridos, com 4 equipes que se enfrentam uma única vez, em confrontos definidos previamente por sorteio.', 'Vitória 3 pontos, empate 1 ponto, derrota 0.', 'As duas equipes melhor classificadas disputam a final, em jogo único. A vencedora é a campeã.']],
  ['Critérios de desempate, na ordem', ['1. Pontos obtidos.', '2. Saldo de gols.', '3. Gols marcados.', '4. Fair Play: cartão amarelo menos 1 ponto; azul menos 2; vermelho indireto (segundo amarelo) menos 3; vermelho direto menos 5; amarelo + vermelho direto menos 5.', '5. Disputa de pênaltis.']],
  ['Outras regras', ['Jogos de 15 minutos, com intervalo de 5 minutos entre eles.', '8 jogadores em cada equipe: 7 na linha e 1 goleiro.', 'Substituições à vontade, com anuência do árbitro.', 'Goleiros definidos por sorteio antes dos jogos.', 'Tiro inicial definido por sorteio antes dos jogos.', 'Cada time tem um capitão responsável por montar o time.', 'Mínimo de 5 jogadores por time no horário marcado, ou WO = 1×0.', 'Final será decidida por pênaltis.']]
];
const legendaRegras = () => '<details class="jg-regras" style="margin:.5rem 0;text-align:left;font-size:.75rem"><summary style="cursor:pointer;list-style:none;display:flex;align-items:center;gap:6px"><span style="display:inline-flex;align-items:center;justify-content:center;width:20px;height:20px;border-radius:50%;border:1px solid currentColor;font-weight:800">!</span><b>Regras e desempates</b></summary><div class="jg-dica" style="margin-top:.4rem">Na tabela: P pontos, J jogos, V vitórias, E empates, D derrotas, SG saldo de gols, GP gols marcados, FP Fair Play.</div>' +
  REGRAS.map(([tit, itens]) => '<div style="margin-top:.5rem"><b>' + tit + '</b>' + itens.map(i => '<div class="jg-dica" style="margin-top:.15rem">' + i + '</div>').join('') + '</div>').join('') + '</details>';
function classificacao(d){
  const T = {}; timesDe(d).forEach(l => { T[l] = {l, pts: 0, j: 0, v: 0, e: 0, d: 0, gp: 0, gc: 0, fp: 0}; });
  (d.partidas || []).forEach(p => {
    const a = T[p.tA], b = T[p.tB]; if (p.fim || !a || !b || !p.res) return;
    [['A', a], ['B', b]].forEach(([lado, t]) => (p[lado] || []).forEach(n => { t.fp += penDisc((p.ev || {})[n] || {}); }));
    const [ga, gb] = JG.placar(p); a.j++; b.j++; a.gp += ga; a.gc += gb; b.gp += gb; b.gc += ga;
    if (p.res === 'E') { a.e++; b.e++; a.pts++; b.pts++; } else { const w = p.res === 'A' ? a : b, q = w === a ? b : a; w.v++; w.pts += 3; q.d++; }
  });
  const desp = (d.torneio && d.torneio.desp) || [], pos = l => { const i = desp.indexOf(l); return i < 0 ? 9 : i; };
  return Object.values(T).sort((x, y) => y.pts - x.pts || (y.gp - y.gc) - (x.gp - x.gc) || y.gp - x.gp || x.fp - y.fp || pos(x.l) - pos(y.l) || x.l.localeCompare(y.l));
}
function paresFaltando(d){
  const L = timesDe(d), o = [];
  L.forEach((a, i) => L.slice(i + 1).forEach(b => { if (!(d.partidas || []).some(p => !p.fim && ((p.tA === a && p.tB === b) || (p.tA === b && p.tB === a)))) o.push([a, b]); }));
  return o;
}
function campeao(d){
  const f = (d.partidas || []).find(p => p.fim); if (!f) return '';
  const w = f.res === 'E' ? f.pen : f.res; return w === 'A' ? nomeT(d, f.tA) : w === 'B' ? nomeT(d, f.tB) : '';
}
function tabelaTorneio(d){
  const C = classificacao(d); if (!C.length) return '';
  return '<table class="jg-cls" style="width:100%;border-collapse:collapse;font-size:.8rem;text-align:center"><tr><th style="text-align:left">Time</th><th>P</th><th>J</th><th>V</th><th>E</th><th>D</th><th>SG</th><th>GP</th><th>FP</th></tr>' +
    C.map((t, i) => '<tr style="border-top:1px solid var(--border)"><td style="text-align:left;padding:4px 0">' + (i + 1) + 'º ' + esc(nomeT(d, t.l)) + '</td><td><b>' + t.pts + '</b></td><td>' + t.j + '</td><td>' + t.v + '</td><td>' + t.e + '</td><td>' + t.d + '</td><td>' + (t.gp - t.gc) + '</td><td>' + t.gp + '</td><td>' + (t.fp ? '-' + t.fp : '0') + '</td></tr>').join('') + '</table>' + legendaRegras();
}
/* Destaques calculados só com os jogos do torneio (fase de pontos e final). Sem presença 7h15: o peso de 10% dela sai do IEG, redistribuído. */
/* Seleção do torneio no mesmo campo da aba Seleção. O desenho é copiado de lá, com ids próprios para não colidir. */
let campoSeq = 0;
function campoSelecao(ordem, posT){
  const orig = document.querySelector('.campo-wrapper > svg'), n = ++campoSeq;
  const svg = orig ? orig.outerHTML.replace(/\bid="([^"]+)"/g, 'id="$1-t' + n + '"').replace(/url\(#([^)"']+)\)/g, 'url(#$1-t' + n + ')').replace(/href="#([^"]+)"/g, 'href="#$1-t' + n + '"') : '';
  const por = ps => ordem.filter(x => ps.includes(posT(x)));
  const ata = por(['ATA']), mei = por(['MEI']), def = por(['ZAG', 'ALA']), gol = por(['GOL']);
  const carta = (x, cls, vaga, num, left, top) => {
    const ini = '<div class="jcard ' + cls + '" style="left:' + left + '%;top:' + top + '%">';
    if (!x) return ini + '<div class="jcard-avatar" style="opacity:.35;background:#334155">?</div><div class="jcard-pos" style="opacity:.6">' + vaga + '</div></div>';
    const stat = cls === 'ata' ? x.g + 'G · ' + x.as + 'AS' : cls === 'gol' ? x.pj + ' jogos' : cls === 'meia' ? Math.round(x.aprov) + '% aprov.' : 'ZMV ' + x.zmv + ' · ' + Math.round(x.aprov) + '%';
    const curto = x.nome.replace(/^Goleiro\s*-?\s*/i, '');
    return ini + '<div class="jcard-avatar">' + esc(curto.split(' ')[0].substring(0, 8)) + '<div class="jcard-num">' + num + '</div></div><div class="jcard-nome">' + esc(curto) + '</div><div class="jcard-pos">' + esc(posT(x)) + ' · IEG ' + x.ieg + '</div><div class="jcard-stat">' + stat + '</div></div>';
  };
  return '<div class="jg-campo" style="margin-top:.6rem;text-align:center"><b>⭐ Seleção do torneio</b><div class="campo-wrapper" style="margin:.5rem auto 0">' + svg + '<div class="campo-overlay">' +
    carta(gol[0], 'gol', 'GOL', 1, 50, 7) +
    carta(def[1], 'zag', 'ZAG/ALA', 4, 17, 30) + carta(def[0], 'zag', 'ZAG/ALA', 3, 50, 30) + carta(def[2], 'zag', 'ZAG/ALA', 5, 83, 30) +
    carta(mei[0], 'meia', 'MEI', 6, 28, 51) + carta(mei[1], 'meia', 'MEI', 7, 72, 51) +
    carta(ata[0], 'ata', 'ATA', 1, 32, 71) + carta(ata[1], 'ata', 'ATA', 2, 68, 71) +
    '</div></div></div>';
}
function destaquesTorneio(d){
  const A = Object.values(JG.agregar([d])).filter(x => x.pj > 0).map(x => Object.assign(x, {pts: JG.pontos(x), gas: x.g + x.as, pen: x.cam + 2*x.caz + 3*x.cav, aprov: (4*x.v + 2*x.e + x.d) / (x.pj*4) * 100, gpp: x.g / x.pj}));
  if (!(d.partidas || []).length || !A.length) return '';
  const mx = k => Math.max(...A.map(x => x[k])), div = v => v > 0 ? v : 1;
  const mPts = div(mx('pts')), mGas = div(mx('gas')), mZmv = div(mx('zmv')), mPen = div(mx('pen'));
  A.forEach(x => { x.ieg = Math.round((x.pts/mPts*.3 + x.gas/mGas*.2 + x.aprov/100*.2 + x.zmv/mZmv*.1 + (1 - x.pen/mPen)*.1) / .9 * 100); });
  const assiduos = A.filter(x => x.pj >= mx('pj') / 2);
  const noGol = {}; (d.partidas || []).forEach(p => [p.golA, p.golB].forEach(n => { if (n) noGol[n] = (noGol[n] || 0) + 1; }));
  const posT = x => (noGol[x.nome] || 0) * 2 >= x.pj ? 'GOL' : JG.posDe(x.nome);
  const posTag = x => ' <span class="jg-dica" style="font-weight:600">' + esc(posT(x)) + '</span>';
  const nomes = L => L.length > 3 ? L.length + ' empatados' : L.map(x => esc(x.nome) + posTag(x)).join(', ');
  /* Seleção do torneio: mesma formação da Seleção do Ano (2 ATA, 2 MEI, 3 ZAG/ALA, 1 GOL), pelo IEG do torneio. */
  const ordem = A.slice().sort((x, y) => y.ieg - x.ieg || y.pts - x.pts || y.gas - x.gas || y.zmv - x.zmv || x.pen - y.pen || x.nome.localeCompare(y.nome));
  const selecao = campoSelecao(ordem, posT);
  const item = (icone, rotulo, base, k, fmt) => {
    const m = Math.max(...base.map(x => x[k]));
    return '<div style="border:1px solid var(--border);border-radius:10px;padding:8px"><div class="jg-dica">' + icone + ' ' + rotulo + '</div><b>' + (m > 0 ? nomes(base.filter(x => x[k] === m)) : '—') + '</b><div class="jg-dica">' + (m > 0 ? fmt(m) : 'sem registro') + '</div></div>';
  };
  A.forEach(x => { x.fp = (d.partidas || []).reduce((s, p) => s + ((p.A || []).concat(p.B || []).includes(x.nome) ? penDisc((p.ev || {})[x.nome] || {}) : 0), 0); });
  const limpos = A.filter(x => !x.fp);
  const fair = '<div style="border:1px solid var(--border);border-radius:10px;padding:8px"><div class="jg-dica">🤝 Fair Play</div><b>' + (limpos.length ? nomes(limpos) : nomes(A.filter(x => x.fp === Math.min(...A.map(y => y.fp))))) + '</b><div class="jg-dica">' + (limpos.length ? 'sem cartão' : '-' + Math.min(...A.map(y => y.fp)) + ' pts') + '</div></div>';
  const br = (v, c) => v.toFixed(c).replace('.', ',');
  let h = '<style>.jg-campo .jcard .jcard-avatar{width:54px;height:54px}.jg-campo .jcard.meia .jcard-avatar{width:62px;height:62px}.jg-campo .jcard.ata .jcard-avatar,.jg-campo .jcard.gol .jcard-avatar{width:66px;height:66px}@media(max-width:600px){.jg-campo .jcard .jcard-avatar{width:44px;height:44px}.jg-campo .jcard.meia .jcard-avatar{width:50px;height:50px}.jg-campo .jcard.ata .jcard-avatar,.jg-campo .jcard.gol .jcard-avatar{width:54px;height:54px}}.jg-dest th,.jg-dest td{padding-left:2px!important;padding-right:2px!important;letter-spacing:0!important}</style><details class="jg-dest" style="margin:.5rem 0"><summary class="jg-btn" style="display:flex;align-items:center;justify-content:center;width:100%;box-sizing:border-box;cursor:pointer;list-style:none">📊 Destaques do torneio</summary><div style="display:grid;grid-template-columns:1fr 1fr;gap:6px;margin-top:.5rem">';
  h += item('🏆', 'Líder', A, 'pts', v => v + ' pts') + item('⚽', 'Artilheiro', A, 'g', v => v + ' gol(s)') + item('🎯', 'Assistências', A, 'as', v => v + ' assist.') +
    item('🔥', 'Melhor G+AS', A, 'gas', v => v + ' partic.') + item('🛡️', 'Melhor ZMV', A, 'zmv', v => v + ' jogo(s)') + item('📈', 'Aproveitamento', assiduos, 'aprov', v => br(v, 1) + '%') +
    item('⭐', 'Gols/jogo', assiduos, 'gpp', v => br(v, 2) + '/j') + fair + item('🎖️', 'MVP / IEG', A, 'ieg', v => 'IEG ' + v);
  h += '</div>' + selecao + '<div style="overflow-x:auto;margin-top:.5rem"><table class="jg-cls" style="width:100%;border-collapse:collapse;font-size:.75rem;text-align:center"><tr><th style="text-align:left">Jogador</th><th>J</th><th>Pts</th><th>G</th><th>A</th><th>ZMV</th><th>CT</th><th>IEG</th></tr>' +
    A.slice().sort((x, y) => y.ieg - x.ieg || y.pts - x.pts || x.nome.localeCompare(y.nome)).map(x => '<tr style="border-top:1px solid var(--border)"><td style="text-align:left;padding:4px 6px 4px 0">' + esc(x.nome) + posTag(x) + '</td><td>' + x.pj + '</td><td>' + x.pts + '</td><td>' + x.g + '</td><td>' + x.as + '</td><td>' + x.zmv + '</td><td>' + (x.cam + x.caz + x.cav) + '</td><td><b>' + x.ieg + '</b></td></tr>').join('') + '</table></div>';
  return h + '<div class="jg-dica">Só os jogos deste torneio. CT = cartões. Aproveitamento e gols/jogo consideram quem jogou ao menos metade do máximo de partidas. IEG sem o item presença.</div></details>';
}
function blocoTorneios(ano){
  const ts = JG.diasDoAno(ano).filter(d => d.torneio).slice().reverse();
  let h = '<div class="jg-sec' + (ts.length ? '' : ' jg-adm') + '"><div class="jg-sec-h"><b>🏆 Torneios de ' + ano + '</b><button class="jg-btn jg-pri jg-adm" data-jg="novoTorneio">＋ Novo torneio</button></div>';
  ts.forEach(d => {
    const c = campeao(d);
    h += '<div class="jg-dia"><div class="jg-dia-h"><b>' + esc(d.torneio.nome) + '</b><span class="jg-dica">' + fmtData(d.data) + (c ? ' · Campeão: ' + esc(c) : ' · em andamento') + '</span><span class="jg-adm jg-acoes"><button class="jg-mini" data-jg="editarDia" data-d="' + d.data + '">Abrir</button></span></div>' + JG.obsTor(d.torneio) + tabelaTorneio(d) + destaquesTorneio(d) + '</div>';
  });
  return h + '</div>';
}
JG.obsPor = p => (p && (p.por || p.ed)) ? '<div class="jg-dica jg-obs">📝 Obs.: ' + [p.por ? 'lançada por ' + esc(p.por) : '', p.ed ? 'alterada por ' + esc(p.ed) : ''].filter(Boolean).join(' · ') + '</div>' : '';
JG.obsTor = t => (t && t.por) ? '<div class="jg-dica jg-obs">📝 Obs.: torneio lançado por ' + esc(t.por) + '</div>' : '';
JG.T = {nomeT, timesDe, classificacao, paresFaltando, campeao, tabelaTorneio, destaquesTorneio, empateCorte};
function resumoAno(ano){
  const dias = JG.diasDoAno(ano), P = JG.agregar(dias);
  const partidas = dias.reduce((s, d) => s + (d.partidas || []).length, 0);
  const t = k => sum(P, k);
  const cards = [
    ['Dias de jogo', dias.length], ['Partidas', partidas], ['Jogadores', Object.keys(P).length],
    ['Gols', t('g')], ['Assistências', t('as')],
    ['Cartões', '🟨 ' + t('cam') + ' · 🟦 ' + t('caz') + ' · 🟥 ' + t('cav')]
  ];
  return '<div class="jg-cards">' + cards.map(c => '<div class="jg-card"><div class="jg-card-v">' + esc(c[1]) + '</div><div class="jg-card-l">' + esc(c[0]) + '</div></div>').join('') + '</div>';
}

function blocoAplicacao(ano){
  const temBase = !!JG.baseSnap[ano] || (typeof rawData !== 'undefined' && rawData.some(r => !r._jg && +r.ano === +ano));
  const ap = JG.anoAplicado(ano);
  let txt, cls = '';
  if (!temBase) { txt = '🆕 Ano sem resumo anterior: os números do dashboard vêm direto das partidas.'; cls = 'ok'; }
  else if (ap) { txt = '✅ Os números de ' + ano + ' no dashboard são calculados a partir das partidas.'; cls = 'ok'; }
  else { txt = '⏳ O dashboard ainda mostra o resumo anterior de ' + ano + '. Confira as diferenças e aplique para trocar.'; cls = 'warn'; }
  const btn = temBase ? '<button class="jg-btn jg-adm" data-jg="conferir" data-a="' + ano + '">Conferir e ' + (ap ? 'rever' : 'aplicar') + '</button>' : '';
  return '<div class="jg-aviso ' + cls + '"><span>' + txt + '</span>' + btn + '</div>';
}

/* ── Períodos ── */
function blocoPeriodos(ano){
  const dados = JG.porPeriodo(ano, JG.per), M = MET[JG.met];
  const optP = Object.keys(PERS).map(k => '<option value="' + k + '"' + (k === JG.per ? ' selected' : '') + '>' + PERS[k].nome + '</option>').join('');
  const optM = Object.keys(MET).map(k => '<option value="' + k + '"' + (k === JG.met ? ' selected' : '') + '>' + MET[k].nome + '</option>').join('');
  const nomes = Object.keys(dados.jog).filter(n => Object.values(dados.jog[n]).some(x => x.pj > 0)).sort((a, b) => a.localeCompare(b, 'pt-BR'));
  const optJ = '<option value="">Todos os jogadores</option>' + nomes.map(n => '<option' + (n === JG.jog ? ' selected' : '') + '>' + esc(n) + '</option>').join('');
  let h = '<div class="jg-sec"><div class="jg-sec-h"><b>📈 Evolução por período</b><span class="jg-dica">Em que época do ano cada jogador rende mais</span></div>';
  h += '<div class="jg-ctrl"><select data-jgch="per">' + optP + '</select><select data-jgch="met">' + optM + '</select><select data-jgch="jog">' + optJ + '</select></div>';
  if (!dados.ids.length) return h + '<div class="jg-vazio">Sem partidas neste ano.</div></div>';
  const serieG = dados.ids.map(i => ({v: M.fn(dados.grupo[i]), pj: dados.grupo[i].pj, i}));
  const ex = extremos(serieG, JG.met);
  if (ex.best) h += '<div class="jg-insight">Melhor período do grupo em <b>' + esc(M.nome.toLowerCase()) + '</b>: <b>' + esc(PERS[JG.per].lab(ex.best.i)) + '</b> (' + M.fmt(ex.best.v) + '). Pior: <b>' + esc(PERS[JG.per].lab(ex.worst.i)) + '</b> (' + M.fmt(ex.worst.v) + ').' + (ex.amostraOk ? '' : ' <i>Poucos jogos por período: leitura com cautela.</i>') + '</div>';
  h += '<div class="jg-chart"><canvas id="jgChartPer"></canvas></div>';
  if (JG.jog && dados.jog[JG.jog]) h += tabelaJogador(dados, JG.jog);
  else h += tabelaGeral(dados, nomes, M);
  h += '<div class="jg-nota">Células apagadas têm menos de ' + JG.MIN_JOGOS + ' jogos no período e não entram na escolha do melhor. ★ marca o melhor período de cada linha.<span class="jg-hint"> Deslize a tabela para o lado para ver todos os períodos.</span></div></div>';
  return h;
}

function celula(v, pj, M, best, t){
  if (v == null) return '<td class="jg-c jg-nd">—</td>';
  const a = (0.10 + 0.45 * t).toFixed(2);
  return '<td class="jg-c' + (pj < JG.MIN_JOGOS ? ' jg-dim' : '') + (best ? ' jg-best' : '') + '" style="background:rgba(91,108,255,' + a + ')" title="' + pj + ' jogo(s)">' + M.fmt(v) + (best ? ' ★' : '') + '</td>';
}
function linhaSerie(rotulo, serie, met, cls){
  const M = MET[met], vals = serie.filter(s => s.v != null).map(s => s.v);
  const mn = Math.min(...vals), mx = Math.max(...vals), ex = extremos(serie, met);
  const tds = serie.map(s => {
    let t = (s.v != null && mx > mn) ? (s.v - mn) / (mx - mn) : 0.3; if (M.melhor === 'min' && s.v != null && mx > mn) t = 1 - t;
    return celula(s.v, s.pj, M, ex.best && ex.best.i === s.i, t);
  }).join('');
  return '<tr class="' + (cls || '') + '"><th class="jg-sticky">' + rotulo + '</th>' + tds + '<td class="jg-c jg-mel">' + (ex.best ? esc(PERS[JG.per].lab(ex.best.i)) : '—') + '</td></tr>';
}
function tabelaGeral(dados, nomes, M){
  const lab = dados.labels.map(l => '<th><span class="jg-lg">' + esc(l) + '</span><span class="jg-sm">' + esc(l.replace(/\/20(\d\d)\b/, '/$1')) + '</span></th>').join('');
  let h = '<div class="jg-scroll"><table class="jg-tab jg-per"><thead><tr><th class="jg-sticky">Jogador</th>' + lab + '<th>Melhor</th></tr></thead><tbody>';
  h += linhaSerie('Grupo', dados.ids.map(i => ({v: M.fn(dados.grupo[i]), pj: dados.grupo[i].pj, i})), JG.met, 'jg-grupo');
  const tot = n => Object.values(dados.jog[n]).reduce((s, x) => s + x.pj, 0);
  nomes.sort((a, b) => tot(b) - tot(a) || a.localeCompare(b, 'pt-BR')).forEach(n => {
    h += linhaSerie(esc(n), dados.ids.map(i => {
      const x = dados.jog[n][i]; return {v: x ? M.fn(x) : null, pj: x ? x.pj : 0, i};
    }), JG.met);
  });
  return h + '</tbody></table></div>';
}
function tabelaJogador(dados, nome){
  const lab = dados.labels.map(l => '<th><span class="jg-lg">' + esc(l) + '</span><span class="jg-sm">' + esc(l.replace(/\/20(\d\d)\b/, '/$1')) + '</span></th>').join('');
  let h = '<div class="jg-insight"><b>' + esc(nome) + '</b>: ' + Object.keys(MET).map(k => {
    const s = dados.ids.map(i => {const x = dados.jog[nome][i]; return {v: x ? MET[k].fn(x) : null, pj: x ? x.pj : 0, i};});
    const ex = extremos(s, k); return ex.best ? esc(MET[k].nome) + ': ' + esc(PERS[JG.per].lab(ex.best.i)) : null;
  }).filter(Boolean).slice(0, 3).join(' · ') + '</div>';
  h += '<div class="jg-scroll"><table class="jg-tab jg-per"><thead><tr><th class="jg-sticky">Indicador</th>' + lab + '<th>Melhor</th></tr></thead><tbody>';
  Object.keys(MET).forEach(k => {
    h += linhaSerie(esc(MET[k].nome), dados.ids.map(i => {const x = dados.jog[nome][i]; return {v: x ? MET[k].fn(x) : null, pj: x ? x.pj : 0, i};}), k);
  });
  const pjs = '<tr class="jg-grupo"><th class="jg-sticky">Jogos</th>' + dados.ids.map(i => '<td class="jg-c">' + ((dados.jog[nome][i] || {}).pj || 0) + '</td>').join('') + '<td class="jg-c">—</td></tr>';
  return h + pjs + '</tbody></table></div>';
}

function desenharGrafico(){
  const cv = $('jgChartPer'); if (!cv || typeof Chart === 'undefined' || !JG.ano) return;
  if (JG.chart) { try { JG.chart.destroy(); } catch (e) {} JG.chart = null; }
  const dados = JG.porPeriodo(JG.ano, JG.per), M = MET[JG.met];
  const ds = [{label: 'Grupo', data: dados.ids.map(i => { const v = M.fn(dados.grupo[i]); return v == null ? null : +v.toFixed(2); }), borderColor: '#5aa81a', backgroundColor: '#5aa81a33', tension: .25, spanGaps: true, pointRadius: 4}];
  if (JG.jog && dados.jog[JG.jog]) ds.push({label: JG.jog, data: dados.ids.map(i => { const x = dados.jog[JG.jog][i]; const v = x ? M.fn(x) : null; return v == null ? null : +v.toFixed(2); }), borderColor: '#f59e0b', backgroundColor: '#f59e0b33', tension: .25, spanGaps: true, pointRadius: 4});
  const cor = (getComputedStyle(document.documentElement).getPropertyValue('--muted') || '#8d9be0').trim();
  JG.chart = new Chart(cv, {type: 'line', data: {labels: dados.labels, datasets: ds}, options: {responsive: true, maintainAspectRatio: false,
    plugins: {legend: {display: ds.length > 1, labels: {color: cor}}, datalabels: {display: false}, title: {display: true, text: M.nome, color: cor}},
    layout: {padding: {right: 10}}, scales: {x: {ticks: {color: cor, autoSkip: true, maxRotation: 50, minRotation: 0, maxTicksLimit: window.innerWidth < 600 ? 6 : 14}, grid: {color: '#8d9be022'}}, y: {ticks: {color: cor, maxTicksLimit: 6}, grid: {color: '#8d9be022'}}}}});
}

/* ── Lista de partidas ── */
const placar = p => JG.placar(p);
JG.resTxt = (r, p) => r === 'A' ? ((p && p.nA) || 'Time ' + ((p && p.tA) || 'A')) + ' venceu' : r === 'B' ? ((p && p.nB) || 'Time ' + ((p && p.tB) || 'B')) + ' venceu' : r === 'E' ? 'Empate' : 'Sem resultado';
function chipsEv(p){
  return Object.keys(p.ev || {}).map(n => {
    const e = p.ev[n], t = [];
    if (+e.g) t.push('⚽' + e.g); if (+e.as) t.push('🅰' + e.as); if (+e.cam) t.push('🟨' + e.cam); if (+e.caz) t.push('🟦' + e.caz); if (+e.cav) t.push('🟥' + e.cav); if (+e.gc) t.push('🙃' + e.gc);
    return t.length ? '<span class="jg-ch">' + esc(n) + ' ' + t.join(' ') + '</span>' : '';
  }).join('');
}
function listaPartidas(ano){
  const dias = JG.diasDoAno(ano).slice().reverse(), meses = {};
  dias.forEach(d => { const m = +d.data.slice(5, 7); (meses[m] = meses[m] || []).push(d); });
  const ordem = Object.keys(meses).map(Number).sort((a, b) => b - a);
  let h = '<div class="jg-sec"><div class="jg-sec-h"><b>🗓️ Partidas de ' + ano + '</b><span class="jg-dica">' + dias.length + ' dia(s) de jogo</span></div>';
  ordem.forEach((m, k) => {
    const ds = meses[m], np = ds.reduce((s, d) => s + d.partidas.length, 0);
    h += '<details class="jg-mes"' + (k === 0 ? ' open' : '') + '><summary>' + MESES[m - 1] + ' de ' + ano + ' <span class="jg-dica">' + ds.length + ' dia(s) · ' + np + ' partida(s)</span></summary>';
    ds.forEach(d => {
      const jogs = new Set(); d.partidas.forEach(p => (p.A || []).concat(p.B || []).forEach(n => jogs.add(n)));
      h += '<div class="jg-dia"><div class="jg-dia-h"><b>' + diaSemana(d.data) + ' ' + fmtData(d.data) + (d.torneio ? ' · 🏆 ' + esc(d.torneio.nome) : '') + '</b><span class="jg-dica">' + d.partidas.length + ' partida(s) · ' + jogs.size + ' jogadores</span>' +
        '<span class="jg-adm jg-acoes"><button class="jg-mini" data-jg="editarDia" data-d="' + d.data + '">Editar</button><button class="jg-mini jg-perigo" data-jg="excluirDia" data-d="' + d.data + '">Excluir</button></span></div>' + JG.obsTor(d.torneio);
      const lst = (rot, a) => (a && a.length) ? '<div class="jg-lin"><b>' + rot + ':</b> ' + a.map(esc).join(', ') + '</div>' : '';
      h += ((d.chegada || []).length ? '<details class="jg-chg-h-d"><summary>📋 Lista de chegada (' + d.chegada.length + ')</summary><div class="jg-lin">' + (() => { let k = 0; return d.chegada.map(e => (e.g ? '🧤 ' : (++k) + 'º ') + esc(e.n) + (e.h ? ' ' + e.h : '')).join(' · '); })() + '</div></details>' : '') + lst('⏰ Antes das 7h15', d.chegaram) + lst('🚫 Marcou e não foi', d.men) + Object.keys(d.times || {}).sort().map(l => { const g = d.torneio && d.torneio.gols && d.torneio.gols[l]; return lst('👥 ' + esc(nomeT(d, l)), g ? ['🧤 ' + g].concat(d.times[l].filter(n => n !== g)) : d.times[l]); }).join('');
      d.partidas.forEach((p, i) => {
        const [ga, gb] = placar(p), pl = (ga + gb) ? ga + ' × ' + gb : '';
        h += '<div class="jg-p"><div class="jg-p-h"><b>' + (p.fim ? '🏆 Final' : 'Jogo ' + (p.n || i + 1)) + '</b><span class="jg-res jr-' + (p.res || 'N') + '">' + esc(JG.resTxt(p.res, p)) + (p.wo ? ' (WO)' : '') + '</span>' + (pl ? '<span class="jg-pl">' + pl + '</span>' : '') + (p.pen ? '<span class="jg-dica">🥅 Pênaltis: ' + esc(p.pen === 'A' ? (p.nA || 'Time ' + (p.tA || 'A')) : (p.nB || 'Time ' + (p.tB || 'B'))) + '</span>' : '') + '</div>' +
          '<div class="jg-times"><div class="jg-t jg-tA"><b>' + esc(p.nA || p.tA || 'A') + '</b> ' + (p.A || []).map(esc).join(', ') + '</div><div class="jg-t jg-tB"><b>' + esc(p.nB || p.tB || 'B') + '</b> ' + (p.B || []).map(esc).join(', ') + '</div></div>' +
          '<div class="jg-evs">' + chipsEv(p) + '</div>' + ((p.zmv || []).length ? '<div class="jg-lin">🛡️ <b>Zaga menos vazada:</b> ' + p.zmv.map(esc).join(', ') + '</div>' : '') + JG.obsPor(p) + '</div>';
      });
      h += '</div>';
    });
    h += '</details>';
  });
  return h + '</div>';
}

/* ── Ações da aba ── */
JG.ACTS.ano = d => { JG.ano = +d.a; JG.anoManual = true; JG.render(); };
JG.CHG.per = v => { JG.per = v; JG.render(); };
JG.CHG.met = v => { JG.met = v; JG.render(); };
JG.CHG.jog = v => { JG.jog = v; JG.render(); };

// chamado pelo switchTab('jogos')
JG.abrirAba = function(){ JG.render(); };

})();

/* ══════════════════════════════════════════════════════════════
   JOGOS DO ANO — lançamento (mobile primeiro): senha, dia, partida,
   eventos, jogadores, conexão GitHub, importação e conferência
   ══════════════════════════════════════════════════════════════ */
(function(){
'use strict';
const JG = window.JOGOS, {$, esc, norm, fmtData, diaSemana, nf, hoje, dataValida} = JG;
const clone = o => JSON.parse(JSON.stringify(o));
const uniq = a => [...new Set(a)];
const toast = (m, c) => { try { showToast(m, c || '#5aa81a'); } catch (e) { console.log(m); } };

/* ── pilha de telas ── */
JG.ui = {pilha: [], tela: null, params: {}};
const SC = {};
function modal(){ return $('jgModal'); }
function desenhar(){
  const f = SC[JG.ui.tela]; if (!f) return;
  const sheet = $('jgSheet'); sheet.dataset.tela = JG.ui.tela; sheet.innerHTML = f(JG.ui.params);
  modal().classList.add('open'); document.body.classList.add('jg-no-scroll');
  const foco = sheet.querySelector('[data-jgfoco]'); if (foco) setTimeout(() => foco.focus(), 30);
}
function ir(t, p){ if (JG.ui.tela) JG.ui.pilha.push({tela: JG.ui.tela, params: JG.ui.params}); JG.ui.tela = t; JG.ui.params = p || {}; desenhar(); }
function trocar(t, p){ JG.ui.tela = t; JG.ui.params = p || {}; desenhar(); }
function voltar(){ const p = JG.ui.pilha.pop(); if (p) { JG.ui.tela = p.tela; JG.ui.params = p.params; desenhar(); } else fechar(); }
function fechar(){ if (JG.aoFechar) JG.aoFechar(); JG.ui = {pilha: [], tela: null, params: {}}; modal().classList.remove('open'); document.body.classList.remove('jg-no-scroll'); $('jgSheet').innerHTML = ''; }
JG.fecharTela = fechar;
const cab = (titulo, extra) => '<div class="jg-sh-h"><button class="jg-x" data-jg="voltar" aria-label="Voltar">←</button><b>' + esc(titulo) + '</b>' + (extra || '') + '</div>';
const rod = html => '<div class="jg-sh-f">' + html + '</div>';
const chips = (a, vazio) => (a && a.length) ? a.map(n => '<span class="jg-ch">' + esc(n) + '</span>').join('') : '<span class="jg-dica">' + (vazio || 'ninguém') + '</span>';

/* ── sessão de lançamento ── */
JG.restaurarSessao = function(){
  try { const t = +localStorage.getItem(JG.KEYS.auth) || 0; JG.admin = t > Date.now(); } catch (e) { JG.admin = false; }
};
JG.hashAtual = () => JG.dados.senhaHash || JG.PASS_HASH;
SC.login = () => cab('Entrar para lançar') + '<div class="jg-sh-b"><p class="jg-dica">Senha de lançamento da diretoria. Vale por 8 horas neste aparelho.</p><input type="password" id="jgSenha" class="jg-in" autocomplete="current-password" placeholder="Senha" data-jgfoco data-jgenter="entrar"><div class="jg-erro" id="jgErro"></div></div>' + rod('<button class="jg-btn" data-jg="voltar">Cancelar</button><button class="jg-btn jg-pri" data-jg="entrar">Entrar</button>');
JG.ACTS.login = () => ir('login');
JG.ACTS.entrar = () => {
  const v = ($('jgSenha') || {}).value || '';
  if (JG.sha256(v) !== JG.hashAtual()) { $('jgErro').textContent = 'Senha incorreta.'; return; }
  JG.admin = true; JG._senhaSessao = v; try { localStorage.setItem(JG.KEYS.auth, String(Date.now() + 8 * 3600 * 1000)); } catch (e) {}
  fechar(); JG.render(); toast('🔓 Lançamento liberado neste aparelho');
};
JG.ACTS.sair = () => { JG.admin = false; JG._senhaSessao = ''; if (JG.telTrancar) JG.telTrancar(); try { localStorage.removeItem(JG.KEYS.auth); } catch (e) {} JG.render(); };
JG.ACTS.voltar = () => voltar();
JG.ACTS.fechar = () => fechar();
document.addEventListener('keydown', e => { const a = e.target && e.target.dataset && e.target.dataset.jgenter; if (a && e.key === 'Enter' && JG.ACTS[a]) { e.preventDefault(); JG.ACTS[a]({}, e.target, e); } });
const exigeAdmin = f => (...a) => { if (!JG.admin) { if (JG.semAdmin) JG.semAdmin(); else ir('login'); return; } f(...a); };

/* ══ Dia ══ */
const LET = ['A', 'B', 'C', 'D'];
const timesVazio = () => ({A: [], B: [], C: [], D: []});
/* ══ Lista de chegada do dia ══
   Entrada: {n: nome, h: 'HH:MM' ou '', a: 1 (antes das 7h15, sem hora), g: 1 (goleiro)}. A ordem do vetor é a ordem de chegada. */
const CHEG_LIM = '07:15', CHEG_VAGAS = 28, CHEG_LS = 'parebas_chegada_dia';
const chegAntes = e => e.h ? e.h < CHEG_LIM : !!e.a;
const chegLimpa = l => (Array.isArray(l) ? l : []).filter(e => e && e.n).map(e => Object.assign({n: String(e.n), h: /^([01]\d|2[0-3]):[0-5]\d$/.test(e.h) ? e.h : ''}, e.a ? {a: 1} : {}, e.g ? {g: 1} : {}));
const chegLinha = l => l.filter(e => !e.g);
const chegNova = (n, h, a) => Object.assign({n, h: h || ''}, a ? {a: 1} : {}, JG.posDe(n) === 'GOL' ? {g: 1} : {});
const agoraHM = () => { const d = new Date(); return String(d.getHours()).padStart(2, '0') + ':' + String(d.getMinutes()).padStart(2, '0'); };
const chegPor = () => { try { return +(JSON.parse(localStorage.getItem('parebas_sorteio_cfg') || '{}').por) || 7; } catch (e) { return 7; } };
const chegRascunho = () => { try { return JSON.parse(localStorage.getItem(CHEG_LS) || 'null'); } catch (e) { return null; } };
const chegGuardar = f => { try { localStorage.setItem(CHEG_LS, JSON.stringify({data: f.data, lista: f.chegada, base: f.chegBase || '[]'})); } catch (e) {} };
const chegEsquecer = data => { const r = chegRascunho(); if (r && r.data === data) try { localStorage.removeItem(CHEG_LS); } catch (e) {} };
/* recupera o que foi registrado neste aparelho e ainda não foi salvo (mesma data e mesma versão salva) */
function chegRecuperar(f){
  f.chegada = chegLimpa(f.chegada); f.chegBase = JSON.stringify(f.chegada);
  const r = chegRascunho();
  if (!f.torneio && r && r.data === f.data && r.base === f.chegBase && JSON.stringify(r.lista) !== f.chegBase) {
    f.chegada = chegLimpa(r.lista); chegDerivar(f); f.chegTocada = true; f.chegRec = true;
  }
  return f;
}
/* 1ª partida: adimplentes primeiro, por ordem de chegada; se faltar gente, completam inadimplentes e convidados, também por chegada.
   Devolve a lista com os k da 1ª partida na frente; o restante segue a ordem de chegada. Goleiros ficam fora desta regra. */
const chegAdimplente = (n, ano) => !JG.ehConvidado(n) && JG.pagoDe(n, ano) === 1;
const chegMotivo = (n, ano) => chegAdimplente(n, ano) ? '' : JG.ehConvidado(n) || JG.pagoDe(n, ano) === 2 ? 'convidado' : 'mensalidade pendente';
function chegPrioridade(nomes, ano, k){
  const adm = nomes.filter(n => chegAdimplente(n, ano)).slice(0, k);
  const sel = new Set(adm.concat(nomes.filter(n => !chegAdimplente(n, ano)).slice(0, k - adm.length)));
  return nomes.filter(n => sel.has(n)).concat(nomes.filter(n => !sel.has(n)));
}
function chegDerivar(f){ f.chegaram = uniq(f.chegada.filter(e => chegAntes(e) && !JG.ehConvidado(e.n)).map(e => e.n)); }
function chegMudou(){ const f = JG.form; f.chegTocada = true; chegDerivar(f); chegGuardar(f); }
/* dia que já tinha só a marcação de 7h15: esses nomes entram na lista, sem hora */
function chegIniciar(f){ if (!f.chegada.length && f.chegaram.length) f.chegada = f.chegaram.map(n => chegNova(n, '', 1)); }
/* leitura por IA da folha: a ordem anotada vira a lista */
function chegDaIA(f, ordem, antes){
  if (!ordem.length && !f.chegada.length) { f.chegaram = antes; return; }
  if (ordem.length) { const hora = new Map(f.chegada.map(e => [e.n, e.h])); f.chegada = ordem.map(n => chegNova(n, hora.get(n), antes.includes(n))); }
  antes.forEach(n => { const e = f.chegada.find(x => x.n === n); if (!e) f.chegada.push(chegNova(n, '', 1)); else if (!e.h) e.a = 1; });
  f.chegTocada = true; chegDerivar(f); chegGuardar(f);
}
JG.chegada = {linha: chegLinha, iniciar: chegIniciar, mudou: chegMudou, daIA: chegDaIA, prioridade: chegPrioridade, motivo: chegMotivo};

function blocoChegada(f){
  const L = f.chegada, nl = chegLinha(L).length, gk = L.length - nl, n7 = L.filter(chegAntes).length;
  return '<div class="jg-bl" id="chgBloco"><div class="jg-bl-h"><b>📋 Lista de chegada</b><span class="jg-dica">' + nl + ' de ' + CHEG_VAGAS + '</span></div><button type="button" class="jg-btn jg-grande jg-srt-btn" data-jg="chegAbrir">' + (L.length ? '📋 Abrir a lista' : '＋ Registrar chegadas') + '</button><div class="jg-dica">' +
    (L.length ? n7 + ' antes das 7h15 · ' + gk + (gk === 1 ? ' goleiro.' : ' goleiros.') : 'Antes de definir os times, registre quem chega, na ordem. A hora é anotada sozinha e pode ser corrigida.') + (f.chegRec ? ' Lista recuperada deste aparelho, ainda não salva.' : '') + '</div></div>';
}
const chegSit = e => e.h || e.a ? (chegAntes(e) ? 'antes das 7h15' : 'depois das 7h15') : 'sem hora';
SC.chegLista = () => {
  const f = JG.form, L = f.chegada, linha = chegLinha(L), gols = L.filter(e => e.g), por = chegPor(), ano = +f.data.slice(0, 4);
  const ordem = chegPrioridade(linha.map(e => e.n), ano, 2 * por), jogo1 = new Set(ordem.slice(0, 2 * por)), resto = ordem.slice(2 * por);
  const vez = n => { if (jogo1.has(n)) return chegAdimplente(n, ano) ? '1ª partida' : '1ª partida, completando'; const k = resto.indexOf(n); return k < por ? '3º time' : k < 2 * por ? '4º time' : 'depois do 4º time'; };
  const lin = (e, ord) => {
    const i = L.indexOf(e), motivo = e.g ? '' : chegMotivo(e.n, ano), dn = ' data-n="' + esc(e.n) + '"';
    return '<div class="jg-chg-l"><span class="jg-ord">' + ord + '</span><span class="jg-chg-n"><b>' + esc(e.n) + '</b><span class="jg-chg-s' + (chegAntes(e) ? ' ok' : '') + '">' + chegSit(e) + '</span>' +
      (e.g ? '' : '<span class="jg-chg-s vez">' + vez(e.n) + '</span>') + (motivo ? '<span class="jg-chg-s ' + (motivo === 'convidado' ? 'conv' : 'pend') + '">' + motivo + '</span>' : '') +
      (e.h ? '' : '<button type="button" class="jg-mini" data-jg="chegAntes"' + dn + '>' + (e.a ? 'Desmarcar 7h15' : 'Marcar antes das 7h15') + '</button>') + '</span>' +
      '<input type="time" class="jg-in jg-chg-h" data-jgch="chegHora" data-i="' + i + '" value="' + esc(e.h) + '" aria-label="Hora de chegada de ' + esc(e.n) + '">' +
      '<button type="button" class="jg-ic" data-jg="chegSobe"' + dn + ' aria-label="Subir na ordem">▲</button>' +
      '<button type="button" class="jg-ic' + (e.g ? ' on' : '') + '" data-jg="chegGol"' + dn + ' aria-label="' + (e.g ? 'Voltar para a linha' : 'Marcar como goleiro') + '">🧤</button>' +
      '<button type="button" class="jg-ic" data-jg="chegTira"' + dn + ' aria-label="Tirar da lista">✕</button></div>';
  };
  let h = cab('Lista de chegada', '<span class="jg-dica">' + linha.length + ' de ' + CHEG_VAGAS + '</span>') + '<div class="jg-sh-b">';
  h += '<div class="jg-dica">' + fmtData(f.data) + ' · <b id="chgN7">' + L.filter(chegAntes).length + '</b> antes das 7h15 · ' + gols.length + (gols.length === 1 ? ' goleiro' : ' goleiros') + '</div>';
  if (f.data !== hoje()) h += '<div class="jg-aviso warn"><span>A data não é a de hoje: o horário fica em branco. Informe a hora ou marque quem chegou antes das 7h15.</span></div>';
  h += '<button type="button" class="jg-btn jg-pri jg-grande" style="margin-top:.5rem" data-jg="chegRegistrar">＋ Registrar chegada</button>';
  h += '<div class="jg-dica" style="margin-top:.5rem">1ª partida: adimplentes primeiro, por ordem de chegada. Se faltar gente, completam inadimplentes e convidados que chegaram antes.</div><div class="jg-dica">Para corrigir, toque na hora. O nome muda de posição conforme o novo horário.</div><div class="jg-gr">Ordem de chegada</div>';
  for (let i = 0; i < Math.max(CHEG_VAGAS, linha.length); i++) {
    h += linha[i] ? lin(linha[i], i + 1) : '<div class="jg-chg-l vaga"><span class="jg-ord">' + (i + 1) + '</span><span class="jg-dica">vaga</span></div>';
  }
  if (gols.length) h += '<div class="jg-gr">🧤 Goleiros (fora da numeração)</div>' + gols.map(e => lin(e, 'G')).join('');
  if (L.length) h += '<div class="jg-acoes" style="margin-top:.8rem"><button type="button" class="jg-mini jg-perigo" data-jg="chegLimpar">Limpar lista</button></div>';
  h += '<div class="jg-dica" style="margin-top:.5rem">' + (ehVivo(f) ? 'A lista vai para o link sozinha, e os outros administradores a veem em poucos segundos.' : 'A lista fica neste aparelho até você tocar em Salvar dia.') + '</div></div>';
  return h + rod('<button class="jg-btn jg-pri jg-grande" data-jg="voltar">Concluir</button>');
};
SC.chegPick = () => {
  const f = JG.form, ja = new Set(f.chegada.map(e => e.n)), {rec, outros} = listaOrdenada();
  const lin = n => '<button type="button" class="jg-li jg-chg-p" data-jg="chegAdd" data-n="' + esc(n) + '" data-nome="' + esc(norm(n)) + '"><span>' + esc(n) + '</span><em>' + esc(JG.posDe(n)) + '</em></button>';
  const r = rec.filter(n => !ja.has(n)), o = outros.filter(n => !ja.has(n));
  let h = cab('Quem chegou', '<span class="jg-dica">próximo: ' + (chegLinha(f.chegada).length + 1) + 'º</span>') + '<div class="jg-sh-b">';
  const man = JG.chegHoraMan || '', auto = f.data === hoje() ? 'automática' : 'sem hora';
  h += '<div class="jg-chg-hm"><label for="chgHoraMan">Hora da chegada</label><input type="time" id="chgHoraMan" class="jg-in jg-chg-h" data-jgch="chegHoraMan" value="' + esc(man) + '">' +
    '<span class="jg-dica" id="chgModo">' + (man ? 'informada' : auto) + '</span><button type="button" class="jg-mini" id="chgAuto" data-jg="chegHoraAuto"' + (man ? '' : ' hidden') + '>' + (f.data === hoje() ? 'Usar automática' : 'Limpar') + '</button></div>';
  h += '<div class="jg-dica" style="margin-bottom:.4rem">Lançando depois do racha? Informe a hora e toque em quem chegou nela.</div>';
  h += '<input type="search" class="jg-in" id="chgBusca" placeholder="Buscar jogador…" data-jgin="busca" autocomplete="off">';
  h += '<div class="jg-aviso ok" id="chgUlt"><span>' + esc(JG.chegUlt || 'Toque no nome de quem chegou. Sem hora informada, ' + (f.data === hoje() ? 'o app grava a do aparelho.' : 'o nome entra sem horário.')) + '</span></div>';
  h += '<button type="button" class="jg-mini" data-jg="chegConv">＋ Convidado</button>';
  if (r.length) h += '<div class="jg-gr">Jogaram nos últimos dias</div>' + r.map(lin).join('');
  h += '<div class="jg-gr">Todos os jogadores</div>' + o.map(lin).join('');
  h += '<details class="jg-novo"><summary>＋ Novo jogador</summary><input class="jg-in" id="jgNovoNome" placeholder="Nome (como no dashboard)"><select class="jg-in" id="jgNovoPos"><option>ATA</option><option selected>MEI</option><option>ALA</option><option>ZAG</option><option>GOL</option></select><button type="button" class="jg-btn" data-jg="chegNovo">Cadastrar e registrar</button></details><div class="jg-erro" id="jgErro"></div></div>';
  return h + rod('<button class="jg-btn jg-pri jg-grande" data-jg="voltar">Ver a lista</button>');
};
/* recoloca pela hora só o nome informado; a ordem dos demais (inclusive os ajustes com ▲) não muda */
function chegPosicionar(n){
  const L = JG.form.chegada, i = L.findIndex(e => e.n === n); if (i < 0 || !L[i].h) return false;
  const e = L[i], resto = L.filter(x => x !== e), par = x => !!x.g === !!e.g && !!x.h;
  let ini = 0, fim = resto.findIndex(x => par(x) && x.h > e.h); if (fim < 0) fim = resto.length;
  resto.forEach((x, k) => { if (par(x) && x.h <= e.h) ini = k + 1; });
  const novo = ini <= fim ? Math.min(Math.max(i, ini), fim) : fim;
  if (novo === i) return false;
  L.splice(i, 1); L.splice(novo, 0, e); return true;
}
function chegIncluir(n){
  const f = JG.form; if (f.chegada.some(e => e.n === n)) { JG.chegUlt = 'ℹ️ ' + n + ' já está na lista.'; return; }
  const man = JG.chegHoraMan || '', e = chegNova(n, man || (f.data === hoje() ? agoraHM() : '')); f.chegada.push(e);
  if (man) chegPosicionar(e.n);
  chegMudou();
  const linha = chegLinha(f.chegada);
  JG.chegUlt = '✅ ' + (e.g ? 'Goleiro' : (linha.findIndex(x => x.n === e.n) + 1) + 'º') + ': ' + n + (e.h ? ', ' + e.h + ', ' + chegSit(e) : ', sem hora');
}
const chegItem = n => JG.form.chegada.findIndex(e => e.n === n);
JG.ACTS.chegAbrir = exigeAdmin(() => { const f = JG.form; chegIniciar(f); JG.chegUlt = ''; JG.chegHoraMan = ''; ir('chegLista'); if (!f.chegada.length) ir('chegPick'); });
JG.ACTS.chegRegistrar = () => { JG.chegUlt = ''; JG.chegHoraMan = ''; ir('chegPick'); };
JG.ACTS.chegAdd = d => { const buscava = !!(($('chgBusca') || {}).value); chegIncluir(d.n); desenhar(); if (buscava) { const b = $('chgBusca'); if (b) b.focus(); } };
JG.ACTS.chegConv = () => {
  const usados = JG.form.chegada.map(e => e.n); LET.forEach(l => usados.push(...(JG.form.times[l] || []))); JG.form.partidas.forEach(p => usados.push(...(p.A || []), ...(p.B || [])));
  chegIncluir(JG.proxConvidado(usados)); desenhar();
};
JG.ACTS.chegNovo = () => {
  const nome = (($('jgNovoNome') || {}).value || '').replace(/\s+/g, ' ').trim(), pos = ($('jgNovoPos') || {}).value || 'MEI';
  if (nome.length < 2) { $('jgErro').textContent = 'Digite o nome do jogador.'; return; }
  const c = JG.canon(nome), existe = JG.roster().some(x => norm(x) === norm(c));
  if (!JG.dados.jogadores[c]) { JG.dados.jogadores[c] = {pos: existe ? JG.posDe(c) : pos}; JG.marcarMeta(); }
  chegIncluir(c); desenhar();
};
JG.ACTS.chegSobe = d => {
  const L = JG.form.chegada, i = chegItem(d.n); if (i < 0) return;
  let j = i - 1; while (j >= 0 && !!L[j].g !== !!L[i].g) j--;
  if (j < 0) return; [L[j], L[i]] = [L[i], L[j]]; chegMudou(); JG.redesenhar();
};
JG.ACTS.chegGol = d => { const e = JG.form.chegada[chegItem(d.n)]; if (!e) return; if (e.g) delete e.g; else e.g = 1; chegMudou(); JG.redesenhar(); };
JG.ACTS.chegAntes = d => { const e = JG.form.chegada[chegItem(d.n)]; if (!e) return; if (e.a) delete e.a; else e.a = 1; chegMudou(); JG.redesenhar(); };
JG.ACTS.chegTira = d => { const i = chegItem(d.n); if (i < 0 || !confirm('Tirar ' + d.n + ' da lista de chegada?')) return; JG.form.chegada.splice(i, 1); chegMudou(); JG.redesenhar(); };
JG.ACTS.chegLimpar = () => { if (!confirm('Apagar toda a lista de chegada deste dia?')) return; JG.form.chegada = []; chegMudou(); JG.redesenhar(); };
/* a hora é atualizada sem redesenhar a tela, para não tirar o cursor do campo */
JG.CHG.chegHora = (v, el) => {
  const e = JG.form.chegada[+el.dataset.i]; if (!e) return;
  e.h = v; if (v) delete e.a; chegMudou();
  const l = el.closest('.jg-chg-l'), s = l.querySelector('.jg-chg-s'), b = l.querySelector('[data-jg="chegAntes"]');
  s.textContent = chegSit(e); s.classList.toggle('ok', chegAntes(e)); if (b && v) b.remove();
  const n = $('chgN7'); if (n) n.textContent = JG.form.chegada.filter(chegAntes).length;
  chegEditados.add(e.n);
};
JG.CHG.chegHoraMan = v => {
  JG.chegHoraMan = v; const m = $('chgModo'), b = $('chgAuto');
  if (m) m.textContent = v ? 'informada' : JG.form.data === hoje() ? 'automática' : 'sem hora'; if (b) b.hidden = !v;
};
JG.ACTS.chegHoraAuto = () => { JG.chegHoraMan = ''; desenhar(); };
const chegEditados = new Set(), campoHora = x => !!(x && x.matches && x.matches('.jg-chg-l input.jg-chg-h'));
document.addEventListener('focusout', ev => {
  if (!campoHora(ev.target)) return;
  setTimeout(() => {
    if (campoHora(document.activeElement) || !chegEditados.size || !JG.form) return;   // ainda corrigindo outro horário
    let mudou = false; chegEditados.forEach(n => { mudou = chegPosicionar(n) || mudou; }); chegEditados.clear();
    if (!mudou) return;
    chegMudou(); if (JG.ui.tela === 'chegLista') JG.redesenhar(); toast('Lista reordenada pela hora.');
  }, 250);
});
document.addEventListener('keydown', ev => { if (ev.key === 'Enter' && campoHora(ev.target)) ev.target.blur(); });

const prepForm = f => {
  f.chegada = chegLimpa(f.chegada); f.chegBase = JSON.stringify(f.chegada);
  f.times = Object.assign(timesVazio(), f.times || {});
  let nt = 2; LET.forEach((l, i) => { if (f.times[l].length) nt = Math.max(nt, i + 1); });
  f.partidas.forEach(p => { nt = Math.max(nt, LET.indexOf(p.tA || 'A') + 1, LET.indexOf(p.tB || 'B') + 1); });
  f.nt = nt; return f;
};
const nomeT = (d, l) => JG.T.nomeT(d, l), timesDe = d => JG.T.timesDe(d), classificacao = d => JG.T.classificacao(d), paresFaltando = d => JG.T.paresFaltando(d), campeao = d => JG.T.campeao(d), tabelaTorneio = d => JG.T.tabelaTorneio(d);
const donoRoster = n => LET.find(l => (JG.form.times[l] || []).includes(n)) || '';
const diaVazio = () => prepForm({data: hoje(), chegaram: [], men: [], partidas: [], original: null});
JG.ACTS.novoDia = exigeAdmin(() => { JG.form = vivoAbrir(hoje()); JG.ui = {pilha: [], tela: null, params: {}}; VIVO.enviado = ''; vivoStatus(''); ir('dia'); vivoAgendar(100); });
JG.ACTS.novoTorneio = exigeAdmin(() => { JG.form = diaVazio(); JG.form.torneio = {nome: '', nomes: {}}; JG.form.data = ''; /* quem lança informa a data dos jogos */ JG.ui = {pilha: [], tela: null, params: {}}; ir('dia'); });
JG.CHG.torNome = v => { JG.form.torneio.nome = v; };
JG.CHG.torTime = (v, el) => { JG.form.torneio.nomes[el.dataset.l] = v; };
JG.CHG.torDesp = (v, el) => { const t = JG.form.torneio; t.desp = (t.desp || []).slice(); t.desp[+el.dataset.i] = v; desenhar(); };
JG.CHG.torGol = (v, el) => { (JG.form.torneio.gols = JG.form.torneio.gols || {})[el.dataset.l] = v; desenhar(); };
JG.CHG.golP = (v, el) => {
  const m = JG.mf, L = el.dataset.lado, o = L === 'A' ? 'B' : 'A';
  if (v && m[o].includes(v)) { m.erro = v + ' já está no outro time desta partida.'; return desenhar(); }
  m.erro = ''; porGol(m, L, v); desenhar();
};
JG.ACTS.torJogo = d => {
  const f = JG.form;
  JG.mf = {idx: -1, pen: '', fim: d.f ? 1 : 0, sug: false, tA: d.a, tB: d.b, A: f.times[d.a].slice(), B: f.times[d.b].slice(), res: '', zmv: [], ev: {}, evt: null, msg: '', erro: '', golA: '', golB: ''};
  const gols = f.torneio.gols || {};
  if (gols[d.a]) porGol(JG.mf, 'A', gols[d.a]);
  if (gols[d.b] && !JG.mf.A.includes(gols[d.b])) porGol(JG.mf, 'B', gols[d.b]);
  else if (gols[d.b]) JG.mf.msg = gols[d.b] + ' é o goleiro dos dois times: escolha o goleiro do ' + nomeT(f, d.b) + '.';
  ir('partida');
};
JG.ACTS.editarDia = exigeAdmin(d => {
  const x = JG.dados.dias.find(y => y.data === d.d); if (!x) return;
  JG.form = prepForm(clone(x)); JG.form.original = x.data; if (!x.torneio && vivoPode()) vivoPreparar(JG.form, x); chegRecuperar(JG.form); JG.ui = {pilha: [], tela: null, params: {}}; VIVO.enviado = ''; vivoStatus(''); ir('dia'); vivoAgendar(100);
});
JG.ACTS.excluirDia = exigeAdmin(d => {
  if (!confirm('Excluir todas as partidas de ' + fmtData(d.d) + '? Isso não pode ser desfeito pelo dashboard.')) return;
  JG.dados.dias = JG.dados.dias.filter(x => x.data !== d.d); JG.marcarDel(d.d); vivoPor(d.d, null); chegEsquecer(d.d);
  JG.persistir('Jogos: exclusão do dia ' + fmtData(d.d)).then(r => toast(r.ok ? '🗑️ Dia excluído e publicado' : '🗑️ Dia excluído neste aparelho', r.ok ? '#5aa81a' : '#f59e0b'));
});

function blocoSel(rot, alvo, lista){
  return '<div class="jg-bl"><div class="jg-bl-h"><b>' + rot + '</b><span class="jg-dica">' + lista.length + '</span><button class="jg-mini" data-jg="sel" data-alvo="' + alvo + '">Selecionar</button></div><div class="jg-chs">' + chips(lista) + '</div></div>';
}
/* torneio pode ser lançado com antecedência: até 90 dias à frente (trava erro de digitação no ano) */
const DIAS_A_FRENTE = 90;
const dataLimite = () => { const d = new Date(); d.setDate(d.getDate() + DIAS_A_FRENTE); return new Date(d - d.getTimezoneOffset() * 60000).toISOString().slice(0, 10); };
/* goleiro pode servir a mais de um time (rodízio), mas não pode ser jogador de linha de outro */
function opcoesGol(atual, bloqueados){
  const nomes = JG.roster().filter(n => n === atual || !bloqueados.includes(n));
  if (atual && !nomes.includes(atual)) nomes.unshift(atual);
  const op = n => '<option value="' + esc(n) + '"' + (n === atual ? ' selected' : '') + '>' + esc(n) + '</option>';
  const g = nomes.filter(n => JG.posDe(n) === 'GOL'), o = nomes.filter(n => JG.posDe(n) !== 'GOL');
  return '<option value="">Sem goleiro definido</option>' + (g.length ? '<optgroup label="Goleiros cadastrados">' + g.map(op).join('') + '</optgroup>' : '') + '<optgroup label="Outros jogadores">' + o.map(op).join('') + '</optgroup>';
}
/* troca o goleiro de um lado da partida, mantendo-o na lista de jogadores para contar nas estatísticas */
function porGol(m, lado, nome){
  const L = lado === 'A' ? 'A' : 'B', ant = m['gol' + L], doTime = JG.form.times[m['t' + L]] || [];
  if (ant && !doTime.includes(ant)) m[L] = m[L].filter(n => n !== ant);
  m['gol' + L] = nome;
  if (nome && !m[L].includes(nome)) m[L].push(nome);
}
function blocoDesempate(f){
  const E = JG.T.empateCorte(f), desp = f.torneio.desp || [];
  let h = '<div class="jg-aviso warn"><span>Empate em todos os critérios na disputa pela final. Informe quem venceu nos pênaltis.</span></div>';
  for (let i = 0; i < E.vagas; i++) h += '<label class="jg-dica" style="display:block;margin-bottom:.4rem">🥅 ' + (E.vagas === 1 ? 'Vaga na final' : (i + 1) + 'ª vaga na final') + ' (pênaltis)<select class="jg-in" data-jgch="torDesp" data-i="' + i + '"><option value="">Escolha o time</option>' +
    E.grupo.filter(l => desp[i] === l || !desp.slice(0, E.vagas).includes(l)).map(l => '<option value="' + l + '"' + (desp[i] === l ? ' selected' : '') + '>' + esc(nomeT(f, l)) + '</option>').join('') + '</select></label>';
  return h;
}
function telaTorneio(){
  const f = JG.form, t = f.torneio, L = LET.slice(0, f.nt), ult = LET[f.nt - 1];
  let h = cab(f.original ? 'Torneio' : 'Novo torneio') + '<div class="jg-sh-b"><label class="jg-lb">Nome do torneio</label><input class="jg-in" maxlength="60" data-jgin="torNome" value="' + esc(t.nome) + '" placeholder="Ex.: Copa de fim de ano">' + JG.obsTor(t);
  h += '<label class="jg-lb">Data dos jogos (obrigatória)</label><input type="date" id="jgData" class="jg-in" max="' + dataLimite() + '" value="' + esc(f.data) + '" data-jgch="fdata">';
  h += '<div class="jg-bl"><div class="jg-bl-h"><b>👥 Times</b><span class="jg-dica">de 2 a 4</span></div><button type="button" class="jg-btn jg-grande jg-srt-btn" data-jg="sortear">🎲 Sortear times</button><div class="jg-dica">Ou escolha manualmente:</div>';
  L.forEach(l => { h += '<div class="jg-trow"><input class="jg-in" maxlength="30" data-jgin="torTime" data-l="' + l + '" value="' + esc(t.nomes[l] || '') + '" placeholder="Nome do Time ' + l + '"><button class="jg-mini" data-jg="sel" data-alvo="t' + l + '">Jogadores (' + f.times[l].length + ')</button></div><div class="jg-chs">' + chips(f.times[l]) + '</div>'; h += '<label class="jg-dica" style="display:block;margin:.3rem 0 .6rem">🧤 Goleiro<select class="jg-in" data-jgch="torGol" data-l="' + l + '">' + opcoesGol((t.gols || {})[l] || '', LET.filter(o => o !== l).reduce((a, o) => a.concat(f.times[o]), [])) + '</select></label>'; });
  h += '<div class="jg-acoes">' + (f.nt < 4 ? '<button class="jg-mini" data-jg="maisTime">＋ Time</button>' : '') + (f.nt > 2 && !f.times[ult].length && !f.partidas.some(p => p.tA === ult || p.tB === ult) ? '<button class="jg-mini" data-jg="menosTime">Remover time</button>' : '') + '</div></div>';
  if (timesDe(f).length >= 2) h += '<div class="jg-bl"><div class="jg-bl-h"><b>Classificação (pontos corridos)</b></div>' + tabelaTorneio(f) + '</div>';
  h += '<div class="jg-bl"><div class="jg-bl-h"><b>Jogos</b><span class="jg-dica">' + f.partidas.length + '</span></div>';
  f.partidas.forEach((p, i) => {
    const [ga, gb] = JG.placar(p);
    h += '<div class="jg-p"><div class="jg-p-h"><b>' + (p.fim ? '🏆 Final' : 'Jogo ' + (i + 1)) + '</b><span class="jg-dica">' + esc(nomeT(f, p.tA)) + ' ' + ga + ' × ' + gb + ' ' + esc(nomeT(f, p.tB)) + '</span></div>' + JG.obsPor(p) + '<div class="jg-acoes"><button class="jg-mini" data-jg="editarPartida" data-i="' + i + '">Editar</button><button class="jg-mini jg-perigo" data-jg="excluirPartida" data-i="' + i + '">Excluir</button></div></div>';
  });
  const falta = paresFaltando(f), temFinal = f.partidas.some(p => p.fim);
  if (timesDe(f).length < 2) h += '<div class="jg-dica">Escolha os jogadores de pelo menos dois times para liberar os jogos.</div>';
  else if (falta.length && !temFinal) h += falta.map(([a, b]) => '<button class="jg-btn jg-grande" data-jg="torJogo" data-a="' + a + '" data-b="' + b + '" style="margin-top:.4rem">＋ ' + esc(nomeT(f, a)) + ' × ' + esc(nomeT(f, b)) + '</button>').join('');
  else if (!temFinal && JG.T.empateCorte(f) && !JG.T.empateCorte(f).resolvido) h += blocoDesempate(f);
  else if (!temFinal) { const E = JG.T.empateCorte(f); if (E) h += blocoDesempate(f); const C = classificacao(f); h += '<button class="jg-btn jg-pri jg-grande" data-jg="torJogo" data-a="' + C[0].l + '" data-b="' + C[1].l + '" data-f="1">🏆 Lançar final: ' + esc(nomeT(f, C[0].l)) + ' × ' + esc(nomeT(f, C[1].l)) + '</button>'; }
  if (campeao(f)) h += '<div class="jg-aviso ok"><span>🏆 Campeão: <b>' + esc(campeao(f)) + '</b></span></div>';
  h += '</div>' + JG.T.destaquesTorneio(f) + '<div class="jg-erro" id="jgErro"></div></div>';
  return h + rod('<button class="jg-btn" data-jg="fechar">Cancelar</button><button class="jg-btn jg-pri" data-jg="salvarDia">Salvar torneio</button>');
}
SC.dia = () => {
  if (JG.form.torneio) { return telaTorneio(); }
  const f = JG.form, vivo = ehVivo(f), existe = JG.dados.dias.find(x => x.data === f.data && x.data !== f.original && (!vivo || x.torneio));
  let h = cab(f.original && !f.novo ? 'Editar dia' : 'Lançar dia') + '<div class="jg-sh-b">';
  if (vivo) h += '<div class="jg-aviso ok jg-vivo" id="jgVivo"><div><b>🔄 Lançamento em conjunto.</b> Lista, times e partidas vão para o link sozinhos, somados aos dos outros administradores. <span>' + esc(VIVO.status) + '</span></div></div>';
  h += '<label class="jg-lb">Data do dia</label><input type="date" id="jgData" class="jg-in" value="' + esc(f.data) + '" data-jgch="fdata">';
  if (existe) h += '<div class="jg-aviso warn"><span>Já existe um dia em ' + fmtData(f.data) + '. Ao salvar, ele será substituído.</span><button class="jg-mini" data-jg="carregarExistente">Carregar o existente</button></div>';
  h += (JG.iaBanner ? JG.iaBanner() : '');
  h += '<button class="jg-btn jg-grande jg-ia" data-jg="iaAbrir">✨ Preencher com IA (foto das anotações)</button>';
  h += blocoChegada(f);
  h += '<div class="jg-bl"><div class="jg-bl-h"><b>👥 Times do dia</b><span class="jg-dica">opcional: já preenche as partidas</span></div><button type="button" class="jg-btn jg-grande jg-srt-btn" data-jg="sortear">🎲 Sortear times</button><div class="jg-dica">Ou escolha manualmente:</div>';
  LET.slice(0, f.nt).forEach(l => { h += '<div class="jg-trow"><b>Time ' + l + '</b><span class="jg-dica">' + f.times[l].length + '</span><button class="jg-mini" data-jg="sel" data-alvo="t' + l + '">Selecionar</button></div><div class="jg-chs">' + chips(f.times[l], 'sem jogadores') + '</div>'; });
  h += '<div class="jg-acoes" style="margin:.5rem 0 0">' + (f.nt < 4 ? '<button class="jg-mini" data-jg="maisTime">＋ Time ' + LET[f.nt] + '</button>' : '') + (f.nt > 2 && !f.times[LET[f.nt - 1]].length && !f.partidas.some(p => p.tA === LET[f.nt - 1] || p.tB === LET[f.nt - 1]) ? '<button class="jg-mini" data-jg="menosTime">Remover time ' + LET[f.nt - 1] + '</button>' : '') + '</div></div>';
  h += (f.chegada.length ? '<div class="jg-bl"><div class="jg-bl-h"><b>⏰ Chegaram antes das 7h15</b><span class="jg-dica">' + f.chegaram.length + '</span></div><div class="jg-chs">' + chips(f.chegaram) + '</div><div class="jg-dica">Preenchido pela lista de chegada.</div></div>' : blocoSel('⏰ Chegaram antes das 7h15 (jogam a 1ª partida)', 'chegaram', f.chegaram)) + blocoSel('🚫 Marcou e não foi (MEN, vale pelo dia)', 'men', f.men);
  h += '<div class="jg-bl"><div class="jg-bl-h"><b>Partidas do dia</b><span class="jg-dica">' + f.partidas.length + '</span></div>';
  if (!f.partidas.length) h += '<div class="jg-dica">Nenhuma partida ainda.</div>';
  f.partidas.forEach((p, i) => {
    h += '<div class="jg-p"><div class="jg-p-h"><b>Jogo ' + (i + 1) + '</b><span class="jg-res jr-' + (p.res || 'N') + '">' + esc(JG.resTxt(p.res, p)) + (p.wo ? ' (WO)' : '') + '</span><span class="jg-dica">' + (p.tA || 'A') + ' × ' + (p.tB || 'B') + ' · ' + (p.A || []).length + ' × ' + (p.B || []).length + ' jogadores</span>' + (p.pen ? '<span class="jg-dica">🥅 pênaltis: ' + (p.pen === 'A' ? p.tA || 'A' : p.tB || 'B') + '</span>' : '') + '</div>' + JG.obsPor(p) +
      '<div class="jg-acoes"><button class="jg-mini" data-jg="editarPartida" data-i="' + i + '">Editar</button><button class="jg-mini jg-perigo" data-jg="excluirPartida" data-i="' + i + '">Excluir</button></div></div>';
  });
  h += '<button class="jg-btn jg-grande" data-jg="novaPartida">＋ Nova partida</button></div>';
  h += '<div class="jg-erro" id="jgErro"></div></div>';
  return h + rod('<button class="jg-btn" data-jg="fechar">' + (vivo ? 'Fechar' : 'Cancelar') + '</button><button class="jg-btn jg-pri" data-jg="salvarDia">Salvar dia</button>');
};
JG.CHG.fdata = v => { const f = JG.form; if (!f.torneio && f.jt && f.novo && vivoPode()) return vivoMudarData(f, v); f.data = v; if (!f.torneio) { if (!f.original && !f.chegada.length) chegRecuperar(f); else if (f.chegTocada) chegGuardar(f); } desenhar(); };
JG.ACTS.carregarExistente = () => { const x = JG.dados.dias.find(y => y.data === JG.form.data); if (x) { JG.form = prepForm(clone(x)); JG.form.original = x.data; if (!x.torneio && vivoPode()) vivoPreparar(JG.form, x); chegRecuperar(JG.form); desenhar(); } };
JG.ACTS.excluirPartida = d => { if (confirm('Excluir o jogo ' + (+d.i + 1) + ' deste dia?')) { JG.form.partidas.splice(+d.i, 1); desenhar(); } };

JG.ACTS.salvarDia = async () => {
  const f = JG.form, err = m => { $('jgErro').textContent = m; };
  const tor = f.torneio;
  if (!dataValida(f.data)) return err(tor ? 'Informe a data dos jogos do torneio.' : 'Informe uma data válida.');
  if (tor) {
    if (f.data > dataLimite()) return err('A data pode ser de até ' + DIAS_A_FRENTE + ' dias à frente.');
    if (!tor.nome.trim()) return err('Dê um nome ao torneio.');
    if (timesDe(f).length < 2) return err('Escolha os jogadores de pelo menos dois times.');
    if (JG.dados.dias.some(x => x.data === f.data && x.data !== f.original)) return err('Já há um lançamento nesta data. Escolha outra data para o torneio.');
  }
  if (!tor && !f.partidas.length && !confirm(f.chegada.length ? 'Salvar o dia sem partidas? A lista de chegada fica guardada e você continua depois em "Lançar partidas do dia", na mesma data.' : 'Este dia não tem partidas. Salvar mesmo assim (só com 7h15, ZMV e MEN)?')) return;
  const sem = f.partidas.findIndex(p => !(p.A || []).length || !(p.B || []).length || !p.res);
  if (sem >= 0) return err('O jogo ' + (sem + 1) + ' precisa ter jogadores nos dois times e um resultado.');
  const dia = {data: f.data, chegaram: uniq(f.chegaram), men: uniq(f.men),
    partidas: f.partidas.map((p, i) => Object.assign((p.pen && p.res === 'E' && (tor ? p.fim : i === 0 && f.nt > 2)) ? {pen: p.pen} : {}, tor ? Object.assign({nA: nomeT(f, p.tA), nB: nomeT(f, p.tB)}, p.fim ? {fim: 1} : {}, p.golA ? {golA: p.golA} : {}, p.golB ? {golB: p.golB} : {}, p.wo ? {wo: 1} : {}) : {}, p.por ? {por: p.por} : {}, p.ed ? {ed: p.ed} : {}, {n: i + 1, tA: p.tA || 'A', tB: p.tB || 'B', A: p.A.slice(), B: p.B.slice(), res: p.res, zmv: uniq((p.zmv || []).filter(n => p.A.includes(n) || p.B.includes(n))), ev: limpaEv(p)}))};
  const tm = {}; LET.forEach(l => { const a = uniq(f.times[l] || []); if (a.length) tm[l] = a; });
  const dupl = uniq(LET.reduce((s, l) => s.concat(tm[l] || []), []).filter((n, i, a) => a.indexOf(n) !== i));
  if (dupl.length) return err('Jogador em dois times do dia: ' + dupl.join(', ') + '. Para um jogador trocar de time, ajuste só na partida.');
  if (Object.keys(tm).length) dia.times = tm;
  if (tor) {
    const gols = {}; LET.forEach(l => { const g = (tor.gols || {})[l]; if (g && tm[l]) gols[l] = g; });
    const conflito = uniq(Object.keys(gols).filter(l => LET.some(o => o !== l && (tm[o] || []).includes(gols[l]))).map(l => gols[l]));
    if (conflito.length) return err('Goleiro que também é jogador de outro time: ' + conflito.join(', ') + '.');
    dia.torneio = {nome: tor.nome.trim(), nomes: Object.assign({}, tor.nomes), gols, desp: (tor.desp || []).filter(Boolean)};
    const autor = tor.por || (f.original ? '' : JG.autorEu()); if (autor) dia.torneio.por = autor;
  }
  if (!tor && f.chegada.length && (f.chegTocada || f.chegBase !== '[]')) dia.chegada = chegLimpa(f.chegada);
  /* 1ª partida: com lista, adimplentes primeiro e depois a ordem de chegada; sem lista, quem chegou antes das 7h15 */
  const p1 = dia.partidas.length ? dia.partidas[0].A.concat(dia.partidas[0].B) : [];
  const devem = dia.chegada ? chegPrioridade(chegLinha(dia.chegada).map(e => e.n), +dia.data.slice(0, 4), 2 * chegPor()).slice(0, 2 * chegPor()) : dia.chegaram;
  const fora = p1.length ? devem.filter(n => !p1.includes(n)) : [];
  if (fora.length && !confirm((dia.chegada ? 'Pela prioridade (adimplentes e depois ordem de chegada), estes deveriam estar na 1ª partida: ' : 'Quem chega antes das 7h15 joga a 1ª partida, mas estes não estão nela: ') + fora.join(', ') + '. Salvar mesmo assim?')) return;
  const emConjunto = !tor && f.jt && vivoPode();
  const outro = JG.dados.dias.find(x => x.data === dia.data && x.data !== f.original && (!(emConjunto && f.novo) || x.torneio));
  if (outro && !confirm('Já existe um dia em ' + fmtData(dia.data) + '. Substituir?')) return;
  if (f.original && f.original !== dia.data) { JG.dados.dias = JG.dados.dias.filter(x => x.data !== f.original); JG.marcarDel(f.original); }
  if (emConjunto) {                                        // o dia é somado ao que já está no banco, nunca substituído às cegas
    carimbar(f); const movido = f.original && f.original !== dia.data, ant = vivoLer()[dia.data];
    vivoPor(dia.data, {dia: diaDoDoc(dia.data, f.jt.base), pendente: true, pub: !!((ant && ant.pub) || (f.original && !movido)), forcar: !ehVivo(f), em: Date.now()});
    registrarNomes(dia); JG.marcarMeta(); chegEsquecer(dia.data); if (f.original) chegEsquecer(f.original);
    f.fechado = true; JG.ano = +dia.data.slice(0, 4); JG.anoManual = true; fechar();
    const i = JG.dados.dias.findIndex(x => x.data === dia.data), local = JG.normalizar({dias: [diaDoDoc(dia.data, f.jt.base)]}).dias[0];
    if (i < 0) JG.dados.dias.push(local); else JG.dados.dias[i] = local;
    JG.dados.dias.sort((a, b) => a.data < b.data ? -1 : 1);
    await JG.persistir('Jogos: ' + fmtData(dia.data));
    let ok = false, msg = '';
    try { for (let t = 0; VIVO.rodando && t < 40; t++) await new Promise(r => setTimeout(r, 250)); VIVO.rodando = true; const r = await vivoSincronizar(dia.data); ok = !!r.ok; msg = r.msg || ''; }
    catch (e) { msg = e.rede ? 'sem internet; sobe quando a conexão voltar.' : (e.message || String(e)); }
    finally { VIVO.rodando = false; }
    JG.reaplicar();
    toast(ok ? '✅ Dia salvo e publicado' + JG.TXT.em : '⚠️ Salvo neste aparelho, mas não publicou: ' + msg, ok ? '#5aa81a' : '#f59e0b');
    return;
  }
  JG.dados.dias = JG.dados.dias.filter(x => x.data !== dia.data); JG.dados.dias.push(dia);
  JG.dados.dias.sort((a, b) => a.data < b.data ? -1 : 1);
  registrarNomes(dia); JG.marcarDia(dia.data); JG.marcarMeta(); chegEsquecer(dia.data); if (f.original) chegEsquecer(f.original);
  JG.ano = +dia.data.slice(0, 4); JG.anoManual = true; fechar();
  const r = await JG.persistir('Jogos: ' + fmtData(dia.data) + ' (' + dia.partidas.length + ' partida(s))');
  toast(r.ok ? '✅ Dia salvo e publicado' + JG.TXT.em : (r.motivo === 'sem-token' ? '💾 Dia salvo neste aparelho. ' + JG.TXT.conecte : '⚠️ Salvo neste aparelho, mas não publicou: ' + (r.msg || '')), r.ok ? '#5aa81a' : '#f59e0b');
};
function limpaEv(p){
  const ok = new Set((p.A || []).concat(p.B || [])), out = {};
  Object.keys(p.ev || {}).forEach(n => {
    if (!ok.has(n)) return; const e = p.ev[n], o = {};
    ['g', 'as', 'cam', 'caz', 'cav', 'cvi', 'gc'].forEach(k => { if (+e[k] > 0) o[k] = +e[k]; });
    if (Object.keys(o).length) out[n] = o;
  });
  return out;
}
/* observação de autoria: quem lançou fica gravado; se outro administrador mudar a partida, aparece também quem alterou */
JG.autorEu = () => String((JG.eu && JG.eu.jogador) || 'Administrador').slice(0, 40);
const autorConteudo = x => canonJ([x.tA || 'A', x.tB || 'B', (x.A || []).slice().sort(), (x.B || []).slice().sort(), x.res || '', x.pen || '', x.wo ? 1 : 0, x.fim ? 1 : 0, (x.zmv || []).slice().sort(), limpaEv(x), x.golA || '', x.golB || '']);
function autorMarcar(p, ant){
  if (!ant) { p.por = JG.autorEu(); return p; }
  if (ant.por) p.por = ant.por; if (ant.ed) p.ed = ant.ed;
  if (autorConteudo(ant) !== autorConteudo(p)) { const eu = JG.autorEu(); if (eu !== p.por) p.ed = eu; else delete p.ed; }
  return p;
}
function registrarNomes(dia){
  const todos = new Set(dia.chegaram.concat(dia.men, (dia.chegada || []).map(e => e.n)));
  Object.keys(dia.times || {}).forEach(l => dia.times[l].forEach(n => todos.add(n)));
  dia.partidas.forEach(p => p.A.concat(p.B).forEach(n => todos.add(n)));
  todos.forEach(n => { if (!JG.ehConvidado(n) && !JG.dados.jogadores[n]) JG.dados.jogadores[n] = {pos: JG.posDe(n)}; });
}

/* ══ lançamento em conjunto: o dia vai para o banco sozinho e soma o que cada administrador lança ══ */
const VIVO_LS = 'parebas_vivo', VIVO_ESPERA = 2500;
const canonJ = o => JSON.stringify(o, (k, v) => (v && typeof v === 'object' && !Array.isArray(v)) ? Object.keys(v).sort().reduce((r, x) => { r[x] = v[x]; return r; }, {}) : v);
const novoId = () => 'p' + Date.now().toString(36) + Math.random().toString(36).slice(2, 7);
const vivoPode = () => !!(JG.eu && JG.eu.admin && JG.sbRpc);
/* vale ao vivo: o dia aberto em "Lançar partidas do dia" e o de hoje aberto em "Editar"; dias antigos seguem o Salvar */
const ehVivo = f => !!(f && f.jt && !f.torneio && vivoPode() && dataValida(f.data) && (f.novo || f.data === hoje()) && !JG.dados.dias.some(x => x.data === f.data && x.torneio));
const completa = p => !!((p.A || []).length && (p.B || []).length && p.res);
const ordPartida = (a, b) => (a.c || 0) - (b.c || 0) || (a.id < b.id ? -1 : a.id > b.id ? 1 : 0);
const docVazio = () => ({it: {}, ordem: [], k: {}, ord: 0});
const temItens = d => Object.keys(d.it).length > 0;
const canonDoc = d => canonJ({it: d.it, ordem: d.ordem, k: d.k, ord: d.ord});
const idsAntigos = l => (l || []).forEach((p, i) => { if (!p.id) { p.id = 'j' + i; p.c = i + 1; } });
/* o dia vira uma relação plana de itens (chegada, times, 7h15, MEN e partidas), cada um com a hora da última alteração */
function docDe(dia){
  const d = docVazio(), it = d.it; if (!dia) return d;
  (dia.chegada || []).forEach(e => { it['c|' + e.n] = Object.assign({}, e.h ? {h: e.h} : {}, e.a ? {a: 1} : {}, e.g ? {g: 1} : {}); d.ordem.push(e.n); });
  Object.keys(dia.times || {}).forEach(l => (dia.times[l] || []).forEach(n => { it['t|' + n] = l; }));
  (dia.men || []).forEach(n => { it['m|' + n] = 1; });
  if (!(dia.chegada || []).length) (dia.chegaram || []).forEach(n => { it['g|' + n] = 1; });
  (dia.partidas || []).forEach((p, i) => { const q = partidaSalva(p); if (!q.id) { q.id = 'j' + i; q.c = i + 1; } it['p|' + q.id] = q; });
  const s = dia.sync || {}; d.k = Object.assign({}, s.k); d.ord = s.ord || 0;
  return d;
}
function partidaSalva(p){
  return Object.assign((p.pen && p.res === 'E') ? {pen: p.pen} : {}, p.id ? {id: p.id, c: p.c} : {}, p.por ? {por: p.por} : {}, p.ed ? {ed: p.ed} : {}, {tA: p.tA || 'A', tB: p.tB || 'B', A: (p.A || []).slice(), B: (p.B || []).slice(), res: p.res || '',
    zmv: uniq((p.zmv || []).filter(n => (p.A || []).includes(n) || (p.B || []).includes(n))), ev: limpaEv(p)});
}
function darIds(f){ f.partidas.forEach((p, i) => { if (!p.id) { p.id = novoId(); p.c = Date.now() + i; } }); }
function docDoForm(f){
  const comLista = f.chegada.length && (f.chegTocada || f.chegBase !== '[]');
  darIds(f);
  const tm = {}; LET.forEach(l => { const a = uniq(f.times[l] || []); if (a.length) tm[l] = a; });
  return docDe({chegada: comLista ? chegLimpa(f.chegada) : [], chegaram: f.chegaram, men: f.men, times: tm, partidas: f.partidas.filter(completa)});
}
function diaDoDoc(data, d){
  const dia = {data, chegaram: [], men: [], partidas: []}, tm = {}, ch = [];
  d.ordem.forEach(n => { const e = d.it['c|' + n]; if (e) ch.push(Object.assign({n, h: e.h || ''}, e.a ? {a: 1} : {}, e.g ? {g: 1} : {})); });
  Object.keys(d.it).forEach(k => { const t = k[0], n = k.slice(2);
    if (t === 't') (tm[d.it[k]] = tm[d.it[k]] || []).push(n); else if (t === 'm') dia.men.push(n); else if (t === 'g') dia.chegaram.push(n); });
  dia.partidas = Object.keys(d.it).filter(k => k[0] === 'p').map(k => d.it[k]).sort(ordPartida).map((p, i) => Object.assign({}, p, {n: i + 1}));
  if (ch.length) { dia.chegada = ch; dia.chegaram = uniq(ch.filter(e => chegAntes(e) && !JG.ehConvidado(e.n)).map(e => e.n)); }
  if (Object.keys(tm).length) dia.times = tm;
  if (Object.keys(d.k).length || d.ord) dia.sync = {k: d.k, ord: d.ord};
  return dia;
}
function inserirPorHora(ordem, nomes, it){
  nomes.forEach(n => { const e = it['c|' + n]; let j = e.h ? ordem.findIndex(m => { const x = it['c|' + m]; return !!x.g === !!e.g && x.h && x.h > e.h; }) : -1; if (j < 0) ordem.push(n); else ordem.splice(j, 0, n); });
  return ordem;
}
/* junta o que está neste aparelho com o que está no banco: em cada item vale a alteração mais recente */
function juntar(loc, rem){
  const out = docVazio();
  /* partida gravada sem identificador (app antigo em outro aparelho): reconhece pelo conteúdo para não duplicar */
  const sig = p => canonJ([p.tA, p.tB, p.A.slice().sort(), p.B.slice().sort(), p.res, p.ev]);
  const meus = Object.keys(loc.it).filter(k => k[0] === 'p' && !rem.it[k]);
  Object.keys(rem.it).filter(k => /^p\|j\d+$/.test(k) && !loc.it[k]).forEach(k => {
    const i = meus.findIndex(m => sig(loc.it[m]) === sig(rem.it[k])); if (i < 0) return;
    const m = meus.splice(i, 1)[0]; rem = Object.assign({}, rem, {it: Object.assign({}, rem.it, {[m]: loc.it[m]})}); delete rem.it[k];
  });
  new Set([].concat(Object.keys(rem.it), Object.keys(loc.it), Object.keys(rem.k), Object.keys(loc.k))).forEach(key => {
    const a = loc.k[key] || 0, b = rem.k[key] || 0;
    let v = a > b ? loc.it[key] : b > a ? rem.it[key] : (rem.it[key] !== undefined ? rem.it[key] : loc.it[key]);
    /* quem lançou não se perde quando um aparelho com a versão anterior regrava o dia */
    if (key[0] === 'p' && v && !v.por) { const autor = (loc.it[key] || {}).por || (rem.it[key] || {}).por; if (autor) v = Object.assign({por: autor}, v); }
    if (v !== undefined) out.it[key] = v;
    if (a || b) out.k[key] = Math.max(a, b);
  });
  out.ord = Math.max(loc.ord, rem.ord);
  const base = loc.ord > rem.ord ? loc : rem, outro = base === loc ? rem : loc, tem = n => out.it['c|' + n] !== undefined;
  out.ordem = base.ordem.filter(tem);
  inserirPorHora(out.ordem, outro.ordem.filter(n => tem(n) && !out.ordem.includes(n)), out.it);
  return out;
}
/* compara o formulário com a última situação conhecida e carimba o que este administrador mudou */
function carimbar(f){
  const v = f.jt, base = v.base, atual = docDoForm(f), agora = Date.now(); let mudou = false;
  new Set(Object.keys(base.it).concat(Object.keys(atual.it))).forEach(key => {
    if (canonJ(base.it[key]) === canonJ(atual.it[key])) return;
    v.k[key] = Math.max(agora, (v.k[key] || 0) + 1); mudou = true;
  });
  const esperado = inserirPorHora(base.ordem.filter(n => atual.it['c|' + n]), atual.ordem.filter(n => !base.it['c|' + n]), atual.it);
  if (canonJ(esperado) !== canonJ(atual.ordem)) { v.ord = Math.max(agora, v.ord + 1); mudou = true; }
  atual.k = Object.assign({}, v.k); atual.ord = v.ord; v.base = atual;
  return mudou;
}
/* leva para o formulário o que veio do banco, sem mexer em partida ainda incompleta */
function docParaForm(f, d){
  const dia = diaDoDoc(f.data, d);
  if (d.ordem.length || f.jt.base.ordem.length) { f.chegada = chegLimpa(dia.chegada || []); if (f.chegada.length) f.chegTocada = true; }
  LET.forEach(l => { const novo = (dia.times || {})[l] || [], tinha = (f.times[l] || []).filter(n => novo.includes(n)); f.times[l] = tinha.concat(novo.filter(n => !tinha.includes(n))); });
  f.men = f.men.filter(n => dia.men.includes(n)).concat(dia.men.filter(n => !f.men.includes(n)));
  if (f.chegada.length) chegDerivar(f); else f.chegaram = f.chegaram.filter(n => dia.chegaram.includes(n)).concat(dia.chegaram.filter(n => !f.chegaram.includes(n)));
  const prontas = dia.partidas.map(p => Object.assign({}, p));
  f.partidas.forEach((p, i) => { if (!completa(p)) prontas.splice(Math.min(i, prontas.length), 0, p); }); f.partidas = prontas;
  let nt = f.nt; LET.forEach((l, i) => { if (f.times[l].length) nt = Math.max(nt, i + 1); }); f.partidas.forEach(p => { nt = Math.max(nt, LET.indexOf(p.tA) + 1, LET.indexOf(p.tB) + 1); }); f.nt = nt;
}
function vivoPreparar(f, x){
  const s = (x && x.sync) || {}; delete f.sync; idsAntigos(f.partidas);
  f.jt = {k: Object.assign({}, s.k), ord: s.ord || 0, base: docVazio()};
  const d = docDoForm(f); d.k = Object.assign({}, f.jt.k); d.ord = f.jt.ord; f.jt.base = d;
}
const vivoLer = () => { try { return JSON.parse(localStorage.getItem(VIVO_LS) || '{}') || {}; } catch (e) { return {}; } };
const vivoEscrever = o => { try { localStorage.setItem(VIVO_LS, JSON.stringify(o)); } catch (e) {} };
const vivoPor = (data, st) => { const o = vivoLer(); if (st) o[data] = st; else delete o[data];
  Object.keys(o).forEach(k => { if (!o[k].pendente && (Date.now() - (o[k].em || 0)) > 3 * 864e5) delete o[k]; }); vivoEscrever(o); };
/* formulário de uma data: se já houver lançamento nela, abre o que existe (é assim que o segundo administrador entra) */
function vivoAbrir(data){
  const x = JG.dados.dias.find(y => y.data === data && !y.torneio), f = x ? prepForm(clone(x)) : diaVazio(); f.data = data;
  if (!vivoPode()) return chegRecuperar(f);
  if (x) f.original = data;
  const st = vivoLer()[data];
  f.novo = true; f.criado = !x && !(st && st.pub);   // criado = o dia começou neste aparelho, nesta tela
  vivoPreparar(f, x);
  if (st && st.pendente) { const m = juntar(docDe(st.dia), f.jt.base); docParaForm(f, m); m.k = Object.assign({}, m.k); f.jt.k = Object.assign({}, m.k); f.jt.ord = m.ord; const b = docDoForm(f); b.k = m.k; b.ord = m.ord; f.jt.base = b; if (f.chegada.length) f.chegRec = true; }
  else if (!st) chegRecuperar(f);
  return f;
}
const VIVO = {cache: null, rodando: false, timer: null, status: ''};
function vivoStatus(t){ if (t !== undefined) VIVO.status = t; const el = $('jgVivo'); if (el) el.querySelector('span').textContent = VIVO.status; }
const formAberto = () => !!(JG.form && !JG.form.fechado && JG.ui.tela && modal().classList.contains('open'));
const digitando = () => { const a = document.activeElement; return ['dia', 'chegLista'].includes(JG.ui.tela) && !!(a && $('jgSheet').contains(a) && /^(INPUT|SELECT|TEXTAREA)$/.test(a.tagName) && a.type !== 'checkbox'); };
/* guarda no aparelho o que acabou de ser lançado (vale também sem internet) */
function vivoAnotar(f){
  if (!ehVivo(f)) return;
  if (!carimbar(f)) return;
  const d = f.jt.base, ant = vivoLer()[f.data];
  if (!temItens(d) && !(ant && ant.pub) && !f.original) return;
  vivoPor(f.data, {dia: diaDoDoc(f.data, d), pendente: true, pub: !!((ant && ant.pub) || f.original), em: Date.now()});
}
async function vivoBaixar(){
  const r = await JG.sbRpc('carregar', {rev: VIVO.cache ? VIVO.cache.rev : null});
  if (!(r.eu && r.eu.admin)) throw new Error('Entre novamente como administrador para enviar o lançamento.');
  if (!r.igual) { const n = JG.normalizar(r); VIVO.cache = {rev: r.rev, dias: n.dias.reduce((o, x) => { o[x.data] = x; return o; }, {}), versoes: r.versoes || {}}; }
  return VIVO.cache;
}
/* uma data: baixa o que está no banco, junta com o que há aqui e devolve o resultado */
async function vivoSincronizar(data){
  const c = await vivoBaixar(), rem = c.dias[data] || null;
  const aqui = formAberto() && JG.form.data === data && ehVivo(JG.form) ? JG.form : null;
  if (aqui) vivoAnotar(aqui);
  const f = aqui && !digitando() ? aqui : null;           // com um campo em edição, envia mas não mexe na tela
  const st = vivoLer()[data] || (f ? {dia: diaDoDoc(data, f.jt.base), pendente: false, pub: !!f.original} : null);
  if (!st) return {ok: true};
  if (rem && rem.torneio) return {ok: false, msg: 'Há um torneio nessa data.'};
  if (!rem && st.pub && !st.forcar) {               // apagado ou mudado de data por outro administrador: não recria
    vivoPor(data, null); chegEsquecer(data); JG.dados.dias = JG.dados.dias.filter(x => x.data !== data); JG.salvarCache();
    if (f) { f.fechado = true; fechar(); toast('Este lançamento foi excluído ou mudou de data em outro aparelho.', '#f59e0b'); }
    JG.reaplicar(); return {ok: false, excluido: true};
  }
  const loc = docDe(st.dia), R = docDe(rem), m = juntar(loc, R);
  if (aqui) { if (!rem) aqui.jt.enviou = true; else if (!aqui.jt.enviou) aqui.criado = false; }
  if (f) {
    const antes = canonDoc(f.jt.base);
    docParaForm(f, m); f.jt.k = Object.assign({}, m.k); f.jt.ord = m.ord; const b = docDoForm(f); b.k = Object.assign({}, m.k); b.ord = m.ord; f.jt.base = b;
    if (rem) { f.original = data; }
    if (canonDoc(f.jt.base) !== antes) {
      if (JG.ui.tela === 'dia' || JG.ui.tela === 'chegLista') JG.redesenhar();
      if (canonDoc(m) !== canonDoc(loc)) toast('🔄 Atualizado com o lançamento de outro administrador', '#1B4E8C');
    }
  }
  const dia = diaDoDoc(data, m), precisa = (!rem && temItens(m)) || (!!rem && canonDoc(m) !== canonDoc(R));
  if (precisa) {
    registrarNomesVivo(dia);
    const r = await JG.sbRpc('gravar', {dias: [{dia, versao: c.versoes[data] || null}]});
    c.dias[data] = dia; c.versoes[data] = (r.versoes || {})[data]; JG.vers = JG.vers || {}; JG.vers[data] = c.versoes[data];
    c.rev = r.rev === c.rev + 1 ? r.rev : null;     // se outro gravou no meio, baixa tudo de novo na próxima volta
    VIVO.enviado = agoraHM(); if (aqui) aqui.chegRec = false;
  }
  const agora = vivoLer()[data], mudouNoMeio = !!(agora && agora.pendente && canonDoc(docDe(agora.dia)) !== canonDoc(loc));
  if (!mudouNoMeio) { if (precisa || rem) { vivoPor(data, {dia, pendente: false, pub: true, em: Date.now()}); chegEsquecer(data); } else vivoPor(data, null); }
  else if (precisa || rem) { agora.pub = true; vivoPor(data, agora); }
  if (precisa || rem) {
    const i = JG.dados.dias.findIndex(x => x.data === data), novo = JG.normalizar({dias: [dia]}).dias[0];
    if (i < 0 || canonJ(JG.dados.dias[i]) !== canonJ(novo)) {
      if (i < 0) { JG.dados.dias.push(novo); JG.dados.dias.sort((a, b) => a.data < b.data ? -1 : 1); } else JG.dados.dias[i] = novo;
      JG.salvarCache(); if (!formAberto()) JG.reaplicar();
    }
  }
  return {ok: true, gravou: precisa};
}
function registrarNomesVivo(dia){
  const antes = Object.keys(JG.dados.jogadores).length;
  registrarNomes(dia);
  if (Object.keys(JG.dados.jogadores).length !== antes) JG.marcarMeta();
  if (JG.pend.meta) setTimeout(() => JG.sincronizar('Cadastro: jogadores novos'), 0);   // cadastro novo sobe junto, para os outros verem a posição
}
async function vivoCiclo(){
  if (VIVO.rodando) { vivoAgendar(); return; }
  if (!vivoPode() || document.hidden) return;
  if (formAberto()) vivoAnotar(JG.form);
  const datas = Object.keys(vivoLer()).filter(d => vivoLer()[d].pendente);
  if (formAberto() && ehVivo(JG.form) && !datas.includes(JG.form.data)) datas.push(JG.form.data);
  if (!datas.length) return;
  VIVO.rodando = true;
  try {
    for (const d of datas) { const r = await vivoSincronizar(d); if (r.msg) vivoStatus(r.msg); else vivoStatus(VIVO.enviado ? 'Último envio às ' + VIVO.enviado + '.' : ''); }
  } catch (e) {
    vivoStatus(e.rede ? 'Sem internet: guardado neste aparelho, sobe quando a conexão voltar.' : 'Não enviou: ' + (e.message || e));
  } finally { VIVO.rodando = false; }
}
function vivoAgendar(ms){ clearTimeout(VIVO.timer); VIVO.timer = setTimeout(vivoCiclo, ms === undefined ? VIVO_ESPERA : ms); }
['click', 'change'].forEach(ev => document.addEventListener(ev, e => { if (formAberto() && $('jgSheet').contains(e.target)) vivoAgendar(); }, true));
setInterval(vivoCiclo, 5000);
document.addEventListener('visibilitychange', () => { if (document.hidden) { if (formAberto()) vivoAnotar(JG.form); } else vivoAgendar(200); });
window.addEventListener('pagehide', () => { if (formAberto()) vivoAnotar(JG.form); });
/* ao fechar a tela do lançamento, o que falta sobe na hora */
JG.aoFechar = () => {
  const f = JG.form; if (!f || f.fechado || !JG.ui.tela) return;
  if (ehVivo(f)) { vivoAnotar(f); vivoAgendar(100); }
  f.fechado = true;
};
function vivoMudarData(f, v){
  if (!dataValida(v)) { f.data = v; return desenhar(); }
  if (v === f.data) return;
  const outro = JG.dados.dias.find(x => x.data === v), tem = temItens(docDoForm(f));
  if (!tem || !f.criado) {                                 // dia que já existia fica como está: só abre a outra data
    vivoAnotar(f); JG.form = vivoAbrir(v); desenhar(); return vivoAgendar(100);
  }
  if (outro) { alert('Já existe um lançamento em ' + fmtData(v) + '. Para mexer nele, feche esta tela e abra em Jogos do ano, botão Editar.'); return desenhar(); }
  const antiga = f.data;
  if (vivoNoLink(f) && !confirm('O que já foi lançado em ' + fmtData(antiga) + ' passa para ' + fmtData(v) + '. Continuar?')) return desenhar();
  vivoAnotar(f); vivoSair(f); f.data = v;
  vivoPor(v, {dia: diaDoDoc(v, f.jt.base), pendente: true, pub: false, em: Date.now()});
  desenhar(); vivoAgendar(100);
}
const vivoNoLink = f => !!(((vivoLer()[f.data] || {}).pub) || f.original);
function vivoSair(f){
  const antiga = f.data, noLink = vivoNoLink(f);
  vivoPor(antiga, null); chegEsquecer(antiga); f.original = null;
  if (noLink) { JG.dados.dias = JG.dados.dias.filter(x => x.data !== antiga); JG.marcarDel(antiga); if (VIVO.cache) VIVO.cache.rev = null; JG.persistir('Jogos: lançamento movido de ' + fmtData(antiga)); }
}
/* a leitura por IA pode trazer outra data: devolve o motivo quando não dá para mudar */
JG.vivoTrocarData = (f, data) => {
  if (!(f.jt && f.novo && !f.torneio && vivoPode()) || data === f.data) return '';
  if (JG.dados.dias.some(x => x.data === data)) return 'Já existe um lançamento em ' + fmtData(data) + '. Troque primeiro a data na tela do dia, para abrir esse lançamento.';
  if (f.criado) vivoSair(f); else { vivoAnotar(f); f.original = null; }
  f.jt = {k: {}, ord: 0, base: docVazio()}; f.criado = true; return '';
};

/* ══ Seletor de jogadores ══ */
function listaOrdenada(){
  const dias = JG.dados.dias.slice().sort((a, b) => a.data < b.data ? 1 : -1).slice(0, 2), rec = new Set();
  dias.forEach(d => (d.partidas || []).forEach(p => (p.A || []).concat(p.B || []).forEach(n => rec.add(n))));
  const r = JG.roster(); return {rec: r.filter(n => rec.has(n)), outros: r.filter(n => !rec.has(n))};
}
const alvoArr = alvo => alvo === 'chegada' ? JG.sort.lista : /^t[A-D]$/.test(alvo) ? JG.form.times[alvo[1]] : (alvo === 'A' || alvo === 'B' || alvo === 'pzmv') ? JG.mf[alvo === 'pzmv' ? 'zmv' : alvo] : JG.form[alvo];
JG.ACTS.sel = d => {
  const alvo = d.alvo, tit = {chegaram: 'Chegaram antes das 7h15', pzmv: 'Zaga menos vazada da partida', men: 'Marcou e não foi', A: 'Jogadores do Time ' + (JG.mf && JG.mf.tA), B: 'Jogadores do Time ' + (JG.mf && JG.mf.tB)}[alvo] || 'Time ' + alvo[1] + ' do dia';
  ir('pick', {alvo, tit});
};
SC.pick = p => {
  const arr = alvoArr(p.alvo), eTime = /^t[A-D]$/.test(p.alvo), bloq = new Set(p.alvo === 'A' ? JG.mf.B : p.alvo === 'B' ? JG.mf.A : eTime ? LET.filter(l => l !== p.alvo[1]).reduce((s, l) => s.concat(JG.form.times[l]), []) : []);
  const letraLado = p.alvo === 'A' ? JG.mf.tA : p.alvo === 'B' ? JG.mf.tB : '';
  let {rec, outros} = listaOrdenada();
  if (p.alvo === 'pzmv') { const jogam = new Set(JG.mf.A.concat(JG.mf.B)); rec = rec.filter(n => jogam.has(n)); outros = outros.filter(n => jogam.has(n)); if (!jogam.size) outros = []; }
  const lin = n => '<label class="jg-li' + (bloq.has(n) ? ' dis' : '') + '" data-nome="' + esc(norm(n)) + '"><input type="checkbox" data-jg="tg" data-n="' + esc(n) + '"' + (arr.includes(n) ? ' checked' : '') + (bloq.has(n) ? ' disabled' : '') + '>' + (p.alvo === 'chegada' ? '<b class="jg-ord">' + (arr.includes(n) ? arr.indexOf(n) + 1 : '') + '</b>' : '') + '<span>' + esc(n) + '</span><em>' + esc(JG.posDe(n)) + '</em>' + (bloq.has(n) ? '<small>' + (eTime ? 'no time ' + donoRoster(n) : 'no outro time') + '</small>' : (letraLado && donoRoster(n) && donoRoster(n) !== letraLado ? '<small>do time ' + donoRoster(n) + '</small>' : '')) + '</label>';
  let h = cab(p.tit, '<span class="jg-dica" id="jgCont">' + arr.length + ' selecionado(s)</span>') + '<div class="jg-sh-b">';
  h += '<input type="search" class="jg-in" placeholder="Buscar jogador…" data-jgin="busca" autocomplete="off">';
  if (p.alvo === 'A' || p.alvo === 'B' || eTime || p.alvo === 'chegada') {
    h += '<div class="jg-gr">Convidados (jogaram só neste dia)</div>' + arr.filter(JG.ehConvidado).map(n => '<label class="jg-li" data-nome="convidado"><input type="checkbox" data-jg="tg" data-n="' + esc(n) + '" checked>' + (p.alvo === 'chegada' ? '<b class="jg-ord">' + (arr.indexOf(n) + 1) + '</b>' : '') + '<span>' + esc(n) + '</span><em>—</em></label>').join('') + '<button class="jg-btn" data-jg="addConv">＋ Convidado</button>';
  }
  if (eTime && !JG.form.torneio && JG.form.chegada.length) {
    const nomes = JG.form.chegada.map(e => e.n).filter(n => !(JG.ehConvidado(n) && arr.includes(n)));
    rec = rec.filter(n => !nomes.includes(n)); outros = outros.filter(n => !nomes.includes(n));
    const pos = n => { const i = chegLinha(JG.form.chegada).findIndex(e => e.n === n); return i < 0 ? 'G' : i + 1; };
    h += '<div class="jg-gr">Lista de chegada, na ordem</div>' + nomes.map(n => lin(n).replace('data-nome="', 'data-ord="' + pos(n) + '" data-nome="').replace(esc(n) + '</span>', pos(n) + (pos(n) === 'G' ? '' : 'º') + ' · ' + esc(n) + '</span>')).join('');
  }
  if (rec.length) h += '<div class="jg-gr">Jogaram nos últimos dias</div>' + rec.map(lin).join('');
  h += '<div class="jg-gr">Todos os jogadores</div>' + outros.map(lin).join('');
  h += '<details class="jg-novo"><summary>＋ Novo jogador</summary><input class="jg-in" id="jgNovoNome" placeholder="Nome (como no dashboard)"><select class="jg-in" id="jgNovoPos"><option>ATA</option><option selected>MEI</option><option>ALA</option><option>ZAG</option><option>GOL</option></select><button class="jg-btn jg-pri" data-jg="addJog">Adicionar e selecionar</button><div class="jg-erro" id="jgErro"></div></details></div>';
  return h + rod('<button class="jg-btn jg-pri jg-grande" data-jg="voltar">Concluir</button>');
};
JG.CHG.busca = v => {
  const q = norm(v); document.querySelectorAll('#jgSheet .jg-li').forEach(l => { l.style.display = (!q || l.dataset.nome.includes(q)) ? '' : 'none'; });
};
JG.ACTS.tg = (d, b) => {
  const arr = alvoArr(JG.ui.params.alvo), i = arr.indexOf(d.n);
  if (b.checked && i < 0) arr.push(d.n); else if (!b.checked && i >= 0) arr.splice(i, 1);
  const c = $('jgCont'); if (c) c.textContent = arr.length + ' selecionado(s)';
  document.querySelectorAll('#jgSheet .jg-li .jg-ord').forEach(o => { const k = arr.indexOf(o.parentNode.querySelector('input').dataset.n); o.textContent = k >= 0 ? k + 1 : ''; });
};
JG.ACTS.addConv = () => {
  const usados = [];
  if (JG.form) { Object.keys(JG.form.times || {}).forEach(l => usados.push(...JG.form.times[l])); }
  if (JG.mf) usados.push(...JG.mf.A, ...JG.mf.B);
  if (JG.ui.params.alvo === 'chegada') usados.push(...JG.sort.lista);
  if (JG.form && JG.form.chegada) usados.push(...JG.form.chegada.map(e => e.n));
  const arr = alvoArr(JG.ui.params.alvo); arr.push(JG.proxConvidado(usados)); desenhar();
};
// checkbox: o clique já alterna; o delegado dispara no click do input
JG.ACTS.addJog = () => {
  const nome = (($('jgNovoNome') || {}).value || '').replace(/\s+/g, ' ').trim(), pos = ($('jgNovoPos') || {}).value || 'MEI';
  if (nome.length < 2) { $('jgErro').textContent = 'Digite o nome do jogador.'; return; }
  const c = JG.canon(nome), existe = JG.roster().some(x => norm(x) === norm(c));
  if (!JG.dados.jogadores[c]) { JG.dados.jogadores[c] = {pos: existe ? JG.posDe(c) : pos}; JG.marcarMeta(); }
  const arr = alvoArr(JG.ui.params.alvo); if (!arr.includes(c)) arr.push(c);
  desenhar();
};

/* ══ Partida ══ */
// Rotação: o 1º jogo é A x B; quem vence (ou ganha nos pênaltis se empatar) fica para o 2º jogo contra C.
// Depois, o time que entrou no jogo anterior joga de novo (mesmo se perdeu) contra o próximo da fila.
function proxPar(f){
  const P = f.partidas, L = LET.slice(0, f.nt);
  if (f.nt < 3 || !P.length) return ['A', 'B'];
  const t1 = [P[0].tA || 'A', P[0].tB || 'B'];
  const s = P[0].res === 'A' ? t1[0] : P[0].res === 'B' ? t1[1] : P[0].pen === 'B' ? t1[1] : t1[0], l = s === t1[0] ? t1[1] : t1[0];
  let fila = L.filter(x => !t1.includes(x)).concat([l]), fica = s;
  for (let k = 1; k < P.length; k++) {
    const a = P[k].tA || 'A', b = P[k].tB || 'B', ent = fica === a ? b : fica === b ? a : (fila.includes(b) ? b : a);
    fila = fila.filter(x => x !== ent); if (!fila.includes(fica)) fila.push(fica); fica = ent;
  }
  return [fica, fila[0]];
}
JG.ACTS.maisTime = () => { if (JG.form.nt < 4) JG.form.nt++; desenhar(); };
JG.ACTS.menosTime = () => { if (JG.form.nt > 2) JG.form.nt--; desenhar(); };
JG.ACTS.novaPartida = () => {
  const f = JG.form, par = proxPar(f), tA = par[0], tB = par[1];
  darIds(f);
  JG.mf = {idx: -1, vistos: f.partidas.map(p => p.id), pen: '', sug: f.partidas.length > 0 && f.nt > 2, tA, tB, A: f.times[tA].slice(), B: f.times[tB].filter(n => !f.times[tA].includes(n)), res: '', zmv: [], ev: {}, evt: null, msg: '', erro: ''}; ir('partida');
};
JG.ACTS.letra = d => {
  const m = JG.mf, lado = d.lado, outro = lado === 'A' ? 'B' : 'A', L = d.l;
  if (m['t' + outro] === L) return;
  m['t' + lado] = L; const ros = JG.form.times[L];
  if (ros.length) m[lado] = ros.filter(n => !m[outro].includes(n));
  m.erro = ''; desenhar();
};
JG.ACTS.editarPartida = d => { darIds(JG.form); const p = JG.form.partidas[+d.i]; JG.mf = {idx: +d.i, id: p.id, c: p.c, orig: clone(p), wo: p.wo || 0, golA: p.golA || '', golB: p.golB || '', fim: p.fim || 0, pen: p.pen || '', sug: false, tA: p.tA || 'A', tB: p.tB || 'B', A: p.A.slice(), B: p.B.slice(), res: p.res || '', zmv: (p.zmv || []).slice(), ev: clone(p.ev || {}), evt: null, msg: '', erro: ''}; ir('partida'); };
const EVN = {g: ['⚽', 'Gol'], gc: ['🙃', 'Gol contra'], cam: ['🟨', 'Cartão amarelo'], caz: ['🟦', 'Cartão azul'], cav: ['🟥', 'Cartão vermelho']};
function tokensEv(n){
  const e = JG.mf.ev[n] || {}, t = [];
  [['g', '⚽'], ['as', '🅰'], ['gc', '🙃'], ['cam', '🟨'], ['caz', '🟦'], ['cav', '🟥']].forEach(([k, ic]) => { if (+e[k] > 0) t.push('<button class="jg-tk" data-jg="evMenos" data-n="' + esc(n) + '" data-k="' + k + '" title="Tocar remove 1">' + ic + e[k] + (k === 'cav' && +e.cvi ? ' (2º CA)' : '') + '</button>'); });
  return t.length ? '<span class="jg-ch jg-chev"><b>' + esc(n) + '</b> ' + t.join('') + '</span>' : '';
}
function placarMF(){ return JG.placar({A: JG.mf.A, B: JG.mf.B, ev: JG.mf.ev, wo: JG.mf.wo, res: JG.mf.res}); }
const evInfo = k => k === 'cvi' ? ['🟥', 'Vermelho indireto (2º amarelo)'] : (k === 'cav' && JG.form.torneio) ? ['🟥', 'Vermelho direto'] : EVN[k];
JG.ACTS.wo = () => { JG.mf.wo = JG.mf.wo ? 0 : 1; if (JG.mf.wo) { JG.mf.ev = {}; JG.mf.zmv = []; JG.mf.evt = null; if (JG.mf.res === 'E') { JG.mf.res = ''; JG.mf.pen = ''; } } desenhar(); };
SC.partida = () => {
  const m = JG.mf, [ga, gb] = placarMF(), e = m.evt;
  let h = cab((m.fim ? '🏆 Final' : 'Jogo ' + (m.idx >= 0 ? m.idx + 1 : JG.form.partidas.length + 1)) + ' · ' + nomeT(JG.form, m.tA) + ' × ' + nomeT(JG.form, m.tB)) + '<div class="jg-sh-b">';
  const lado = (ld, cls) => {
    const letra = m['t' + ld], outra = m['t' + (ld === 'A' ? 'B' : 'A')], nt = JG.form.nt, ros = JG.form.times[letra] || [];
    const emprest = n => { const o = donoRoster(n); return o && o !== letra ? o : ''; };
    const ausentes = ros.filter(n => !m.A.includes(n) && !m.B.includes(n));
    return '<div class="jg-bl ' + cls + '"><div class="jg-bl-h"><b>' + esc(nomeT(JG.form, letra)) + '</b><span class="jg-dica">' + m[ld].length + '</span><button class="jg-mini" data-jg="sel" data-alvo="' + ld + '">Selecionar</button></div>' +
      (JG.form.torneio ? '<label class="jg-dica" style="display:block;margin-bottom:.4rem">🧤 Goleiro<select class="jg-in" data-jgch="golP" data-lado="' + ld + '">' + opcoesGol(m[ld].includes(m['gol' + ld]) ? m['gol' + ld] : '', []) + '</select></label>' : '') +
      (nt > 2 && !JG.form.torneio ? '<div class="jg-letras">' + LET.slice(0, nt).map(l => '<button class="jg-lt' + (l === letra ? ' on' : '') + '"' + (l === outra ? ' disabled' : '') + ' data-jg="letra" data-lado="' + ld + '" data-l="' + l + '">' + l + '</button>').join('') + '</div>' : '') +
      '<div class="jg-chs">' + (m[ld].length ? m[ld].map(n => '<span class="jg-ch' + (emprest(n) ? ' jg-emp' : '') + '">' + esc(n) + (emprest(n) ? ' <small>↔ ' + emprest(n) + '</small>' : '') + '</span>').join('') : '<span class="jg-dica">ninguém</span>') + '</div>' +
      (ausentes.length ? '<div class="jg-dica" style="margin-top:.3rem">Do time ' + letra + ' fora desta partida: ' + ausentes.map(esc).join(', ') + '</div>' : '') + '</div>';
  };
  if (m.sug) h += '<div class="jg-dica">Sugestão pela rotação: Time ' + m.tA + ' × Time ' + m.tB + '. Você pode trocar as letras.</div>';
  h += lado('A', 'jg-blA') + lado('B', 'jg-blB');
  h += '<div class="jg-bl"><div class="jg-bl-h"><b>Resultado</b></div><div class="jg-seg">' +
    [['A', esc(nomeT(JG.form, m.tA)) + ' venceu'], ['E', 'Empate'], ['B', esc(nomeT(JG.form, m.tB)) + ' venceu']].map(r => '<button class="jg-sg' + (m.res === r[0] ? ' on' : '') + '" data-jg="res" data-r="' + r[0] + '">' + r[1] + '</button>').join('') + '</div></div>';
  if (JG.form.torneio) h += '<button class="jg-btn jg-grande' + (m.wo ? ' jg-pri' : '') + '" data-jg="wo" style="margin:.3rem 0">' + (m.wo ? '✔ WO marcado: o vencedor leva 1×0' : 'Marcar WO (menos de 5 jogadores no horário)') + '</button>';
  if (m.res === 'E' && (JG.form.torneio ? m.fim : ehPrimeira(m) && JG.form.nt > 2)) h += '<div class="jg-bl"><div class="jg-bl-h"><b>🥅 Pênaltis: ' + (JG.form.torneio ? 'quem venceu?' : 'quem fica para o próximo jogo?') + '</b></div><div class="jg-seg" style="grid-template-columns:1fr 1fr">' + [['A', m.tA], ['B', m.tB]].map(r => '<button class="jg-sg' + (m.pen === r[0] ? ' on' : '') + '" data-jg="pen" data-p="' + r[0] + '">' + esc(nomeT(JG.form, r[1])) + '</button>').join('') + '</div></div>';
  h += '<div class="jg-bl"><div class="jg-bl-h"><b>🛡️ Zaga menos vazada</b><span class="jg-dica">' + m.zmv.length + '</span><button class="jg-mini" data-jg="sel" data-alvo="pzmv">Selecionar</button></div><div class="jg-chs">' + chips(m.zmv, 'ninguém (opcional)') + '</div></div>';
  h += '<div class="jg-bl"><div class="jg-bl-h"><b>Eventos</b><span class="jg-dica">toque para registrar</span></div>';
  if (!e) {
    h += '<div class="jg-evbtn">' + Object.keys(EVN).concat(JG.form.torneio ? ['cvi'] : []).map(k => '<button class="jg-eb" data-jg="evIni" data-t="' + k + '"><span>' + evInfo(k)[0] + '</span>' + evInfo(k)[1] + '</button>').join('') + '</div>';
  } else {
    const prompt = e.passo === 'ast' ? 'Assistência de quem? (gol de ' + esc(e.jog) + ')' : evInfo(e.tipo)[0] + ' ' + evInfo(e.tipo)[1] + ': quem?';
    h += '<div class="jg-aviso warn"><span>' + prompt + '</span><button class="jg-mini" data-jg="evCancel">Cancelar</button></div><div class="jg-grid">';
    const opc = e.passo === 'ast' ? (m.A.includes(e.jog) ? m.A : m.B).filter(n => n !== e.jog) : m.A.concat(m.B);
    h += opc.map(n => '<button class="jg-pl-b ' + (m.A.includes(n) ? 'tA' : 'tB') + '" data-jg="' + (e.passo === 'ast' ? 'evAst' : 'evJog') + '" data-n="' + esc(n) + '">' + esc(n) + '</button>').join('');
    if (e.passo === 'ast') h += '<button class="jg-pl-b semast" data-jg="evAst" data-n="">Sem assistência</button>';
    h += '</div>';
  }
  if (m.msg) h += '<div class="jg-ok">' + esc(m.msg) + '</div>';
  const res = m.A.concat(m.B).map(tokensEv).join('');
  h += '<div class="jg-chs">' + (res || '<span class="jg-dica">Nenhum evento ainda.</span>') + '</div></div>';
  const temGC = m.A.concat(m.B).some(n => m.ev[n] && +m.ev[n].gc > 0);
  h += '<div class="jg-dica">Placar pelos gols' + (temGC ? ' (com gols contra)' : '') + ': <b>' + ga + ' × ' + gb + '</b>' + ((ga + gb) && m.res && ((ga > gb && m.res !== 'A') || (gb > ga && m.res !== 'B') || (ga === gb && m.res !== 'E')) ? ' <span class="jg-alerta">não bate com o resultado escolhido</span>' : '') + '</div>';
  if (m.erro) h += '<div class="jg-erro">' + esc(m.erro) + '</div>';
  h += '</div>';
  return h + rod('<button class="jg-btn" data-jg="voltar">Cancelar</button><button class="jg-btn jg-pri" data-jg="concluirPartida">Concluir partida</button>');
};
const ehPrimeira = m => m.idx === 0 || (m.idx < 0 && JG.form.partidas.length === 0);
JG.ACTS.pen = d => { JG.mf.pen = d.p; desenhar(); };
JG.ACTS.res = d => { JG.mf.res = d.r; if (d.r !== 'E') JG.mf.pen = ''; desenhar(); };
JG.ACTS.evIni = d => { if (!JG.mf.A.length && !JG.mf.B.length) { JG.mf.erro = 'Selecione os jogadores dos times primeiro.'; return desenhar(); } JG.mf.erro = ''; JG.mf.evt = {tipo: d.t, passo: 'jog'}; JG.mf.msg = ''; desenhar(); };
JG.ACTS.evCancel = () => { JG.mf.evt = null; desenhar(); };
const somaEv = (n, k, v) => { const e = JG.mf.ev[n] = JG.mf.ev[n] || {}; e[k] = (+e[k] || 0) + v; if (e[k] <= 0) delete e[k]; if (!Object.keys(e).length) delete JG.mf.ev[n]; };
JG.ACTS.evJog = d => {
  const e = JG.mf.evt;
  if (e.tipo === 'g') { e.passo = 'ast'; e.jog = d.n; return desenhar(); }
  somaEv(d.n, e.tipo, 1); if (e.tipo === 'cvi') somaEv(d.n, 'cav', 1); JG.mf.msg = evInfo(e.tipo)[0] + ' ' + evInfo(e.tipo)[1] + ' registrado: ' + d.n; JG.mf.evt = null; desenhar();
};
JG.ACTS.evAst = d => {
  const e = JG.mf.evt; somaEv(e.jog, 'g', 1); if (d.n) somaEv(d.n, 'as', 1);
  JG.mf.msg = '⚽ Gol de ' + e.jog + (d.n ? ' (assistência de ' + d.n + ')' : ' (sem assistência)'); JG.mf.evt = null; desenhar();
};
JG.ACTS.evMenos = d => { somaEv(d.n, d.k, -1); const r = JG.mf.ev[d.n]; if (d.k === 'cav' && r && +r.cvi > (+r.cav || 0)) somaEv(d.n, 'cvi', -1); JG.mf.msg = 'Removido 1 de ' + d.n; desenhar(); };
JG.ACTS.concluirPartida = () => {
  const m = JG.mf;
  if (!m.A.length || !m.B.length) { m.erro = 'Selecione ao menos um jogador em cada time.'; return desenhar(); }
  if (m.A.some(n => m.B.includes(n))) { m.erro = 'Um jogador não pode estar nos dois times da mesma partida: ' + m.A.filter(n => m.B.includes(n)).join(', ') + '.'; return desenhar(); }
  if (m.tA === m.tB) { m.erro = 'Escolha dois times diferentes.'; return desenhar(); }
  if (!m.res) { m.erro = 'Escolha o resultado da partida.'; return desenhar(); }
  if (m.wo && m.res === 'E') { m.erro = 'No WO, escolha o time vencedor.'; return desenhar(); }
  const comPen = m.res === 'E' && (JG.form.torneio ? !!m.fim : ehPrimeira(m) && JG.form.nt > 2);
  if (comPen && !m.pen) { m.erro = JG.form.torneio ? 'Final empatada: informe quem venceu nos pênaltis.' : 'Empate no 1º jogo: informe quem venceu nos pênaltis para definir quem fica.'; return desenhar(); }
  const p = Object.assign(comPen ? {pen: m.pen} : {}, m.wo ? {wo: 1} : {}, m.golA && m.A.includes(m.golA) ? {golA: m.golA} : {}, m.golB && m.B.includes(m.golB) ? {golB: m.golB} : {}, {tA: m.tA, tB: m.tB, A: m.A.slice(), B: m.B.slice(), res: m.res, fim: JG.form.torneio && m.fim ? 1 : 0, nA: JG.form.torneio ? nomeT(JG.form, m.tA) : '', nB: JG.form.torneio ? nomeT(JG.form, m.tB) : '', zmv: m.zmv.filter(n => m.A.includes(n) || m.B.includes(n)), ev: limpaEv(m)});
  const lista = JG.form.partidas, aoVivo = !m.wo && !JG.form.torneio && ehVivo(JG.form);
  if (aoVivo && m.idx < 0) {
    const novos = lista.filter(x => x.id && !(m.vistos || []).includes(x.id));
    if (novos.length && !confirm('Outro administrador lançou ' + (novos.length === 1 ? 'um jogo' : novos.length + ' jogos') + ' enquanto você preenchia. Confira para não lançar o mesmo jogo duas vezes. Gravar este como outro jogo?')) return voltar();
  }
  p.id = m.id || novoId(); p.c = m.c || Math.max(Date.now(), ...lista.map(x => (x.c || 0) + 1));
  const onde = m.id ? lista.findIndex(x => x.id === m.id) : m.idx;
  autorMarcar(p, onde >= 0 ? lista[onde] : m.orig);
  if (onde >= 0) lista[onde] = p; else lista.push(p);
  voltar();
};

/* ══ Jogadores (cadastro: posição e $ do ano) ══ */
JG.ACTS.jogadores = exigeAdmin(() => { JG.ui = {pilha: [], tela: null, params: {}}; ir('jog'); });
SC.jog = () => {
  const ano = JG.ano || JG.anoPadrao();
  let h = cab('Jogadores', '<span class="jg-dica">$ de ' + ano + '</span>') + '<div class="jg-sh-b"><input type="search" class="jg-in" placeholder="Buscar jogador…" data-jgin="buscaJ" autocomplete="off">';
  h += JG.roster().map(n => '<div class="jg-lj" data-nome="' + esc(norm(n)) + '"><span class="jg-nm">' + esc(n) + '</span><select class="jg-in jg-sp" data-jgch="posJ" data-n="' + esc(n) + '">' +
    ['ATA', 'MEI', 'ALA', 'ZAG', 'GOL'].map(p => '<option' + (JG.posDe(n) === p ? ' selected' : '') + '>' + p + '</option>').join('') + '</select>' +
    '<label class="jg-pg"><input type="checkbox" data-jgch="pagoJ" data-n="' + esc(n) + '"' + (JG.pagoDe(n, ano) === 1 ? ' checked' : '') + '>$</label></div>').join('');
  h += '<details class="jg-novo"><summary>＋ Novo jogador</summary><input class="jg-in" id="jgNovoNome" placeholder="Nome"><select class="jg-in" id="jgNovoPos"><option>ATA</option><option selected>MEI</option><option>ALA</option><option>ZAG</option><option>GOL</option></select><button class="jg-btn jg-pri" data-jg="addJogCad">Adicionar</button><div class="jg-erro" id="jgErro"></div></details></div>';
  return h + rod('<button class="jg-btn jg-pri jg-grande" data-jg="salvarJog">Salvar cadastro</button>');
};
JG.CHG.buscaJ = v => { const q = norm(v); document.querySelectorAll('#jgSheet .jg-lj').forEach(l => { l.style.display = (!q || l.dataset.nome.includes(q)) ? '' : 'none'; }); };
JG.CHG.posJ = (v, el) => { (JG.dados.jogadores[el.dataset.n] = JG.dados.jogadores[el.dataset.n] || {}).pos = v; JG.marcarMeta(); };
JG.CHG.pagoJ = (v, el) => { const a = JG.ano || JG.anoPadrao(); (JG.dados.pagos[a] = JG.dados.pagos[a] || {})[el.dataset.n] = el.checked ? 1 : 0; JG.marcarMeta(); };
JG.ACTS.addJogCad = () => {
  const nome = (($('jgNovoNome') || {}).value || '').replace(/\s+/g, ' ').trim(), pos = $('jgNovoPos').value;
  if (nome.length < 2) { $('jgErro').textContent = 'Digite o nome.'; return; }
  const c = JG.canon(nome); (JG.dados.jogadores[c] = JG.dados.jogadores[c] || {}).pos = pos; JG.marcarMeta(); desenhar();
};
JG.ACTS.salvarJog = async () => {
  fechar(); const r = await JG.persistir('Jogos: cadastro de jogadores'); toast(r.ok ? '✅ Cadastro publicado' : '💾 Cadastro salvo neste aparelho', r.ok ? '#5aa81a' : '#f59e0b');
};

/* ══ Conexão GitHub / senha ══ */
JG.ACTS.gh = exigeAdmin(() => { JG.ui = {pilha: [], tela: null, params: {}}; ir('gh'); });
SC.gh = () => {
  const c = JG.cfg(), tem = !!JG.token();
  return cab('Conexão com o GitHub') + '<div class="jg-sh-b">' +
    '<div class="jg-aviso ' + (tem ? 'ok' : 'warn') + '"><span>' + (tem ? '✅ Token guardado neste aparelho.' : 'Sem token: os jogos ficam só neste aparelho.') + '</span></div>' +
    '<label class="jg-lb">Repositório</label><div class="jg-2"><input class="jg-in" id="ghOwner" value="' + esc(c.owner) + '" placeholder="dono"><input class="jg-in" id="ghRepo" value="' + esc(c.repo) + '" placeholder="repositório"></div>' +
    '<div class="jg-2"><div><label class="jg-lb">Branch</label><input class="jg-in" id="ghBranch" value="' + esc(c.branch) + '"></div><div><label class="jg-lb">Arquivo de dados</label><input class="jg-in" id="ghPath" value="' + esc(c.path) + '"></div></div>' +
    '<label class="jg-lb">Token de acesso</label><input type="password" class="jg-in" id="ghTok" autocomplete="off" placeholder="' + (tem ? 'já salvo (digite para trocar)' : 'github_pat_…') + '">' +
    '<details class="jg-novo"><summary>Como gerar o token</summary><ol class="jg-ol"><li>No GitHub: Settings, Developer settings, Personal access tokens, Fine-grained tokens, Generate new token.</li><li>Em Repository access, escolha <b>Only select repositories</b> e marque só o repositório do dashboard.</li><li>Em Permissions, Repository permissions, deixe <b>Contents: Read and write</b>.</li><li>Gere, copie e cole acima. O token fica só neste aparelho e nunca entra no código da página.</li></ol></details>' +
    '<div class="jg-erro" id="jgErro"></div><div id="jgOkMsg" class="jg-ok"></div>' +
    '<button class="jg-btn" data-jg="trocarSenha">Alterar a senha de lançamento</button></div>' +
    rod((tem ? '<button class="jg-btn jg-perigo" data-jg="desconectar">Desconectar</button>' : '<button class="jg-btn" data-jg="fechar">Fechar</button>') + '<button class="jg-btn jg-pri" data-jg="salvarGh">Testar e salvar</button>');
};
JG.ACTS.salvarGh = async () => {
  const cfg = {owner: $('ghOwner').value.trim(), repo: $('ghRepo').value.trim(), branch: $('ghBranch').value.trim() || 'main', path: $('ghPath').value.trim() || 'jogos.json'};
  const tok = $('ghTok').value.trim() || JG.token(), er = $('jgErro'), ok = $('jgOkMsg'); er.textContent = ''; ok.textContent = '';
  if (!cfg.owner || !cfg.repo) { er.textContent = 'Informe dono e repositório.'; return; }
  if (!tok) { er.textContent = 'Cole o token de acesso.'; return; }
  ok.textContent = 'Testando…';
  try {
    const r = await JG.testarConexao(cfg, tok);
    if (!r.push) { ok.textContent = ''; er.textContent = 'Conectou em ' + r.nome + ', mas o token não tem permissão de escrita.'; return; }
    localStorage.setItem(JG.KEYS.cfg, JSON.stringify(cfg)); localStorage.setItem(JG.KEYS.tok, tok);
    ok.textContent = '✅ Conectado a ' + r.nome + '. Os próximos lançamentos serão publicados automaticamente.';
    JG.atualizarStatus(); if (JG.temPend()) JG.sincronizar('Jogos: envio das alterações pendentes').then(() => JG.render());
  } catch (e) { ok.textContent = ''; er.textContent = e.message || String(e); }
};
JG.ACTS.desconectar = () => { if (!confirm('Remover o token deste aparelho? Os jogos novos passam a ficar só aqui.')) return; try { localStorage.removeItem(JG.KEYS.tok); } catch (e) {} desenhar(); JG.atualizarStatus(); };
JG.ACTS.sync = async () => { const r = await JG.sincronizar('Jogos: envio manual'); JG.render(); toast(r.ok ? '✅ Enviado ao ' + JG.TXT.alvo : '⚠️ ' + (r.msg || 'Não foi possível enviar'), r.ok ? '#5aa81a' : '#f59e0b'); };
JG.ACTS.trocarSenha = () => ir('senha');
SC.senha = () => cab('Alterar senha de lançamento') + '<div class="jg-sh-b"><p class="jg-dica">A nova senha vale para todos os aparelhos depois que for publicada no GitHub. Só quem tem o token consegue publicar a troca.</p><input type="password" class="jg-in" id="sn1" placeholder="Nova senha (mín. 6 caracteres)" autocomplete="new-password" data-jgfoco><input type="password" class="jg-in" id="sn2" placeholder="Repita a nova senha" autocomplete="new-password"><div class="jg-erro" id="jgErro"></div></div>' + rod('<button class="jg-btn" data-jg="voltar">Cancelar</button><button class="jg-btn jg-pri" data-jg="salvarSenha">Salvar senha</button>');
JG.ACTS.salvarSenha = async () => {
  const a = $('sn1').value, b = $('sn2').value;
  if (a.length < 6) { $('jgErro').textContent = 'Use ao menos 6 caracteres.'; return; }
  if (a !== b) { $('jgErro').textContent = 'As senhas não conferem.'; return; }
  if (!JG.token()) { $('jgErro').textContent = 'Conecte o GitHub antes: sem token a troca ficaria só neste aparelho.'; return; }
  if (JG.telTrocarSenha) { const t = await JG.telTrocarSenha(a); if (!t.ok) { $('jgErro').textContent = t.msg; return; } }
  JG.dados.senhaHash = JG.sha256(a); JG._senhaSessao = a; JG.marcarMeta(); fechar();
  const r = await JG.persistir('Jogos: troca da senha de lançamento'); toast(r.ok ? '🔑 Senha alterada e publicada' : '⚠️ ' + (r.msg || 'Não publicou'), r.ok ? '#5aa81a' : '#f59e0b');
};

/* ══ Conferência e aplicação do ano ao dashboard ══ */
JG.ACTS.conferir = exigeAdmin(d => { JG.ui = {pilha: [], tela: null, params: {}}; ir('conf', {ano: +d.a}); });
SC.conf = p => {
  const c = JG.conferir(p.ano), ap = JG.anoAplicado(p.ano);
  let h = cab('Conferência de ' + p.ano) + '<div class="jg-sh-b">';
  h += '<div class="jg-cards"><div class="jg-card"><div class="jg-card-v">' + c.totalAntes + '</div><div class="jg-card-l">jogadores no resumo atual</div></div><div class="jg-card"><div class="jg-card-v">' + c.totalNovas + '</div><div class="jg-card-l">jogadores nas partidas</div></div><div class="jg-card"><div class="jg-card-v">' + c.iguais + '</div><div class="jg-card-l">idênticos</div></div><div class="jg-card"><div class="jg-card-v">' + c.difs.length + '</div><div class="jg-card-l">com diferença</div></div></div>';
  if (!c.difs.length) h += '<div class="jg-aviso ok"><span>As partidas reproduzem exatamente o resumo atual.</span></div>';
  else {
    h += '<p class="jg-dica">Aplicar troca o resumo de ' + p.ano + ' pelos números das partidas. Diferenças esperadas vêm de partidas faltando ou de critérios diferentes entre a planilha antiga e o lançamento.</p><div class="jg-scroll"><table class="jg-tab"><thead><tr><th class="jg-sticky">Jogador</th><th>Diferenças (resumo → partidas)</th></tr></thead><tbody>';
    h += c.difs.slice(0, 60).map(x => '<tr><th class="jg-sticky">' + esc(x.nome) + '</th><td class="jg-dif">' + (x.so === 'partidas' ? 'só nas partidas' : x.so === 'resumo' ? 'só no resumo anterior' : x.campos.map(k => esc(k.c) + ' ' + k.antes + ' → ' + k.depois).join(' · ')) + '</td></tr>').join('');
    h += '</tbody></table></div>' + (c.difs.length > 60 ? '<div class="jg-dica">Mostrando 60 de ' + c.difs.length + '.</div>' : '');
  }
  return h + '</div>' + rod('<button class="jg-btn" data-jg="fechar">Fechar</button>' + (ap ? '<button class="jg-btn jg-perigo" data-jg="aplicar" data-a="' + p.ano + '" data-v="0">Voltar ao resumo anterior</button>' : '<button class="jg-btn jg-pri" data-jg="aplicar" data-a="' + p.ano + '" data-v="1">Aplicar ao dashboard</button>'));
};
JG.ACTS.aplicar = async d => {
  const a = +d.a, on = d.v === '1';
  JG.dados.aplicados = JG.dados.aplicados.filter(x => x !== a); if (on) JG.dados.aplicados.push(a); JG.marcarMeta(); fechar();
  const r = await JG.persistir('Jogos: ' + (on ? 'aplicação' : 'reversão') + ' do ano ' + a + ' no dashboard');
  toast(on ? '✅ ' + a + ' agora usa os números das partidas' : '↩️ ' + a + ' voltou ao resumo anterior', r.ok ? '#5aa81a' : '#f59e0b');
};

/* ══ Importação de Excel ══ */
const ALIAS = Object.assign(Object.create(null), {data: 'data', dia: 'data', datadojogo: 'data', datajogo: 'data', jogo: 'jogo', partida: 'jogo', njogo: 'jogo', numjogo: 'jogo', npartida: 'jogo', numpartida: 'jogo', rodada: 'jogo', time: 'time', equipe: 'time', cor: 'time', lado: 'time',
  jogador: 'jogador', nome: 'jogador', atleta: 'jogador', posicao: 'pos', pos: 'pos', resultado: 'res', res: 'res', vev: 'res', situacao: 'res', g: 'g', gol: 'g', gols: 'g', as: 'as', ast: 'as', assist: 'as', assistencia: 'as', assistencias: 'as',
  cam: 'cam', amarelo: 'cam', cartaoamarelo: 'cam', caz: 'caz', azul: 'caz', cartaoazul: 'caz', cav: 'cav', vermelho: 'cav', cartaovermelho: 'cav', zmv: 'zmv', zagamenosvazada: 'zmv', gc: 'gc', golcontra: 'gc', golscontra: 'gc', penaltis: 'pen', penalti: 'pen', pen: 'pen', venceupenaltis: 'pen',
  '7h15': 'h715', h715: 'h715', antes7h15: 'h715', presenca: 'h715', pontual: 'h715', men: 'men', marcouenaofoi: 'men', '$': 'pago', pago: 'pago', adimplente: 'pago'});
const chaveNorm = k => norm(String(k).replace(/\s*[+\-−–]\s*\d+\s*$/, '')).replace(/[^a-z0-9$]/g, '');
const flag = v => { if (typeof v === 'number') return v > 0; const s = norm(v); return ['x', 'sim', 's', '$', 'true', '1', 'ok', 'v'].includes(s) || s === '✓'; };
const cont = v => { const n = parseFloat(String(v).replace(',', '.')); return isFinite(n) && n > 0 ? Math.round(n) : 0; };
function paraISO(v){
  if (v instanceof Date && !isNaN(v)) return new Date(v.getTime() + 12 * 3600 * 1000).toISOString().slice(0, 10);
  if (typeof v === 'number' && v > 20000 && v < 80000) return new Date(Math.round((v - 25569) * 86400 * 1000)).toISOString().slice(0, 10);
  const s = String(v == null ? '' : v).trim(); let m;
  if ((m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/))) return m[1] + '-' + m[2].padStart(2, '0') + '-' + m[3].padStart(2, '0');
  if ((m = s.match(/^(\d{1,2})[\/.\-](\d{1,2})[\/.\-](\d{2,4})$/))) return (m[3].length === 2 ? '20' + m[3] : m[3]) + '-' + m[2].padStart(2, '0') + '-' + m[1].padStart(2, '0');
  return '';
}
function codRes(v){ const s = norm(v); if (!s) return ''; if ('vgw'.includes(s[0]) && s !== 'd') return 'V'; if (s[0] === 'e') return 'E'; if ('dpl'.includes(s[0])) return 'D'; return ''; }

JG.importarLinhas = function(rows){
  const out = {dias: [], novos: {}, pagos: {}, avisos: [], erros: [], nLinhas: 0, ignoradas: 0};
  const dias = {}, aviso = m => { if (!out.avisos.includes(m)) out.avisos.push(m); };
  let temPagoCol = false, semJogoAviso = false;
  rows.forEach((raw, li) => {
    const r = {}; Object.keys(raw).forEach(k => { const a = ALIAS[chaveNorm(k)]; if (a && r[a] === undefined) r[a] = raw[k]; if (a === 'pago') temPagoCol = true; });
    const nome = String(r.jogador == null ? '' : r.jogador).replace(/\s+/g, ' ').trim(), dt = paraISO(r.data);
    if (!nome && !dt) { out.ignoradas++; return; }
    if (!dt) { out.erros.push('Linha ' + (li + 2) + ': data inválida ou ausente (' + esc(String(r.data == null ? '' : r.data)) + ').'); return; }
    if (!nome) { out.ignoradas++; return; }
    out.nLinhas++;
    let jog = JG.canon(nome);
    if (JG.ehConvidado(nome)) jog = nome;
    if (!JG.ehConvidado(jog) && !JG.roster().some(x => norm(x) === norm(jog)) && !out.novos[jog]) { const p = String(r.pos || '').toUpperCase().trim(); out.novos[jog] = ['ATA', 'MEI', 'ALA', 'ZAG', 'GOL'].includes(p) ? p : 'MEI'; if (!['ATA', 'MEI', 'ALA', 'ZAG', 'GOL'].includes(p)) aviso('Jogador novo sem posição válida (assumi MEI): ' + jog); }
    const D = dias[dt] = dias[dt] || {data: dt, chegaram: new Set(), men: new Set(), jogos: {}};
    if (!JG.ehConvidado(jog)) { if (flag(r.h715)) D.chegaram.add(jog); if (flag(r.men)) D.men.add(jog); }
    let jk = r.jogo === undefined || String(r.jogo).trim() === '' ? '' : String(r.jogo).trim();
    if (!jk) { jk = '1'; if (!semJogoAviso) { semJogoAviso = true; aviso('Linhas sem número de jogo foram agrupadas como Jogo 1 do dia.'); } }
    const J = D.jogos[jk] = D.jogos[jk] || {k: jk, linhas: [], zmv: new Set(), pen: new Set()};
    if (JG.ehConvidado(jog) && !/\d/.test(jog)) jog = JG.proxConvidado(J.linhas.map(l => l.jog)); // convidados do mesmo jogo ganham número
    if (flag(r.zmv)) J.zmv.add(jog); if (flag(r.pen)) J.pen.add(jog);
    J.linhas.push({jog, time: String(r.time == null ? '' : r.time).trim(), res: codRes(r.res), g: cont(r.g), as: cont(r.as), cam: cont(r.cam), caz: cont(r.caz), cav: cont(r.cav), gc: cont(r.gc)});
    if (temPagoCol && r.pago !== undefined && String(r.pago).trim() !== '') { const a = +dt.slice(0, 4); (out.pagos[a] = out.pagos[a] || {})[jog] = flag(r.pago) ? 1 : 0; }
  });
  Object.keys(dias).sort().forEach(dt => {
    const nErrAntes = out.erros.length;
    const D = dias[dt], dia = {data: dt, chegaram: [...D.chegaram], men: [...D.men], partidas: []};
    Object.keys(D.jogos).sort((a, b) => (parseFloat(a) || 0) - (parseFloat(b) || 0) || a.localeCompare(b)).forEach((k, i) => {
      const J = D.jogos[k], tag = fmtData(dt) + ' jogo ' + k;
      const rotulos = uniq(J.linhas.map(l => l.time).filter(Boolean));
      let A = [], B = [], res = '', tA = 'A', tB = 'B';
      if (rotulos.length > 2) { out.erros.push(tag + ': mais de dois times na mesma partida (' + rotulos.map(esc).join(', ') + ').'); return; }
      const letraDe = x => { const m = String(x).trim().match(/^(?:time|equipe)?\s*([a-d])$/i); return m ? m[1].toUpperCase() : ''; };
      if (rotulos.length && rotulos.every(letraDe)) rotulos.sort((a, b) => letraDe(a) < letraDe(b) ? -1 : 1);
      if (rotulos.length === 2 || (rotulos.length === 1 && J.linhas.every(l => l.time))) {
        A = uniq(J.linhas.filter(l => l.time === rotulos[0]).map(l => l.jog)); B = rotulos[1] ? uniq(J.linhas.filter(l => l.time === rotulos[1]).map(l => l.jog)) : [];
      } else {
        A = uniq(J.linhas.filter(l => l.res === 'V').map(l => l.jog)); B = uniq(J.linhas.filter(l => l.res === 'D').map(l => l.jog));
        const sobra = uniq(J.linhas.filter(l => l.res !== 'V' && l.res !== 'D').map(l => l.jog));
        if (sobra.length && !(A.length && B.length)) { out.erros.push(tag + ': sem coluna Time e sem vitória/derrota para separar os times.'); return; }
        if (sobra.length) aviso(tag + ': jogadores sem resultado definido foram ignorados (' + sobra.length + ').');
      }
      if (!A.length || !B.length) { out.erros.push(tag + ': não consegui montar dois times com jogadores.'); return; }
      if (rotulos.length === 2 && rotulos.every(letraDe)) { tA = letraDe(rotulos[0]); tB = letraDe(rotulos[1]); }
      const dois = A.filter(n => B.includes(n)); if (dois.length) { out.erros.push(tag + ': jogador nos dois times da mesma partida (' + dois.join(', ') + ').'); return; }
      const rA = J.linhas.filter(l => A.includes(l.jog) && l.res).map(l => l.res), rB = J.linhas.filter(l => B.includes(l.jog) && l.res).map(l => l.res);
      const mod = a => a.length ? a.sort((x, y) => a.filter(v => v === y).length - a.filter(v => v === x).length)[0] : '';
      const ra = mod(rA.slice()), rb = mod(rB.slice());
      if (ra === 'V') res = 'A'; else if (ra === 'D') res = 'B'; else if (ra === 'E') res = 'E'; else if (rb === 'V') res = 'B'; else if (rb === 'D') res = 'A'; else if (rb === 'E') res = 'E';
      if (ra && rb && ((ra === 'V' && rb !== 'D') || (ra === 'D' && rb !== 'V') || (ra === 'E' && rb !== 'E'))) aviso(tag + ': resultados dos dois times são incoerentes; usei o do Time A.');
      if (!res) { out.erros.push(tag + ': sem resultado (V/E/D) em nenhuma linha.'); return; }
      const ev = {}, vistos = {};
      J.linhas.forEach(l => {
        if (!A.includes(l.jog) && !B.includes(l.jog)) return;
        if (vistos[l.jog]) aviso(tag + ': ' + l.jog + ' aparece em mais de uma linha; somei os eventos.'); vistos[l.jog] = 1;
        const e = ev[l.jog] = ev[l.jog] || {}; ['g', 'as', 'cam', 'caz', 'cav', 'gc'].forEach(c => { if (l[c]) e[c] = (e[c] || 0) + l[c]; });
        if (!Object.keys(e).length) delete ev[l.jog];
      });
      const penA = !dia.partidas.length && res === 'E' ? (A.some(n => J.pen.has(n)) ? 'A' : B.some(n => J.pen.has(n)) ? 'B' : '') : '';
      dia.partidas.push(Object.assign(penA ? {pen: penA} : {}, {n: dia.partidas.length + 1, tA, tB, A, B, res, zmv: [...J.zmv].filter(n => A.includes(n) || B.includes(n)), ev}));
    });
    if (dia.partidas.length) { const p1 = dia.partidas[0].A.concat(dia.partidas[0].B), fora = dia.chegaram.filter(n => !p1.includes(n)); if (fora.length) aviso(fmtData(dt) + ': marcados como 7h15 mas fora da 1ª partida do dia (' + fora.join(', ') + ').'); }
    if (dia.partidas.length) out.dias.push(dia); else if (out.erros.length === nErrAntes) out.erros.push(fmtData(dt) + ': nenhuma partida válida.');
  });
  return out;
};

JG.lerArquivo = function(buf){
  const wb = XLSX.read(buf, {type: 'array', cellDates: true}); let rows = [];
  wb.SheetNames.forEach(sn => { if (/leia|readme|instru|modelo|premissa|pendenc/i.test(sn)) return; rows = rows.concat(XLSX.utils.sheet_to_json(wb.Sheets[sn], {defval: '', raw: true})); });
  return JG.importarLinhas(rows);
};
JG.ACTS.importar = exigeAdmin(() => { JG.ui = {pilha: [], tela: null, params: {}}; JG.imp = null; ir('imp'); });
SC.imp = () => {
  let h = cab('Importar Excel de partidas') + '<div class="jg-sh-b">';
  h += '<p class="jg-dica">Uma linha por jogador em cada partida, com as colunas do modelo. Pode subir um ano inteiro de uma vez; datas já existentes são substituídas.</p><button class="jg-btn" data-jg="modelo">Baixar modelo em Excel</button>';
  h += '<label class="jg-lb">Arquivo (.xlsx, .xls ou .csv)</label><input type="file" id="jgArq" class="jg-in" accept=".xlsx,.xls,.csv" data-jgch="arq"><div class="jg-erro" id="jgErro"></div>';
  const r = JG.imp;
  if (r) {
    const anos = uniq(r.dias.map(d => d.data.slice(0, 4))), np = r.dias.reduce((s, d) => s + d.partidas.length, 0), novos = Object.keys(r.novos);
    h += '<div class="jg-cards"><div class="jg-card"><div class="jg-card-v">' + r.dias.length + '</div><div class="jg-card-l">dias</div></div><div class="jg-card"><div class="jg-card-v">' + np + '</div><div class="jg-card-l">partidas</div></div><div class="jg-card"><div class="jg-card-v">' + novos.length + '</div><div class="jg-card-l">jogadores novos</div></div><div class="jg-card"><div class="jg-card-v">' + anos.join(', ') + '</div><div class="jg-card-l">ano(s)</div></div></div>';
    if (novos.length) h += '<div class="jg-lin"><b>Novos:</b> ' + novos.map(n => esc(n) + ' (' + r.novos[n] + ')').join(', ') + '</div>';
    if (r.erros.length) h += '<div class="jg-aviso err"><span><b>Não importados (' + r.erros.length + '):</b><br>' + r.erros.slice(0, 12).join('<br>') + (r.erros.length > 12 ? '<br>…' : '') + '</span></div>';
    if (r.avisos.length) h += '<div class="jg-aviso warn"><span><b>Atenção (' + r.avisos.length + '):</b><br>' + r.avisos.slice(0, 10).map(esc).join('<br>') + '</span></div>';
  }
  return h + '</div>' + rod('<button class="jg-btn" data-jg="fechar">Cancelar</button>' + (r && r.dias.length ? '<button class="jg-btn jg-pri" data-jg="confImp">Importar ' + r.dias.length + ' dia(s)</button>' : ''));
};
JG.CHG.arq = (v, el) => {
  const f = el.files && el.files[0]; if (!f) return;
  const rd = new FileReader();
  rd.onload = () => { try { JG.imp = JG.lerArquivo(new Uint8Array(rd.result)); desenhar(); } catch (e) { $('jgErro').textContent = 'Não consegui ler o arquivo: ' + (e.message || e); } };
  rd.readAsArrayBuffer(f);
};
JG.ACTS.confImp = async () => {
  const r = JG.imp; if (!r || !r.dias.length) return;
  r.dias.forEach(d => { d.partidas.forEach(p => { p.por = JG.autorEu(); }); JG.dados.dias = JG.dados.dias.filter(x => x.data !== d.data); JG.dados.dias.push(d); JG.marcarDia(d.data); });
  JG.dados.dias.sort((a, b) => a.data < b.data ? -1 : 1);
  Object.keys(r.novos).forEach(n => { JG.dados.jogadores[n] = {pos: r.novos[n]}; });
  Object.keys(r.pagos).forEach(a => { JG.dados.pagos[a] = Object.assign(JG.dados.pagos[a] || {}, r.pagos[a]); });
  JG.marcarMeta(); JG.ano = +r.dias[r.dias.length - 1].data.slice(0, 4); JG.anoManual = true; JG.imp = null; fechar();
  const res = await JG.persistir('Jogos: importação de ' + r.dias.length + ' dia(s) do Excel');
  toast(res.ok ? '✅ ' + r.dias.length + ' dia(s) importados e publicados' : '💾 ' + r.dias.length + ' dia(s) importados neste aparelho', res.ok ? '#5aa81a' : '#f59e0b');
};
JG.ACTS.modelo = () => {
  const cab = ['Data', 'Jogo', 'Time', 'Jogador', 'Posição', 'Resultado', 'G', 'AS', 'CAM', 'CAZ', 'CAV', 'ZMV', '7h15', 'MEN', '$', 'Pênaltis', 'GC'];
  const L = [cab,
    ['10/01/2027', 1, 'A', 'Jogador Exemplo 1', 'ATA', 'V', 2, 0, 0, 0, 0, '', 'x', '', '$'],
    ['10/01/2027', 1, 'A', 'Jogador Exemplo 2', 'MEI', 'V', 0, 2, 1, 0, 0, '', 'x', '', '$'],
    ['10/01/2027', 1, 'B', 'Jogador Exemplo 3', 'ZAG', 'D', 1, 0, 0, 0, 0, 'x', '', '', '$'],
    ['10/01/2027', 1, 'B', 'Jogador Exemplo 4', 'GOL', 'D', 0, 0, 0, 0, 0, 'x', 'x', '', '']];
  const ins = [['Como preencher'], ['1. Uma linha por jogador em cada partida. Time: A, B, C ou D (o time que jogou aquela partida; um jogador pode mudar de time entre partidas, mas não ficar nos dois lados da mesma).'], ['2. Resultado: V (vitória), E (empate) ou D (derrota), do ponto de vista do time do jogador.'], ['3. G, AS, CAM, CAZ, CAV e GC (gol contra) são quantidades naquela partida. O gol contra não desconta ponto do jogador: tira 1 gol do time dele e soma 1 ao adversário.'], ['4. ZMV vale por partida (x na linha do jogador naquela partida). 7h15 vale pela 1ª partida do dia e MEN vale pelo dia: marque x em qualquer linha do jogador naquele dia.'], ['5. A coluna $ é opcional (vazio = adimplente) e vale para o ano da data. Use 0 ou "não" para inadimplente.'], ['6. Pênaltis (opcional): só no 1º jogo do dia, se empatar, marque x nos jogadores do time que venceu nos pênaltis. Isso só define quem fica para o 2º jogo e não conta como vitória.'], ['7. Pode ter vários dias e anos na mesma aba.']];
  const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(L), 'PARTIDAS'); XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(ins), 'LEIAME');
  XLSX.writeFile(wb, 'modelo_jogos_do_ano.xlsx');
};

/* ── chegada: restaurar sessão e carregar dados ── */
JG.boot = async function(){
  JG.carregarCache(); JG.restaurarSessao();
  JG.reaplicar();
  const ok = await JG.buscarRemoto();
  JG.reaplicar();
  if (JG.temPend() && JG.token() && ok) JG.sincronizar('Jogos: envio das alterações pendentes').then(() => JG.render());
};
window.addEventListener('load', () => { try { JG.boot(); } catch (e) { console.warn('JOGOS boot:', e); } });

/* HTML limpo para o "Salvar e Publicar": sem avisos soltos e sem estado de administrador */
JG.limparHTML = function(html){
  try {
    const doc = new DOMParser().parseFromString(html, 'text/html');
    ['jgSheet', 'jgConteudo', 'jgAnos'].forEach(id => { const e = doc.getElementById(id); if (e) e.innerHTML = ''; });
    const m = doc.getElementById('jgModal'); if (m) m.className = 'jg-modal';
    doc.body.classList.remove('jg-admin-on', 'jg-master-on', 'jg-no-scroll'); if (!doc.body.getAttribute('class')) doc.body.removeAttribute('class');
    // avisos soltos (toast) que ficaram gravados no HTML
    [...doc.body.children].forEach(e => { if (e.tagName === 'DIV' && /position:\s*fixed/.test(e.getAttribute('style') || '') && /z-index:\s*9999/.test(e.getAttribute('style') || '')) e.remove(); });
    return '<!DOCTYPE html>\n' + doc.documentElement.outerHTML;
  } catch (e) { return html; }
};

JG._int = {SC, ir, trocar, desenhar, voltar, cab, rod, clone, uniq, toast, LET, prepForm, proxPar, exigeAdmin};

})();

/* ══════════════════════════════════════════════════════════════
   CADASTRO DE JOGADORES (área de lançamento, protegida por senha)
   Campos: nome, apelido(s), posição, telefone e situação (adimplente/inadimplente do ano).
   O arquivo de dados é público (GitHub Pages): o telefone é CRIPTOGRAFADO (AES-GCM, chave derivada
   da senha de lançamento por PBKDF2) antes de ser gravado. Sem a senha, o telefone não é legível.
   ══════════════════════════════════════════════════════════════ */
(function(){
'use strict';
const JG = window.JOGOS, I = JG._int;
if (!I) return;
const {SC, ir, voltar, desenhar, cab, rod, toast} = I;
const {$, esc, norm} = JG;
const POS = ['ATA', 'MEI', 'ALA', 'ZAG', 'GOL'];
const te = new TextEncoder(), td = new TextDecoder();
const b64 = u => { let s = ''; new Uint8Array(u).forEach(x => { s += String.fromCharCode(x); }); return btoa(s); };
const unb64 = s => Uint8Array.from(atob(s), c => c.charCodeAt(0));

/* ── criptografia do telefone ── */
let KEY = null;
JG.telDisponivel = () => !!(window.crypto && window.crypto.subtle && window.TextEncoder);
JG.telSenhaPropria = () => !!JG.dados.senhaHash;
JG.telDesbloqueado = () => !!KEY;
JG.telTrancar = () => { KEY = null; };
async function derivar(senha, salt){
  const base = await crypto.subtle.importKey('raw', te.encode(senha), 'PBKDF2', false, ['deriveKey']);
  return crypto.subtle.deriveKey({name: 'PBKDF2', salt: unb64(salt), iterations: 200000, hash: 'SHA-256'}, base, {name: 'AES-GCM', length: 256}, false, ['encrypt', 'decrypt']);
}
const novoSalt = () => b64(crypto.getRandomValues(new Uint8Array(16)));
async function cifrar(txt, key){
  const iv = crypto.getRandomValues(new Uint8Array(12)), ct = await crypto.subtle.encrypt({name: 'AES-GCM', iv}, key, te.encode(txt));
  return 'v1.' + b64(iv) + '.' + b64(ct);
}
async function decifrar(s, key){
  const p = String(s).split('.'); if (p[0] !== 'v1' || p.length !== 3) throw new Error('formato');
  return td.decode(await crypto.subtle.decrypt({name: 'AES-GCM', iv: unb64(p[1])}, key, unb64(p[2])));
}
const comTel = () => Object.keys(JG.dados.jogadores).filter(n => (JG.dados.jogadores[n] || {}).tel);
JG.telDesbloquear = async senha => {
  if (!JG.telDisponivel()) throw new Error('Este navegador não oferece criptografia. Use um navegador atualizado.');
  if (!JG.telSenhaPropria()) throw new Error('Defina primeiro uma senha própria de lançamento.');
  if (JG.sha256(senha) !== JG.hashAtual()) throw new Error('Senha incorreta.');
  if (!JG.dados.telSalt) { JG.dados.telSalt = novoSalt(); JG.marcarMeta(); }
  const k = await derivar(senha, JG.dados.telSalt), t = comTel();
  if (t.length) { try { await decifrar(JG.dados.jogadores[t[0]].tel, k); } catch (e) { throw new Error('Esta senha não abre os telefones guardados (foram criados com outra senha).'); } }
  KEY = k; JG._senhaSessao = senha; return true;
};
async function garantirChave(){
  if (KEY) return true;
  if (JG._senhaSessao && JG.telSenhaPropria()) { try { await JG.telDesbloquear(JG._senhaSessao); return true; } catch (e) { return false; } }
  return false;
}
/* troca de senha: recifra todos os telefones com a nova senha */
JG.telTrocarSenha = async nova => {
  const nomes = comTel(); if (!nomes.length) { KEY = null; return {ok: true}; }
  if (!(await garantirChave())) return {ok: false, msg: 'Há telefones guardados. Antes de trocar a senha, abra um cadastro e digite a senha atual para desbloqueá-los.'};
  try {
    const claro = {}; for (const n of nomes) claro[n] = await decifrar(JG.dados.jogadores[n].tel, KEY);
    const salt = novoSalt(), k = await derivar(nova, salt);
    for (const n of nomes) JG.dados.jogadores[n].tel = await cifrar(claro[n], k);
    JG.dados.telSalt = salt; KEY = k; return {ok: true};
  } catch (e) { return {ok: false, msg: 'Não consegui recifrar os telefones: ' + (e.message || e)}; }
};
JG.telDe = async nome => { const j = JG.dados.jogadores[nome]; if (!j || !j.tel || !KEY) return ''; try { return await decifrar(j.tel, KEY); } catch (e) { return ''; } };

/* ── nome próprio: capitaliza e mantém preposições em minúscula ── */
JG.nomeProprio = s => String(s).replace(/\s+/g, ' ').trim().split(' ').map((w, i) => {
  const l = w.toLowerCase(); if (i > 0 && /^(da|de|do|das|dos|e)$/.test(l)) return l; if (/^s[rp]$/.test(l)) return l.toUpperCase();
  return l.charAt(0).toUpperCase() + l.slice(1); }).join(' ');

/* ── foto do jogador (guardada reduzida, 128 px, dentro do cadastro; aparece publicamente no site) ── */
const FOTO_OK = /^data:image\/jpeg;base64,[A-Za-z0-9+\/=]+$/;
JG.fotoDe = n => { const f = ((JG.dados.jogadores || {})[n] || {}).foto; return typeof f === 'string' && FOTO_OK.test(f) && f.length < 60000 ? f : ''; };
const iniciais = n => String(n || '?').trim().split(/\s+/).filter(w => !/^(da|de|do|das|dos|e)$/i.test(w)).slice(0, 2).map(w => w.charAt(0).toUpperCase()).join('');
JG.avatar = (n, extra) => { const f = JG.fotoDe(n); return f ? '<img class="jg-av' + (extra ? ' ' + extra : '') + '" src="' + f + '" alt="" loading="lazy">' : '<span class="jg-av jg-av-i' + (extra ? ' ' + extra : '') + '" aria-hidden="true">' + esc(iniciais(n)) + '</span>'; };
JG.fotoHtml = n => (n && n !== '—' && !/^convidado/i.test(n)) ? JG.avatar(n) : '';
function fotoQuadrada(file, lado){
  return new Promise((ok, no) => {
    const url = URL.createObjectURL(file), img = new Image();
    img.onload = () => { try {
      const w = img.naturalWidth, h = img.naturalHeight, m = Math.min(w, h), c = document.createElement('canvas'); c.width = c.height = lado;
      const x = c.getContext('2d'); x.fillStyle = '#fff'; x.fillRect(0, 0, lado, lado); x.imageSmoothingQuality = 'high';
      x.drawImage(img, (w - m) / 2, Math.max(0, (h - m) * 0.3), m, m, 0, 0, lado, lado);
      URL.revokeObjectURL(url); ok(c.toDataURL('image/jpeg', 0.8));
    } catch (e) { URL.revokeObjectURL(url); no(e); } };
    img.onerror = () => { URL.revokeObjectURL(url); no(new Error('Não consegui abrir a imagem.')); };
    img.src = url;
  });
}
/* atualiza o dashboard quando fotos ou situações (adimplente/inadimplente/convidado) mudam */
let _sigFoto = null;
JG.atualizarFotos = () => {
  const pg = JSON.stringify(JG.dados.pagos || {});
  const sig = Object.keys(JG.dados.jogadores || {}).map(n => n + (JG.fotoDe(n) ? JG.fotoDe(n).length : 0)).join('|') + '#' + pg;
  if (sig === _sigFoto) return; const primeira = _sigFoto === null; _sigFoto = sig;
  try {
    if (typeof rawData === 'undefined' || !rawData.length) { _sigFoto = null; return; }
    if (typeof buildPagoFilter === 'function') buildPagoFilter();
    if (typeof applyFilters === 'function') applyFilters(); else if (typeof renderKPIs === 'function') renderKPIs([]);
  } catch (e) { console.error('atualizarFotos', e); }
};

/* ── telefone: validar e formatar ── */
function fmtTel(v){
  let d = String(v || '').replace(/\D/g, ''); if (!d) return '';
  let cc = ''; if (d.length >= 12 && d.startsWith('55')) { cc = '+55 '; d = d.slice(2); }
  if (d.length === 11) return cc + '(' + d.slice(0, 2) + ') ' + d.slice(2, 7) + '-' + d.slice(7);
  if (d.length === 10) return cc + '(' + d.slice(0, 2) + ') ' + d.slice(2, 6) + '-' + d.slice(6);
  return null;
}

/* ── lista ── */
const ano = () => JG.anoCad || JG.ano || JG.anoPadrao();
const apelidosDe = n => ((JG.dados.jogadores[n] || {}).apelidos || []);
JG.cadFiltro = JG.cadFiltro || 'todos';
JG.ACTS.jogadores = (...a) => { if (!JG.admin) { if (JG.semAdmin) JG.semAdmin(); else ir('login'); return; } JG.anoCad = JG.ano || JG.anoPadrao(); JG.ui = {pilha: [], tela: null, params: {}}; JG.cadFiltro = 'todos'; JG.cadMulti = false; JG.cadSinal = ''; ir('jog'); carregarSinais(); JG.carregarNiveis().then(ok => { if (ok && JG.ui.tela === 'jog') JG.redesenhar(); }); };
/* sinais de acesso de todos os jogadores, só para administradores */
const SINAIS = [['ativado', '🟢 Ativado pelo usuário'], ['aguardando', '🟡 Aguardando o primeiro acesso'], ['pendente', '🟡 Cadastro aguardando autorização'], ['bloqueado', '🔴 Acesso bloqueado'], ['sem_acesso', '⚪ Sem acesso criado']];
async function carregarSinais(){
  JG.sits = null;
  if (!(JG.SB && JG.SB.ativo() && JG.eu && JG.eu.admin)) return;
  try { JG.sits = await JG.sbRpc('acesso_situacoes', {}) || {}; if (JG.ui.tela === 'jog') desenhar(); } catch (e) {}
}
const sinalDe = n => (JG.sits && JG.sits[n]) || 'sem_acesso';
JG.CHG.cadSinal = v => { JG.cadSinal = v; desenhar(); };
const ST = {1: {c: 'ad', t: 'Adimplente'}, 0: {c: 'in', t: 'Inadimplente'}, 2: {c: 'cv', t: 'Convidado'}};
const linhas = () => JG.roster().map(n => ({n, ap: apelidosDe(n), pos: JG.posDe(n), st: JG.pagoDe(n, ano()), tel: !!(JG.dados.jogadores[n] || {}).tel}));
const indicadoDe = n => (JG.dados.jogadores[n] || {}).indicado || '';
JG.CHG.cadInd = v => { JG.cadIndic = v; desenhar(); };
SC.jog = () => {
  const L = linhas(), f = JG.cadFiltro, novos = JG.iaNovos || [];
  const conta = {}; L.forEach(x => { const i = indicadoDe(x.n); if (i) conta[i] = (conta[i] || 0) + 1; });
  const fi = (conta[JG.cadIndic] || JG.cadIndic === '-') ? JG.cadIndic : '';
  const passInd = x => !fi || (fi === '-' ? !indicadoDe(x.n) : indicadoDe(x.n) === fi);
  const fs = JG.sits ? (JG.cadSinal || '') : '';
  const pass = x => passInd(x) && passChip(x) && (!fs || sinalDe(x.n) === fs);
  const passChip = x => f === 'inad' ? x.st === 0 : f === 'conv' ? x.st === 2 : f === 'semtel' ? !x.tel : f === 'novos' ? novos.includes(x.n) : true;
  const chip = (k, t, n) => '<button class="jg-fl' + (f === k ? ' on' : '') + '" data-jg="cadFiltro" data-f="' + k + '">' + t + (n != null ? ' <b>' + n + '</b>' : '') + '</button>';
  let h = cab('Cadastro de jogadores', '<span class="jg-dica">' + L.length + ' jogadores</span>') + '<div class="jg-sh-b">';
  const mu = !!JG.cadMulti;
  h += '<div class="jg-bar2"><button class="jg-btn jg-pri" data-jg="jogNovo">＋ Novo jogador</button><button class="jg-btn' + (mu ? ' jg-on' : '') + '" data-jg="cadMulti">' + (mu ? '✕ Sair da seleção' : '☑ Selecionar vários') + '</button></div>';
  if (mu) h += '<div class="jg-bl jg-multi"><div class="jg-bl-h"><b id="cadNSel">0 selecionados</b><span><button class="jg-mini" data-jg="cadSelTodos">Todos da lista</button> <button class="jg-mini" data-jg="cadSelLimpar">Limpar</button></span></div>' +
    '<label class="jg-lb">Situação em ' + ano() + '</label><select class="jg-in" id="cadMSit"><option value="">Manter como está</option><option value="1">Adimplente</option><option value="0">Inadimplente</option><option value="2">Convidado</option></select>' +
    '<label class="jg-lb">Posição</label><select class="jg-in" id="cadMPos"><option value="">Manter como está</option>' + POS.map(p => '<option>' + p + '</option>').join('') + '</select>' +
    '<button class="jg-btn jg-pri jg-grande" data-jg="cadMAplicar" style="margin-top:.6rem">Aplicar aos selecionados</button><div class="jg-erro" id="jgErro"></div></div>';
  if (!mu) h += '<button class="jg-btn jg-grande" data-jg="niveis">⭐ Níveis dos jogadores (estrelas e idade)</button>';
  const aa = ano(), anosC = JG.anosAba();
  h += '<label class="jg-lb">Ano da situação</label><div class="jg-fls" id="cadAnos">' + anosC.map(a => '<button class="jg-fl' + (a === aa ? ' on' : '') + '" data-jg="cadAno" data-a="' + a + '">' + a + '</button>').join('') + '</div>';
  if (!mu) h += '<details class="jg-novo" id="cadPrep"><summary>Preparar a situação de ' + aa + '</summary><div class="jg-dica" style="margin:.2rem 0 .5rem">Para o começo da temporada. Quem não tem marcação em ' + aa + ' conta como adimplente. Só entram os jogadores que tinham situação ou jogaram em ' + (aa - 1) + '.</div>' +
    '<div class="jg-bar2">' + (anosC.includes(aa - 1) ? '<button class="jg-btn" data-jg="cadIniciar" data-m="copiar">Copiar situação de ' + (aa - 1) + '</button>' : '') + '<button class="jg-btn" data-jg="cadIniciar" data-m="zerar">Reiniciar cobrança de ' + aa + '</button></div>' +
    '<div class="jg-dica" style="margin-top:.4rem">Reiniciar deixa todos inadimplentes até o pagamento ser marcado; os convidados continuam convidados.</div></details>';
  h += '<input type="search" class="jg-in" placeholder="Buscar por nome ou apelido…" data-jgin="buscaJ" autocomplete="off" style="margin-top:.5rem">';
  h += '<div class="jg-fls">' + chip('todos', 'Todos') + chip('inad', 'Inadimplentes', L.filter(x => x.st === 0).length) + chip('conv', 'Convidados', L.filter(x => x.st === 2).length) + chip('semtel', 'Sem telefone', L.filter(x => !x.tel).length) + (novos.length ? chip('novos', 'Novos da IA', novos.length) : '') + '</div>';
  h += '<select class="jg-in" data-jgch="cadInd" aria-label="Filtrar por quem indicou"><option value="">Indicação: todos</option><option value="-"' + (fi === '-' ? ' selected' : '') + '>Sem indicação informada</option>' +
    Object.keys(conta).sort((a, b) => a.localeCompare(b, 'pt-BR')).map(i => '<option value="' + esc(i) + '"' + (fi === i ? ' selected' : '') + '>Indicados por ' + esc(i) + ' (' + conta[i] + ')</option>').join('') + '</select>';
  if (JG.sits) h += '<select class="jg-in" data-jgch="cadSinal" aria-label="Filtrar pelo sinal de acesso"><option value="">Sinal de acesso: todos</option>' +
    SINAIS.map(o => '<option value="' + o[0] + '"' + (fs === o[0] ? ' selected' : '') + '>' + o[1] + ' (' + L.filter(x => sinalDe(x.n) === o[0]).length + ')</option>').join('') + '</select>';
  h += '<div class="jg-dica" style="margin:.2rem 0 .4rem">Situação referente a ' + ano() + '. ' + (mu ? 'Toque nos jogadores para marcar.' : 'Toque no nome para editar a ficha ou na bandeira para mudar a situação.') + '</div>';
  const flags = x => '<span class="jg-flags" role="group" aria-label="Situação">' + [[1, 'Adimplente', 'ad'], [0, 'Inadimplente', 'in'], [2, 'Convidado', 'cv']].map(o => '<button type="button" class="jg-flag ' + o[2] + (x.st === o[0] ? ' on' : '') + '" data-jg="cadFlag" data-n="' + esc(x.n) + '" data-v="' + o[0] + '" aria-pressed="' + (x.st === o[0]) + '">' + o[1] + '</button>').join('') + '</span>';
  h += L.filter(pass).map(x => '<div class="jg-lj jg-cad' + (mu && JG.cadSel.has(x.n) ? ' sel' : '') + '" data-n="' + esc(x.n) + '" data-nome="' + esc(norm(x.n + ' ' + x.ap.join(' '))) + '">' +
    '<button type="button" class="jg-cad-main" data-jg="' + (mu ? 'cadSel' : 'jogEdit') + '" data-n="' + esc(x.n) + '">' + (mu ? '<span class="jg-ck"></span>' : '') + JG.avatar(x.n) +
    '<span class="jg-cad-n"><b>' + esc(x.n) + '</b>' + (x.ap.length ? '<span class="jg-dica"> “' + x.ap.map(esc).join('”, “') + '”</span>' : '') + (indicadoDe(x.n) ? '<span class="jg-dica" style="display:block">Indicado por ' + esc(indicadoDe(x.n)) + '</span>' : '') + (fs ? '<span class="jg-dica" style="display:block">' + SINAIS.find(o => o[0] === fs)[1] + '</span>' : '') + '</span>' +
    '<span class="jg-cad-c">' + (JG.nivelDe(x.n) ? '<span class="jg-nv" title="nível">★' + String(JG.nivelDe(x.n)).replace('.', ',') + '</span>' : '') + '<span class="jg-pos">' + esc(x.pos) + '</span>' + (x.tel ? '<span title="tem telefone">📞</span>' : '') + '</span></button>' + (mu ? '' : flags(x)) + '</div>').join('') || '<div class="jg-dica">Nenhum jogador neste filtro.</div>';
  return h + '</div>' + rod('<button class="jg-btn" data-jg="voltar">Fechar</button>');
};
JG.cadSel = new Set(); JG.cadMulti = false;
const nSel = () => { const e = $('cadNSel'); if (e) e.textContent = JG.cadSel.size + (JG.cadSel.size === 1 ? ' selecionado' : ' selecionados'); };
JG.ACTS.cadMulti = () => { JG.cadMulti = !JG.cadMulti; JG.cadSel = new Set(); desenhar(); };
JG.ACTS.cadSel = d => { const n = d.n, el = document.querySelector('#jgSheet .jg-cad[data-n="' + CSS.escape(n) + '"]'); if (JG.cadSel.has(n)) JG.cadSel.delete(n); else JG.cadSel.add(n); if (el) el.classList.toggle('sel', JG.cadSel.has(n)); nSel(); };
JG.ACTS.cadSelTodos = () => { document.querySelectorAll('#jgSheet .jg-cad').forEach(l => { if (l.style.display !== 'none') { JG.cadSel.add(l.dataset.n); l.classList.add('sel'); } }); nSel(); };
JG.ACTS.cadSelLimpar = () => { JG.cadSel = new Set(); document.querySelectorAll('#jgSheet .jg-cad.sel').forEach(l => l.classList.remove('sel')); nSel(); };
JG.ACTS.cadMAplicar = async () => {
  const er = $('jgErro'); er.textContent = ''; const nomes = [...JG.cadSel], sit = $('cadMSit').value, pos = $('cadMPos').value;
  if (!nomes.length) { er.textContent = 'Marque pelo menos um jogador.'; return; }
  if (sit === '' && pos === '') { er.textContent = 'Escolha a situação e/ou a posição a aplicar.'; return; }
  const rot = [sit !== '' ? 'situação ' + ST[+sit].t : '', pos ? 'posição ' + pos : ''].filter(Boolean).join(' e ');
  if (!confirm('Aplicar ' + rot + ' a ' + nomes.length + ' jogador(es)?')) return;
  const a = ano(); JG.dados.pagos[a] = JG.dados.pagos[a] || {};
  nomes.forEach(n => { if (sit !== '') JG.dados.pagos[a][n] = +sit; if (pos) JG.dados.jogadores[n] = Object.assign({}, JG.dados.jogadores[n] || {}, {pos}); });
  JG.marcarMeta(); if (JG.atualizarFotos) JG.atualizarFotos();
  JG.cadMulti = false; JG.cadSel = new Set(); desenhar(); toast('💾 ' + nomes.length + ' cadastro(s) atualizado(s)', '#1B4E8C');
  const r = await JG.persistir('Cadastro: alteração em lote (' + nomes.length + ' jogadores)');
  toast(r.ok ? '✅ Alteração publicada' + JG.TXT.em : (r.motivo === 'sem-token' ? '💾 Salvo neste aparelho. ' + JG.TXT.conecte : '⚠️ ' + (r.msg || 'Não publicou')), r.ok ? '#5aa81a' : '#f59e0b');
};
let _tFlag = null, _nFlag = 0;
JG.ACTS.cadFlag = d => {
  const n = d.n, v = +d.v, a = ano(); if (JG.pagoDe(n, a) === v) return;
  (JG.dados.pagos[a] = JG.dados.pagos[a] || {})[n] = v; JG.marcarMeta();
  const row = document.querySelector('#jgSheet .jg-cad[data-n="' + CSS.escape(n) + '"]');
  if (row) row.querySelectorAll('.jg-flag').forEach(b => { const on = +b.dataset.v === v; b.classList.toggle('on', on); b.setAttribute('aria-pressed', on); });
  const L = linhas(), cont = {inad: L.filter(x => x.st === 0).length, conv: L.filter(x => x.st === 2).length};
  Object.keys(cont).forEach(k => { const e = document.querySelector('#jgSheet .jg-fl[data-f="' + k + '"] b'); if (e) e.textContent = cont[k]; });
  if (JG.atualizarFotos) JG.atualizarFotos();
  _nFlag++; clearTimeout(_tFlag);
  _tFlag = setTimeout(async () => { const q = _nFlag; _nFlag = 0; const r = await JG.persistir('Cadastro: situação (' + q + ' alteração(ões))');
    toast(r.ok ? '✅ Situação publicada' + JG.TXT.em : (r.motivo === 'sem-token' ? '💾 Salvo neste aparelho. ' + JG.TXT.conecte : '⚠️ ' + (r.msg || 'Não publicou')), r.ok ? '#5aa81a' : '#f59e0b'); }, 1500);
};
JG.ACTS.cadFiltro = (d) => { JG.cadFiltro = d.f; desenhar(); };
JG.ACTS.cadAno = d => { JG.anoCad = +d.a; JG.cadSel = new Set(); desenhar(); };
/* início de temporada: copia a situação do ano anterior ou reinicia a cobrança (convidados continuam convidados) */
const temSit = (n, a) => JG.pagoMarcado(n, a) !== null || JG.baseRows().some(r => r.nome === n && +r.ano === +a && (r.pago === 0 || r.pago === 1 || r.pago === 2));
JG.ACTS.cadIniciar = async d => {
  const a = ano(), p = a - 1, copiar = d.m === 'copiar';
  const jogou = new Set(Object.keys(JG.agregar(JG.diasDoAno(p))));
  const nomes = JG.roster().filter(n => temSit(n, p) || jogou.has(n));
  if (!nomes.length) { toast('Nenhum jogador com situação ou jogos em ' + p + '.', '#f59e0b'); return; }
  if (!confirm((copiar ? 'Copiar a situação de ' + p + ' para ' + a : 'Reiniciar a cobrança de ' + a + ' (todos inadimplentes, convidados mantidos)') + ' para ' + nomes.length + ' jogador(es)? A marcação atual de ' + a + ' desses jogadores será substituída.')) return;
  const m = JG.dados.pagos[a] = JG.dados.pagos[a] || {};
  nomes.forEach(n => { m[n] = copiar ? JG.pagoDe(n, p) : ((JG.pagoDe(n, p) === 2 || JG.pagoMarcado(n, a) === 2) ? 2 : 0); });
  JG.marcarMeta(); if (JG.atualizarFotos) JG.atualizarFotos(); desenhar();
  toast('💾 Situação de ' + a + ' atualizada (' + nomes.length + ' jogadores)', '#1B4E8C');
  const r = await JG.persistir('Cadastro: situação de ' + a + (copiar ? ' copiada de ' + p : ' (cobrança reiniciada)'));
  toast(r.ok ? '✅ Situação publicada' + JG.TXT.em : (r.motivo === 'sem-token' ? '💾 Salvo neste aparelho. ' + JG.TXT.conecte : '⚠️ ' + (r.msg || 'Não publicou')), r.ok ? '#5aa81a' : '#f59e0b');
};
JG.CHG.buscaJ = v => { const q = norm(v); document.querySelectorAll('#jgSheet .jg-lj').forEach(l => { l.style.display = (!q || l.dataset.nome.includes(q)) ? '' : 'none'; }); };

/* ── ficha ── */
JG.cad = null;
JG.ACTS.jogNovo = async () => { await garantirChave(); await JG.carregarNiveis(); JG.cad = {novo: true, nome: '', tel: '', travado: false}; ir('jogEd'); };
JG.ACTS.jogEdit = async d => {
  const n = d.n, j = JG.dados.jogadores[n] || {}; let tel = '', travado = false;
  if (await garantirChave()) tel = await JG.telDe(n); else if (j.tel) travado = true;
  let email = '', conta = null;
  if (JG.SB && JG.SB.ativo() && JG.eu && JG.eu.admin) { try { const p = (await JG.sbRpc('acessos_listar', {})).perfis.find(x => x.jogador === n); if (p) { email = p.email; conta = p; } } catch (e) {} }
  let situacao = '';
  if (JG.SB && JG.SB.ativo() && JG.eu && JG.eu.admin) { try { situacao = (await JG.sbRpc('acesso_situacao', {jogador: n})).situacao; } catch (e) {} }
  await JG.carregarNiveis();
  JG.cad = {novo: false, nome: n, tel, travado, email, situacao, conta}; ir('jogEd');
};
JG.ACTS.jogNovosIA = () => { JG.cadFiltro = 'novos'; ir('jog'); };
/* sinal de ativação do acesso, visto pelo administrador na ficha do jogador */
const SINAL = {ativado: ['ok', '🟢 <b>Ativado pelo usuário</b>'], aguardando: ['warn', '🟡 <b>Aguardando o primeiro acesso</b><br>A senha temporária ainda não foi trocada.'], pendente: ['warn', '🟡 <b>Cadastro aguardando autorização</b>'], bloqueado: ['warn', '🔴 <b>Acesso bloqueado</b>'], sem_acesso: ['warn', '⚪ <b>Sem acesso criado</b>']};
const sinalAcesso = k => SINAL[k] ? '<div class="jg-aviso ' + SINAL[k][0] + '" id="cadSinal"><span>' + SINAL[k][1] + '</span></div>' : '';
JG.sinalAcesso = sinalAcesso;
/* administrador secundário definido na ficha do jogador, só pelo master */
function papelHtml(){
  if (!(JG.eu && JG.eu.master)) return '';
  const p = JG.cad && JG.cad.conta;
  if (!p) return '<div class="jg-dica" style="margin-bottom:.4rem">Para torná-lo administrador, crie primeiro o acesso abaixo.</div>';
  if (p.master) return '<div class="jg-dica" style="margin-bottom:.4rem">⭐ Administrador master.</div>';
  if (p.status !== 'aprovado') return '<div class="jg-dica" style="margin-bottom:.4rem">Autorize o cadastro em Acessos e dados antes de torná-lo administrador.</div>';
  return '<div class="jg-dica">Perfil atual: <b>' + (p.admin ? 'Administrador secundário' : 'Jogador') + '</b></div>' +
    '<button type="button" class="jg-btn" data-jg="cadPapel" style="margin:.3rem 0 .6rem">' + (p.admin ? 'Remover administrador' : '🛡️ Tornar administrador secundário') + '</button><div class="jg-erro" id="jgErroPapel" style="display:block"></div>';
}
JG.papelHtml = papelHtml;
JG.ACTS.cadPapel = async () => {
  const p = JG.cad && JG.cad.conta; if (!p || !(JG.eu && JG.eu.master)) return;
  const novo = !p.admin, n = JG.cad.nome;
  if (!confirm(novo ? 'Tornar ' + n + ' administrador secundário?\n\nEle poderá lançar partidas, alterar o cadastro (inclusive a situação de pagamento) e criar acessos para jogadores.' : 'Remover ' + n + ' da administração?')) return;
  try {
    await JG.sbRpc('acesso_alterar', {user_id: p.user_id, admin: novo});
    p.admin = novo; const el = $('cadPapel'); if (el) el.innerHTML = papelHtml(); toast(novo ? '✅ Agora é administrador' : 'Administração removida', '#5aa81a');
  } catch (e) { const er = $('jgErroPapel'); if (er) er.textContent = e.message || 'Não consegui alterar o perfil.'; }
};
SC.jogEd = () => {
  const c = JG.cad, n = c.nome, j = JG.dados.jogadores[n] || {}, pos = c.novo ? 'MEI' : JG.posDe(n), st = c.novo ? 1 : JG.pagoDe(n, ano()), ap = (j.apelidos || []).join(', ');
  let h = cab(c.novo ? 'Novo jogador' : n) + '<div class="jg-sh-b">';
  const fotoAtual = c.foto !== undefined ? c.foto : (c.novo ? '' : JG.fotoDe(n));
  h += '<label class="jg-lb">Foto do jogador</label><div class="jg-foto"><div id="cadFotoPrev">' + (fotoAtual ? '<img class="jg-av g" src="' + fotoAtual + '" alt="">' : '<span class="jg-av jg-av-i g">' + esc(iniciais(n) || '?') + '</span>') + '</div>' +
    '<div class="jg-foto-bt"><label class="jg-btn">📷 Tirar foto<input type="file" accept="image/*" capture="user" hidden data-jgch="cadFoto"></label><label class="jg-btn">🖼️ Galeria<input type="file" accept="image/*" hidden data-jgch="cadFoto"></label><button type="button" class="jg-btn jg-perigo" data-jg="cadFotoDel"' + (fotoAtual ? '' : ' style="display:none"') + ' id="cadFotoDel">Remover</button></div></div>' +
    '<div class="jg-dica">A foto é reduzida automaticamente e aparece <b>publicamente</b> no site, ao lado do nome nos destaques da Visão Geral. Use somente com a autorização do jogador.</div>';
  h += '<label class="jg-lb">Nome completo</label><input class="jg-in" id="cadNome" value="' + esc(n) + '"' + (c.novo ? ' placeholder="Como aparece nas estatísticas"' : ' readonly') + ' autocomplete="off">';
  if (!c.novo) h += '<div class="jg-dica">O nome não pode ser alterado aqui porque está ligado a todas as partidas e estatísticas.</div>';
  h += '<label class="jg-lb">Apelido (separe vários por vírgula)</label><input class="jg-in" id="cadAp" value="' + esc(ap) + '" placeholder="Como aparece na súmula, ex.: Dudu" autocomplete="off">';
  h += '<label class="jg-lb">Posição</label><select class="jg-in" id="cadPos">' + POS.map(p => '<option' + (p === pos ? ' selected' : '') + '>' + p + '</option>').join('') + '</select>';
  h += JG.blocoIdadeFicha();
  h += JG.blocoNivelFicha();
  h += '<label class="jg-lb">Indicado para o racha por</label><select class="jg-in" id="cadInd"><option value="">Não informado</option>' +
    [...new Set(JG.roster().concat(j.indicado ? [j.indicado] : []))].filter(x => x !== n).sort((a, b) => a.localeCompare(b, 'pt-BR')).map(x => '<option' + (x === j.indicado ? ' selected' : '') + '>' + esc(x) + '</option>').join('') + '</select>';
  h += '<label class="jg-lb">Situação em ' + ano() + '</label><div class="jg-seg tres">' + [[1, 'Adimplente'], [0, 'Inadimplente'], [2, 'Convidado']].map(o => '<label><input type="radio" name="cadAd" value="' + o[0] + '"' + (st === o[0] ? ' checked' : '') + '><span>' + o[1] + '</span></label>').join('') + '</div>' +
    '<div class="jg-dica">Convidado joga eventualmente e não é mensalista: fica fora do ranking padrão (que mostra só adimplentes) e aparece nos filtros Todos e Convidados.</div>';
  h += '<label class="jg-lb">Telefone de contato</label>';
  if (!JG.telDisponivel()) h += '<div class="jg-aviso warn"><span>Este navegador não oferece criptografia, então o telefone não pode ser guardado aqui.</span></div>';
  else if (!JG.telSenhaPropria()) h += '<div class="jg-aviso warn"><span>O arquivo de dados é público. Para guardar telefones com segurança (criptografados), defina antes uma <b>senha própria</b> de lançamento: a senha padrão está no código do site.</span><button class="jg-mini" data-jg="trocarSenha">🔑 Definir senha</button></div>';
  else if (c.travado || (!JG.telDesbloqueado() && !c.novo && j.tel)) h += '<div class="jg-aviso warn"><span>🔒 Telefones protegidos. Digite a senha de lançamento para ver ou alterar.</span></div><input type="password" class="jg-in" id="cadSenha" placeholder="Senha de lançamento" autocomplete="current-password"><button class="jg-btn" data-jg="cadDesbloq" style="margin-top:.4rem">Desbloquear telefones</button>';
  else if (!JG.telDesbloqueado()) h += '<div class="jg-aviso warn"><span>🔒 Digite a senha de lançamento para guardar telefones neste aparelho.</span></div><input type="password" class="jg-in" id="cadSenha" placeholder="Senha de lançamento" autocomplete="current-password"><button class="jg-btn" data-jg="cadDesbloq" style="margin-top:.4rem">Desbloquear telefones</button>';
  else h += '<input class="jg-in" id="cadTel" type="tel" inputmode="tel" value="' + esc(c.tel) + '" placeholder="(82) 99999-9999" autocomplete="off"><div class="jg-dica">' + (JG.SB && JG.SB.ativo() ? '🔒 Visível só para administradores e para o próprio jogador (quando ele tem acesso).' : '🔒 Guardado criptografado: só quem tem a senha de lançamento consegue ler.') + '</div>';
  if (!c.novo && JG.SB && JG.SB.ativo() && JG.eu && JG.eu.admin) h += '<div class="jg-bl"><div class="jg-bl-h"><b>Acesso do jogador</b></div>' + sinalAcesso(c.situacao) + '<div id="cadPapel">' + papelHtml() + '</div><div class="jg-dica">No primeiro acesso, o jogador é levado a criar a própria senha.</div>' +
    '<input type="email" id="cadEmail" class="jg-in" autocomplete="off" inputmode="email" autocapitalize="off" placeholder="E-mail do jogador" value="' + esc(c.email || '') + '">' +
    '<label class="jg-lb">Senha temporária</label><input type="text" id="cadSenhaTemp" class="jg-in" autocomplete="off" autocapitalize="off" spellcheck="false" value="' + JG.senhaProvisoria() + '">' +
    '<button type="button" class="jg-btn jg-pri" data-jg="sbAcessoTemp">🔑 ' + (c.email ? 'Definir nova senha temporária' : 'Vincular com senha temporária') + '</button>' +
    '<div class="jg-erro" id="jgErroEmail" style="display:block"></div><div class="jg-ok" id="jgOkEmail"></div><div id="cadMsgAcesso"></div></div>';
  h += '<div class="jg-erro" id="jgErro"></div></div>';
  return h + rod('<button class="jg-btn" data-jg="voltar">Cancelar</button><button class="jg-btn jg-pri" data-jg="jogSalvar">Salvar cadastro</button>');
};
function mostraFoto(f){ const pv = $('cadFotoPrev'); if (pv) pv.innerHTML = f ? '<img class="jg-av g" src="' + f + '" alt="">' : '<span class="jg-av jg-av-i g">' + esc(iniciais(($('cadNome') || {}).value || JG.cad.nome) || '?') + '</span>'; const b = $('cadFotoDel'); if (b) b.style.display = f ? '' : 'none'; }
JG.CHG.cadFoto = async (v, el) => {
  const f = el.files && el.files[0]; if (!f) return; const er = $('jgErro'); if (er) er.textContent = '';
  try { const d = await fotoQuadrada(f, 128); if (!FOTO_OK.test(d)) throw new Error('Formato de imagem não suportado.'); JG.cad.foto = d; mostraFoto(d); }
  catch (e) { if (er) er.textContent = e.message || 'Não consegui ler a foto.'; }
  el.value = '';
};
JG.ACTS.cadFotoDel = () => { JG.cad.foto = ''; mostraFoto(''); };
/* foto enviada pelo próprio usuário, em Minha conta */
async function salvarMinhaFoto(foto){
  const n = JG.eu && JG.eu.jogador, er = $('jgErroFoto'); if (!n) return; if (er) er.textContent = '';
  try {
    const r = await JG.sbRpc('minha_foto_definir', {foto});
    const j = Object.assign({}, JG.dados.jogadores[n] || {}, {foto_em: r.foto_em}); if (foto) j.foto = foto; else delete j.foto;
    JG.dados.jogadores[n] = j; if (JG.atualizarFotos) JG.atualizarFotos(); desenhar(); toast(foto ? '✅ Foto salva' : 'Foto removida', '#5aa81a');
  } catch (e) { if (er) er.textContent = e.message || 'Não consegui salvar a foto.'; }
}
JG.CHG.minhaFoto = async (v, el) => {
  const f = el.files && el.files[0]; if (!f) return; const er = $('jgErroFoto'); if (er) er.textContent = '';
  let d = '';
  try { d = await fotoQuadrada(f, 128); if (!FOTO_OK.test(d)) throw new Error('Formato de imagem não suportado.'); }
  catch (e) { if (er) er.textContent = e.message || 'Não consegui ler a foto.'; el.value = ''; return; }
  el.value = ''; await salvarMinhaFoto(d);
};
JG.ACTS.minhaFotoDel = async () => { if (confirm('Remover a sua foto do site?')) await salvarMinhaFoto(''); };
JG.ACTS.cadDesbloq = async () => {
  const er = $('jgErro'); er.textContent = '';
  try { await JG.telDesbloquear(($('cadSenha') || {}).value || ''); const c = JG.cad, nome = ($('cadNome') || {}).value || c.nome; if (!c.novo) c.tel = await JG.telDe(c.nome); c.travado = false; c._rascunho = lerForm(); desenhar(); restaurar(c._rascunho); }
  catch (e) { er.textContent = e.message || String(e); }
};
function lerForm(){ const g = id => ($(id) || {}).value, ad = document.querySelector('input[name="cadAd"]:checked'); return {nome: g('cadNome'), idade: g('cadIdade'), ap: g('cadAp'), pos: g('cadPos'), ad: ad ? ad.value : null}; }
function restaurar(r){ if (!r) return; const s = (id, v) => { if ($(id) && v != null) $(id).value = v; }; s('cadNome', r.nome); s('cadIdade', r.idade); s('cadAp', r.ap); s('cadPos', r.pos); if (r.ad != null) { const x = document.querySelector('input[name="cadAd"][value="' + r.ad + '"]'); if (x) x.checked = true; } }
const campo_ = id => (($(id) || {}).value || '');
JG.ACTS.jogSalvar = async () => {
  const c = JG.cad, er = $('jgErro'); er.textContent = '';
  const nome = c.novo ? JG.canon(JG.nomeProprio($('cadNome').value || '')) : c.nome;
  if (nome.length < 2) { er.textContent = 'Informe o nome do jogador.'; return; }
  if (c.novo && JG.roster().some(x => norm(x) === norm(nome))) { er.textContent = 'Já existe um jogador com esse nome. Abra o cadastro dele na lista.'; return; }
  const aps = [...new Set($('cadAp').value.split(/[,;]/).map(x => x.replace(/\s+/g, ' ').trim()).filter(Boolean))];
  for (const a of aps) { const d = JG.roster().find(x => x !== nome && (norm(x) === norm(a) || apelidosDe(x).some(y => norm(y) === norm(a)))); if (d) { er.textContent = 'O apelido “' + a + '” já pertence a ' + d + '.'; return; } }
  const pos = $('cadPos').value, adEl = document.querySelector('input[name="cadAd"]:checked'), sit = adEl ? +adEl.value : 1;
  const cid = $('cadIdade'), fx = cid ? +cid.value || 0 : null;
  const j = Object.assign({}, JG.dados.jogadores[nome] || {}); j.pos = pos;
  const ind = campo_('cadInd'); if (ind) j.indicado = ind; else delete j.indicado;
  if (c.foto !== undefined) { if (c.foto) j.foto = c.foto; else delete j.foto; }
  if (aps.length) j.apelidos = aps; else delete j.apelidos;
  const campo = $('cadTel');
  if (campo) {
    const f = fmtTel(campo.value);
    if (f === null) { er.textContent = 'Telefone inválido. Use DDD + número, ex.: (82) 99999-9999.'; return; }
    if (JG.SB && JG.SB.ativo()) { j.tel = f || ''; } else if (f) { if (!(await garantirChave())) { er.textContent = 'Desbloqueie os telefones com a senha de lançamento.'; return; } j.tel = await cifrar(f, KEY); } else delete j.tel;
  }
  JG.dados.jogadores[nome] = j;
  JG.salvarNivelFicha(nome);
  if (fx !== null) JG.definirFaixa(nome, fx);
  (JG.dados.pagos[ano()] = JG.dados.pagos[ano()] || {})[nome] = sit;
  JG.marcarMeta();
  if (JG.iaNovos) JG.iaNovos = JG.iaNovos.filter(x => x !== nome);
  if (JG.atualizarFotos) JG.atualizarFotos();
  voltar(); toast('💾 Cadastro de ' + nome + ' salvo', '#1B4E8C');
  const r = await JG.persistir('Cadastro de jogador: ' + nome);
  toast(r.ok ? '✅ Cadastro publicado' + JG.TXT.em : (r.motivo === 'sem-token' ? '💾 Salvo neste aparelho. ' + JG.TXT.conecte : '⚠️ ' + (r.msg || 'Não publicou')), r.ok ? '#5aa81a' : '#f59e0b');
  if (JG.ui.tela === 'jog') desenhar();
};
JG.cadTestes = {fmtTel};
})();

/* ══════════════════════════════════════════════════════════════
   JOGOS DO ANO — preencher o lançamento do dia com IA a partir da foto das anotações.
   Fluxo: foto → leitura pela IA (JSON) → conferência dos nomes e do resumo → aplicar no formulário do dia.
   A chave da API (opcional) fica só neste aparelho. Sem chave, há o modo manual: copiar as instruções,
   conversar com o Claude e colar a resposta aqui.
   ══════════════════════════════════════════════════════════════ */
(function(){
'use strict';
const JG = window.JOGOS, I = JG._int;
if (!I) return;
const {SC, ir, trocar, desenhar, voltar, cab, rod, clone, uniq, toast, LET, proxPar} = I;
const {$, esc, norm} = JG;
const K = {key: 'parebas_ai_key', model: 'parebas_ai_model'};
const MODELO_PADRAO = 'claude-sonnet-5-5';
const API = 'https://api.anthropic.com/v1/messages';
const ls = {
  get: k => { try { return localStorage.getItem(k) || ''; } catch (e) { return ''; } },
  set: (k, v) => { try { localStorage.setItem(k, v); } catch (e) {} },
  del: k => { try { localStorage.removeItem(k); } catch (e) {} }
};
JG.iaChave = () => ls.get(K.key);
JG.iaModelo = () => ls.get(K.model) || MODELO_PADRAO;

/* ── instruções para a IA (também usadas no modo manual) ── */
JG.iaPrompt = function(){
  const nomes = JG.roster();
  return [
    'Você lê a foto da súmula manuscrita de um racha de Fut7 (Perebas Society Laguna) e devolve os dados do dia em JSON, sem nenhum texto fora do JSON.',
    '',
    'Como é a súmula (folha impressa com campos preenchidos a caneta):',
    '- No alto há a "ordem de chegada" (1º, 2º, 3º... até 28º), uma lista de nomes. Devolva em "ordem_chegada", na ordem escrita. Ela NÃO define os times do jogo.',
    '- Abaixo há uma tabela por partida ("1ª partida", "2ª partida"...), com o time AZUL à esquerda e o time VERMELHO à direita e o "placar final" no centro (azul à esquerda, vermelho à direita).',
    '- Cada linha da tabela é um jogador. No lado AZUL as colunas são, da esquerda para a direita: A, G e o nome. No lado VERMELHO: o nome, G e A. G = gols do jogador naquele jogo; A = assistências. Os valores são risquinhos ou números (|| ou 2 = dois). Cuidado: a ordem das colunas é invertida entre os lados.',
    '- Nome RISCADO (cortado) significa que a pessoa não jogou aquela partida: ignore. Se o nome foi reescrito ao lado, vale o novo.',
    '- Tabelas em branco (partidas que não aconteceram) devem ser ignoradas.',
    '- Às vezes há um nome escrito junto ao placar. Se estiver em um dos times da partida e a folha indicar "zaga menos vazada", coloque em "zmv". Se o significado não estiver claro, NÃO assuma: registre em "duvidas".',
    '',
    'Siglas do racha: G = gol; AS ou A = assistência; GC = gol contra; CAM = cartão amarelo; CAZ = cartão azul; CAV = cartão vermelho; ZMV = zaga menos vazada; MEN = marcou e não foi; "7h15" = chegou antes das 7h15. Se a folha não tiver campo para cartões, MEN ou 7h15, deixe vazio e não invente.',
    '',
    'Jogadores cadastrados (use exatamente esta grafia quando reconhecer a pessoa; a súmula costuma trazer apelidos e primeiros nomes): ' + nomes.join(', ') + '.',
    'Quem não está na lista e é avulso do dia aparece como Convidado 1, Convidado 2 etc. Se houver um nome que não está na lista e não é convidado, escreva-o exatamente como lido. Não force um nome parecido: se há dois cadastrados possíveis, escreva o nome como lido.',
    '',
    'Formato da resposta (JSON puro):',
    '{',
    '  "data": "AAAA-MM-DD" ou null (só se a data estiver escrita na folha; se vier só dia e mês, use o ano ' + new Date().getFullYear() + '),',
    '  "ordem_chegada": ["Nome", ...],',
    '  "times": {"A": [], "B": [], "C": [], "D": []},   // preencha só se a folha trouxer os times do dia por letra; senão deixe tudo vazio',
    '  "chegaram": [], "men": [],                          // só se a folha marcar; senão vazio',
    '  "partidas": [',
    '    {"n": 1, "A": ["jogadores do time AZUL"], "B": ["jogadores do time VERMELHO"], "placarA": 2, "placarB": 3, "res": "A" | "B" | "E" | null, "pen": null, "zmv": [],',
    '     "eventos": [',
    '       {"tipo": "gol", "jogador": "Nome", "assistencia": "Nome" ou null},',
    '       {"tipo": "assistencia", "jogador": "Nome"},   // assistência marcada na coluna A sem ligação com um gol específico',
    '       {"tipo": "gol_contra", "jogador": "Nome de quem fez o gol contra"},',
    '       {"tipo": "cartao_amarelo" | "cartao_azul" | "cartao_vermelho", "jogador": "Nome"}',
    '     ]}',
    '  ],',
    '  "duvidas": ["frases curtas sobre tudo o que estava ilegível, ambíguo ou que você preferiu não assumir"]',
    '}',
    '',
    'Regras:',
    '1. "A" é sempre o time AZUL e "B" é sempre o VERMELHO. "placarA" é o placar do azul e "placarB" o do vermelho.',
    '2. "res" é "A" se o azul venceu, "B" se o vermelho venceu e "E" se empatou; deduza pelo placar final.',
    '3. Cada gol vira um evento "gol" com o autor (dois gols do mesmo jogador são dois eventos). Cada assistência da coluna A vira um evento "assistencia". Se o autor do gol não for legível, não crie o evento e explique em "duvidas".',
    '4. Confira cada partida: a soma dos gols marcados na tabela de um time deve bater com o placar final. Se não bater, mantenha só o que está legível e registre a diferença em "duvidas".',
    '5. Não invente. O que não aparece na foto fica null, [] ou ausente. Nome ou número ilegível vai em "duvidas", nunca como palpite.',
    '6. Se houver mais de uma foto, elas são partes da mesma súmula do mesmo dia (as partidas seguintes continuam a numeração).',
    '7. Responda só com o JSON.'
  ].join('\n');
};

/* ── foto: reduzir para caber na API e no celular ── */
function reduzir(file, max){
  return new Promise((ok, no) => {
    const url = URL.createObjectURL(file), img = new Image();
    img.onload = () => {
      try {
        const k = Math.min(1, (max || 1800) / Math.max(img.naturalWidth, img.naturalHeight)), w = Math.max(1, Math.round(img.naturalWidth * k)), h = Math.max(1, Math.round(img.naturalHeight * k));
        const c = document.createElement('canvas'); c.width = w; c.height = h;
        const x = c.getContext('2d'); x.fillStyle = '#fff'; x.fillRect(0, 0, w, h); x.drawImage(img, 0, 0, w, h);
        const d = c.toDataURL('image/jpeg', 0.85); URL.revokeObjectURL(url);
        ok({dataUrl: d, b64: d.split(',')[1], mt: 'image/jpeg'});
      } catch (e) { URL.revokeObjectURL(url); no(e); }
    };
    img.onerror = () => { URL.revokeObjectURL(url); no(new Error('Não consegui abrir a imagem.')); };
    img.src = url;
  });
}

/* ── chamada à API ── */
async function chamarIA(imgs){
  const key = JG.iaChave(); if (!key) throw new Error('Configure a chave da IA primeiro.');
  const ctl = new AbortController(), to = setTimeout(() => ctl.abort(), 120000);
  const conteudo = imgs.map(m => ({type: 'image', source: {type: 'base64', media_type: m.mt, data: m.b64}}));
  conteudo.push({type: 'text', text: 'Leia ' + (imgs.length > 1 ? 'estas fotos da súmula' : 'esta foto da súmula') + ' e responda só com o JSON.'});
  let r;
  try {
    r = await fetch(API, {method: 'POST', signal: ctl.signal, headers: {'content-type': 'application/json', 'x-api-key': key, 'anthropic-version': '2023-06-01', 'anthropic-dangerous-direct-browser-access': 'true'},
      body: JSON.stringify({model: JG.iaModelo(), max_tokens: 8000, system: JG.iaPrompt(), messages: [{role: 'user', content: conteudo}]})});
  } catch (e) { clearTimeout(to); throw new Error(e.name === 'AbortError' ? 'A IA demorou demais para responder. Tente de novo.' : 'Não consegui falar com a API da Anthropic (sem internet ou bloqueio do navegador).'); }
  clearTimeout(to);
  let j = null; try { j = await r.json(); } catch (e) {}
  if (!r.ok) {
    const m = j && j.error && j.error.message ? j.error.message : ('erro ' + r.status);
    if (r.status === 401) throw new Error('Chave da IA inválida ou revogada. Confira em ⚙️ Chave da IA.');
    if (r.status === 429) throw new Error('Limite de uso da API atingido. Aguarde um pouco e tente de novo.');
    throw new Error('A API recusou o pedido: ' + m);
  }
  const txt = ((j && j.content) || []).filter(b => b.type === 'text').map(b => b.text).join('\n');
  if (!txt.trim()) throw new Error('A IA não devolveu texto.');
  return txt;
}

function extrairJson(txt){
  const a = txt.indexOf('{'), b = txt.lastIndexOf('}');
  if (a < 0 || b <= a) throw new Error('A resposta não trouxe um JSON.');
  try { return JSON.parse(txt.slice(a, b + 1)); } catch (e) { throw new Error('Não consegui interpretar a resposta da IA (JSON inválido).'); }
}

/* ── normalização do que a IA devolveu ── */
const arrNomes = a => (Array.isArray(a) ? a : []).map(x => String(x == null ? '' : x).replace(/\s+/g, ' ').trim()).filter(Boolean);
const TIPO = {assistencia: 'as', as: 'as', gol: 'g', g: 'g', gol_contra: 'gc', gc: 'gc', cartao_amarelo: 'cam', cam: 'cam', amarelo: 'cam', cartao_azul: 'caz', caz: 'caz', azul: 'caz', cartao_vermelho: 'cav', cav: 'cav', vermelho: 'cav'};
function normalizar(o){
  const out = {data: /^\d{4}-\d{2}-\d{2}$/.test(o && o.data) ? o.data : '', times: {A: [], B: [], C: [], D: []}, chegaram: arrNomes(o && o.chegaram), men: arrNomes(o && o.men), partidas: [], duvidas: arrNomes(o && o.duvidas), ordem: arrNomes(o && o.ordem_chegada)};
  LET.forEach(l => { out.times[l] = arrNomes(o && o.times && o.times[l]); });
  (Array.isArray(o && o.partidas) ? o.partidas : []).forEach((p, i) => {
    const ev = [];
    (Array.isArray(p.eventos) ? p.eventos : []).forEach(e => {
      const k = TIPO[norm(e && e.tipo).replace(/\s+/g, '_')]; const j = String((e && e.jogador) || '').replace(/\s+/g, ' ').trim();
      if (!k || !j) return;
      const as = k === 'g' && e.assistencia ? String(e.assistencia).replace(/\s+/g, ' ').trim() : '';
      ev.push({k, j, as});
    });
    const L = v => LET.includes(String(v || '').toUpperCase()) ? String(v).toUpperCase() : '';
    const num = v => (v === null || v === undefined || v === '' || isNaN(+v)) ? null : +v;
    out.partidas.push({n: +p.n || i + 1, tA: L(p.tA), tB: L(p.tB), A: arrNomes(p.A), B: arrNomes(p.B), placarA: num(p.placarA), placarB: num(p.placarB),
      res: ['A', 'B', 'E'].includes(p.res) ? p.res : '', pen: ['A', 'B'].includes(p.pen) ? p.pen : '', zmv: arrNomes(p.zmv), ev});
  });
  out.partidas = out.partidas.filter(p => p.A.length || p.B.length || p.ev.length);
  return out;
}

/* ── reconhecimento de nomes ── */
function lev(a, b){
  const m = a.length, n = b.length; if (!m) return n; if (!n) return m;
  let prev = Array.from({length: n + 1}, (_, j) => j);
  for (let i = 1; i <= m; i++) { const cur = [i]; for (let j = 1; j <= n; j++) cur[j] = Math.min(prev[j] + 1, cur[j - 1] + 1, prev[j - 1] + (a[i - 1] === b[j - 1] ? 0 : 1)); prev = cur; }
  return prev[n];
}
const RE_CONV = /^(convidad[oa]s?|conv\.?|convid\.?)\s*(\d+)?$/;
const aliasMapa = () => { const m = {}; Object.keys(JG.RENOMES || {}).forEach(a => { m[norm(a)] = JG.RENOMES[a]; }); Object.keys(JG.dados.jogadores).forEach(n => ((JG.dados.jogadores[n] || {}).apelidos || []).forEach(a => { m[norm(a)] = n; })); return m; };
function reconhecer(raw, roster){
  const t = norm(raw); if (!t) return null;
  const mc = t.match(RE_CONV); if (mc) return {nivel: 'conv', sel: '__conv', num: mc[2] ? +mc[2] : 0, sug: []};
  const ex = roster.find(x => norm(x) === t); if (ex) return {nivel: 'ok', sel: ex, sug: []};
  const al = aliasMapa()[t]; if (al && roster.includes(al)) return {nivel: 'ok', sel: al, sug: []};
  const tk = t.split(' '), cand = [];
  roster.forEach(x => {
    const nx = norm(x), tx = nx.split(' ');
    if (nx.startsWith(t + ' ') || t.startsWith(nx + ' ') || tk.every(w => tx.includes(w)) || tx.every(w => tk.includes(w))) cand.push({x, d: 0});
    else if (t.length >= 4 && nx.includes(t)) cand.push({x, d: 0.7});
    else if (tk.length === 2 && tk[1].length === 1 && tx.length > 1 && lev(tx[0], tk[0]) <= 1 && tx.slice(1).some(w => w[0] === tk[1])) cand.push({x, d: 0.3});
    else { const d = lev(t, nx), lim = Math.max(1, Math.floor(Math.max(t.length, nx.length) * 0.25)); if (d <= lim) cand.push({x, d}); else { const d1 = lev(tk[0], tx[0]); if (tk.length === 1 && tk[0].length >= 4 && d1 <= 1) cand.push({x, d: d1 + 0.5}); } }
  });
  cand.sort((a, b) => a.d - b.d);
  const sug = cand.slice(0, 4).map(c => c.x);
  if (cand.length === 1 || (cand.length > 1 && cand[0].d < cand[1].d)) return {nivel: 'prov', sel: cand[0].x, sug};
  return {nivel: 'nao', sel: '', sug};
}
function todosBrutos(o){
  const s = new Set(); const add = n => { if (n) s.add(n); };
  o.ordem.forEach(add); LET.forEach(l => o.times[l].forEach(add)); o.chegaram.forEach(add); o.men.forEach(add);
  o.partidas.forEach(p => { p.A.forEach(add); p.B.forEach(add); p.zmv.forEach(add); p.ev.forEach(e => { add(e.j); add(e.as); }); });
  return [...s];
}
const capitaliza0 = s => String(s).replace(/\s+/g, ' ').trim().split(' ').map(w => /^s[rp]$/i.test(w) ? w.toUpperCase() : w.charAt(0).toUpperCase() + w.slice(1)).join(' ');

const capitaliza = s => JG.nomeProprio ? JG.nomeProprio(s) : capitaliza0(s);

/* ── da leitura para o formulário do dia ── */
function construir(){
  const st = JG.ia, o = st.out, avisos = [], conv = {};
  const usadosConv = new Set(Object.values(st.nomes).filter(x => x.nivel === 'conv' && x.num).map(x => 'Convidado ' + x.num));
  const fin = raw => {
    const n = st.nomes[raw]; if (!n || !n.sel || n.sel === '__ign') return null;
    if (n.sel === '__novo') return JG.canon((st.novos && st.novos[raw] && st.novos[raw].nome) || capitaliza(raw));
    if (n.sel === '__conv') {
      if (n.num) return 'Convidado ' + n.num;
      if (!conv[raw]) { let i = 1; while (usadosConv.has('Convidado ' + i)) i++; usadosConv.add('Convidado ' + i); conv[raw] = 'Convidado ' + i; }
      return conv[raw];
    }
    return n.sel;
  };
  const lista = a => uniq(a.map(fin).filter(Boolean));
  const times = {}; LET.forEach(l => { times[l] = lista(o.times[l]); });
  let nt = 2; LET.forEach((l, i) => { if (times[l].length) nt = Math.max(nt, i + 1); });
  const dupT = uniq(LET.reduce((s, l) => s.concat(times[l]), []).filter((n, i, a) => a.indexOf(n) !== i));
  if (dupT.length) avisos.push('Jogador em dois times do dia: ' + dupT.join(', ') + '.');
  const f = {data: st.data, times, chegaram: lista(o.chegaram), men: lista(o.men), ordem: lista(o.ordem), partidas: []};
  o.partidas.forEach((p, i) => {
    LET.forEach((l, k) => { if (p.tA === l || p.tB === l) nt = Math.max(nt, k + 1); });
    const prov = {partidas: f.partidas, nt};
    let [tA, tB] = p.tA && p.tB ? [p.tA, p.tB] : proxPar(prov);
    if (p.tA && !p.tB) tB = LET.slice(0, nt).find(l => l !== p.tA) || 'B';
    if (!p.tA && p.tB) tA = LET.slice(0, nt).find(l => l !== p.tB) || 'A';
    let A = lista(p.A), B = lista(p.B);
    if (!A.length) A = (times[tA] || []).slice();
    if (!B.length) B = (times[tB] || []).filter(n => !A.includes(n));
    const ev = {}; const soma = (n, k) => { if (!n) return; (ev[n] = ev[n] || {})[k] = ((ev[n] || {})[k] || 0) + 1; };
    p.ev.forEach(e => {
      const j = fin(e.j); if (!j) return;
      if (!A.includes(j) && !B.includes(j)) { avisos.push('Jogo ' + (i + 1) + ': ' + j + ' tem evento, mas não está em nenhum time desta partida (o evento será ignorado).'); return; }
      soma(j, e.k); if (e.k === 'g' && e.as) { const a = fin(e.as); if (a) { if (!A.includes(a) && !B.includes(a)) avisos.push('Jogo ' + (i + 1) + ': assistência de ' + a + ' ignorada (fora dos times da partida).'); else soma(a, 'as'); } }
    });
    const [ga, gb] = JG.placar({A, B, ev});
    let res = p.res;
    if (!res && p.placarA != null && p.placarB != null) res = p.placarA > p.placarB ? 'A' : p.placarA < p.placarB ? 'B' : 'E';
    if (!res && (ga + gb) > 0) res = ga > gb ? 'A' : ga < gb ? 'B' : 'E';
    if (!res) avisos.push('Jogo ' + (i + 1) + ': resultado não identificado (escolha na tela da partida).');
    if (p.placarA != null && p.placarB != null && (ga !== p.placarA || gb !== p.placarB)) avisos.push('Jogo ' + (i + 1) + ': placar lido ' + p.placarA + ' × ' + p.placarB + ', mas os gols lançados dão ' + ga + ' × ' + gb + '. Confira os gols.');
    const dup = A.filter(n => B.includes(n)); if (dup.length) avisos.push('Jogo ' + (i + 1) + ': ' + dup.join(', ') + ' aparece nos dois times.');
    if (!A.length || !B.length) avisos.push('Jogo ' + (i + 1) + ': time sem jogadores.');
    const zmv = lista(p.zmv).filter(n => A.includes(n) || B.includes(n));
    f.partidas.push(Object.assign({tA, tB, A, B, res: res || '', zmv, ev}, i === 0 && res === 'E' && p.pen && nt > 2 ? {pen: p.pen} : {}));
  });
  f.nt = nt;
  const dentro = new Set(f.partidas.length ? f.partidas[0].A.concat(f.partidas[0].B) : []);
  const fora = f.chegaram.filter(n => f.partidas.length && !dentro.has(n)); if (fora.length) avisos.push('Chegaram antes das 7h15, mas não estão no 1º jogo: ' + fora.join(', ') + '.');
  return {f, avisos};
}
const pendentes = () => Object.values(JG.ia.nomes).filter(n => !n.sel).length;

/* ── telas ── */
JG.ACTS.iaAbrir = () => { JG.ia = JG.ia || {}; ir('ia'); };
SC.ia = () => {
  const tem = !!JG.iaChave();
  let h = cab('Preencher com IA') + '<div class="jg-sh-b">';
  h += '<p class="jg-dica">Tire uma foto da súmula (times, gols, assistências e cartões). A IA lê, reconhece os jogadores cadastrados e monta o dia. Você confere tudo antes de aplicar e ainda revisa no lançamento antes de salvar.</p>';
  if (tem) {
    h += '<div class="jg-ia-bt"><label class="jg-btn jg-pri jg-grande">📷 Tirar foto<input type="file" accept="image/*" capture="environment" hidden data-jgch="iaFoto"></label>' +
      '<label class="jg-btn jg-grande">🖼️ Escolher da galeria (uma ou mais)<input type="file" accept="image/*" multiple hidden data-jgch="iaFoto"></label></div>';
  } else {
    h += '<div class="jg-aviso warn"><span>Para ler a foto direto no app, configure a chave da IA (uma vez). Sem chave, use o modo manual abaixo.</span><button class="jg-mini" data-jg="iaCfg">⚙️ Configurar</button></div>';
  }
  h += '<div id="iaSt" class="jg-ok"></div><div class="jg-erro" id="jgErro"></div>';
  h += '<details class="jg-novo"' + (tem ? '' : ' open') + '><summary>Modo manual, sem chave (usa o seu Claude)</summary>' +
    '<ol class="jg-ol"><li>Toque em <b>Copiar instruções</b>.</li><li>No app do Claude, cole as instruções e anexe a foto da súmula.</li><li>Copie a resposta (o JSON) e cole abaixo.</li></ol>' +
    '<button class="jg-btn" data-jg="iaCopiar">📋 Copiar instruções</button>' +
    '<textarea id="iaTxt" class="jg-in" rows="5" style="min-height:110px;padding:10px" placeholder="Cole aqui a resposta do Claude"></textarea>' +
    '<button class="jg-btn jg-pri" data-jg="iaLerTxt">Ler resposta</button></details>';
  if (tem) h += '<div class="jg-acoes" style="margin-top:.6rem"><button class="jg-mini" data-jg="iaCfg">⚙️ Chave da IA</button></div>';
  return h + '</div>' + rod('<button class="jg-btn" data-jg="voltar">Voltar</button>');
};
JG.ACTS.iaCopiar = async () => {
  const t = JG.iaPrompt(), er = $('jgErro');
  try { await navigator.clipboard.writeText(t); toast('Instruções copiadas. Cole no Claude e anexe a foto.', '#1B4E8C'); }
  catch (e) { const ta = $('iaTxt'); if (ta) { ta.value = t; ta.select(); } if (er) er.textContent = 'Não consegui copiar sozinho: o texto foi colocado na caixa abaixo, copie de lá.'; }
};
JG.ACTS.iaLerTxt = () => {
  const v = (($('iaTxt') || {}).value || '').trim(), er = $('jgErro'); er.textContent = '';
  if (!v) { er.textContent = 'Cole a resposta do Claude na caixa.'; return; }
  try { abrirRevisao(extrairJson(v), []); } catch (e) { er.textContent = e.message; }
};
let ocupado = false;
JG.CHG.iaFoto = async (v, el) => {
  const arq = [...(el.files || [])]; el.value = ''; if (!arq.length || ocupado) return;
  const st = $('iaSt'), er = $('jgErro'); er.textContent = ''; ocupado = true;
  try {
    st.textContent = 'Preparando a foto…'; const imgs = []; for (const a of arq.slice(0, 4)) imgs.push(await reduzir(a));
    st.textContent = '🤖 Lendo a súmula… pode levar até um minuto.';
    const txt = await chamarIA(imgs); const out = extrairJson(txt);
    st.textContent = ''; abrirRevisao(out, imgs.map(i => i.dataUrl));
  } catch (e) { if ($('iaSt')) { $('iaSt').textContent = ''; $('jgErro').textContent = e.message || String(e); } }
  finally { ocupado = false; }
};
function abrirRevisao(bruto, fotos){
  const out = normalizar(bruto), roster = JG.roster(), nomes = {};
  if (!out.partidas.length && !LET.some(l => out.times[l].length)) throw new Error('A IA não encontrou times nem partidas na foto. Tente uma foto mais nítida e inteira.');
  todosBrutos(out).forEach(r => { const x = reconhecer(r, roster); if (x) nomes[r] = x; });
  JG.ia = {out, nomes, novos: {}, fotos: fotos || [], data: out.data || (JG.form && JG.form.data) || ''};
  ir('iaRev');
}
const OPC_ESP = [['__conv', 'Convidado (avulso do dia)'], ['__novo', 'Cadastrar como novo jogador'], ['__ign', 'Ignorar este nome']];
SC.iaRev = () => {
  const st = JG.ia, {f, avisos} = construir(), conf = Object.keys(st.nomes).filter(r => st.nomes[r].nivel === 'prov' || st.nomes[r].nivel === 'nao');
  const roster = JG.roster(), pend = pendentes();
  let h = cab('Conferir leitura') + '<div class="jg-sh-b">';
  if (st.fotos.length) h += '<div class="jg-thumbs">' + st.fotos.map(d => '<img src="' + d + '" alt="foto da súmula">').join('') + '</div>';
  h += '<label class="jg-lb">Data do dia</label><input type="date" class="jg-in" value="' + esc(st.data) + '" data-jgch="iaData">';
  if (!st.out.data) h += '<div class="jg-dica">A data não apareceu na foto: confira acima.</div>';
  if (st.out.duvidas.length) h += '<div class="jg-aviso warn"><span><b>A IA ficou em dúvida:</b><br>' + st.out.duvidas.map(esc).join('<br>') + '</span></div>';
  if (conf.length) {
    h += '<div class="jg-bl"><div class="jg-bl-h"><b>Confirme os nomes (' + conf.length + ')</b><span class="jg-dica">lido na foto → jogador</span></div>';
    conf.forEach(r => {
      const n = st.nomes[r], sug = n.sug.filter(x => roster.includes(x));
      const op = (n.sel ? '' : '<option value="">— escolher —</option>') + (sug.length ? '<optgroup label="Sugestões">' + sug.map(x => '<option value="' + esc(x) + '"' + (n.sel === x ? ' selected' : '') + '>' + esc(x) + '</option>').join('') + '</optgroup>' : '') +
        '<optgroup label="Outras opções">' + OPC_ESP.map(o => '<option value="' + o[0] + '"' + (n.sel === o[0] ? ' selected' : '') + '>' + o[1] + '</option>').join('') + '</optgroup>' +
        '<optgroup label="Todos os jogadores">' + roster.filter(x => !sug.includes(x)).map(x => '<option value="' + esc(x) + '"' + (n.sel === x ? ' selected' : '') + '>' + esc(x) + '</option>').join('') + '</optgroup>';
      h += '<div class="jg-ianm' + (n.sel ? '' : ' pend') + '"><span class="jg-ianm-r">“' + esc(r) + '”</span><select class="jg-in" data-jgch="iaNome" data-raw="' + esc(r) + '">' + op + '</select></div>';
    });
    h += '</div>';
  }
  const nv = Object.keys(st.nomes).filter(r => st.nomes[r].sel === '__novo');
  if (nv.length) {
    h += '<div class="jg-bl"><div class="jg-bl-h"><b>🆕 Novos jogadores a cadastrar (' + nv.length + ')</b></div><div class="jg-dica">Serão criados no cadastro ao aplicar. Confira o nome completo e a posição; telefone e apelido você completa depois.</div>';
    nv.forEach(r => { const x = st.novos[r] = st.novos[r] || {nome: capitaliza(r), pos: 'MEI'};
      h += '<div class="jg-ianm"><span class="jg-ianm-r">“' + esc(r) + '”</span><input class="jg-in" data-jgch="iaNovoNome" data-raw="' + esc(r) + '" value="' + esc(x.nome) + '" autocomplete="off"><select class="jg-in" data-jgch="iaNovoPos" data-raw="' + esc(r) + '">' + ['ATA', 'MEI', 'ALA', 'ZAG', 'GOL'].map(p => '<option' + (x.pos === p ? ' selected' : '') + '>' + p + '</option>').join('') + '</select></div>'; });
    h += '</div>';
  }
  h += '<div class="jg-bl"><div class="jg-bl-h"><b>Resumo do que será preenchido</b></div>';
  LET.slice(0, f.nt).forEach(l => { h += '<div class="jg-trow"><b>Time ' + l + '</b><span class="jg-dica">' + f.times[l].length + '</span></div><div class="jg-chs">' + (f.times[l].length ? f.times[l].map(n => '<span class="jg-ch">' + esc(n) + '</span>').join('') : '<span class="jg-dica">sem jogadores</span>') + '</div>'; });
  if (f.chegaram.length) h += '<div class="jg-lin"><b>⏰ Antes das 7h15:</b> ' + f.chegaram.map(esc).join(', ') + '</div>';
  if (f.men.length) h += '<div class="jg-lin"><b>🚫 MEN:</b> ' + f.men.map(esc).join(', ') + '</div>';
  const EV = [['g', '⚽'], ['as', '🅰'], ['gc', '🙃'], ['cam', '🟨'], ['caz', '🟦'], ['cav', '🟥']];
  f.partidas.forEach((p, i) => {
    const [ga, gb] = JG.placar(p), evs = Object.keys(p.ev).map(n => '<span class="jg-ch jg-chev"><b>' + esc(n) + '</b> ' + EV.filter(([k]) => p.ev[n][k]).map(([k, ic]) => ic + p.ev[n][k]).join(' ') + '</span>').join('');
    h += '<div class="jg-p"><div class="jg-p-h"><b>Jogo ' + (i + 1) + '</b><span class="jg-res jr-' + (p.res || 'N') + '">' + esc(JG.resTxt(p.res, p)) + (p.wo ? ' (WO)' : '') + '</span><span class="jg-dica">' + p.tA + ' × ' + p.tB + ' · gols ' + ga + ' × ' + gb + '</span></div>' +
      '<div class="jg-dica">' + p.A.length + ' × ' + p.B.length + ' jogadores' + (p.zmv.length ? ' · 🛡️ ' + p.zmv.map(esc).join(', ') : '') + '</div><div class="jg-chs">' + (evs || '<span class="jg-dica">sem eventos</span>') + '</div></div>';
  });
  if (!f.partidas.length) h += '<div class="jg-dica">Nenhuma partida lida: só os times serão preenchidos.</div>';
  h += '</div>';
  if (avisos.length) h += '<div class="jg-aviso warn"><span><b>Atenção:</b><br>' + uniq(avisos).map(esc).join('<br>') + '</span></div>';
  h += '<div class="jg-dica" id="iaPend">' + (pend ? '⚠️ Resolva ' + pend + ' nome(s) para continuar.' : '') + '</div><div class="jg-erro" id="jgErro"></div></div>';
  return h + rod('<button class="jg-btn" data-jg="voltar">Descartar</button><button class="jg-btn jg-pri" id="iaAplicar" data-jg="iaAplicar"' + (pend ? ' disabled' : '') + '>Aplicar no lançamento</button>');
};
JG.CHG.iaData = v => { JG.ia.data = v; };
function redesenha(){ const sc = document.querySelector('#jgSheet .jg-sh-b'), y = sc ? sc.scrollTop : 0; desenhar(); const sc2 = document.querySelector('#jgSheet .jg-sh-b'); if (sc2) sc2.scrollTop = y; }
JG.CHG.iaNovoNome = (v, el) => { const x = JG.ia.novos[el.dataset.raw]; if (x) { x.nome = (v.replace(/\s+/g, ' ').trim() && JG.nomeProprio(v)) || x.nome; redesenha(); } };
JG.CHG.iaNovoPos = (v, el) => { const x = JG.ia.novos[el.dataset.raw]; if (x) x.pos = v; };
JG.CHG.iaNome = (v, el) => {
  const n = JG.ia.nomes[el.dataset.raw]; if (!n) return; const antes = n.sel; n.sel = v; if (v === '__novo' || antes === '__novo') { redesenha(); return; }
  const row = el.closest('.jg-ianm'); if (row) row.classList.toggle('pend', !v);
  const p = pendentes(), b = $('iaAplicar'), t = $('iaPend'); if (b) b.disabled = p > 0; if (t) t.textContent = p ? '⚠️ Resolva ' + p + ' nome(s) para continuar.' : '';
};
JG.ACTS.iaAplicar = () => {
  const st = JG.ia, er = $('jgErro'); if (pendentes()) { er.textContent = 'Resolva os nomes marcados.'; return; }
  if (!/^\d{4}-\d{2}-\d{2}$/.test(st.data)) { er.textContent = 'Informe a data do dia.'; return; }
  const {f} = construir(), atual = JG.form, tem = atual.partidas.length || LET.some(l => (atual.times[l] || []).length) || atual.chegaram.length || atual.men.length || atual.chegada.length;
  if (tem && !confirm('Já há dados neste lançamento. Substituir times, lista de chegada, 7h15, MEN e partidas pelo que a IA leu?')) return;
  const criados = [];
  Object.keys(st.nomes).forEach(raw => { if (st.nomes[raw].sel !== '__novo') return; const x = st.novos[raw] || {nome: capitaliza(raw), pos: 'MEI'}, nome = JG.canon(x.nome);
    if (!nome || JG.dados.jogadores[nome]) return; const j = {pos: x.pos || 'MEI'}; if (norm(raw) !== norm(nome)) j.apelidos = [raw]; JG.dados.jogadores[nome] = j; criados.push(nome); });
  if (criados.length) { JG.iaNovos = uniq((JG.iaNovos || []).concat(criados)); JG.marcarMeta(); }
  let novosAp = 0;
  Object.keys(st.nomes).forEach(raw => { const n = st.nomes[raw]; if ((n.nivel === 'prov' || n.nivel === 'nao') && n.sel && !String(n.sel).startsWith('__') && norm(raw) !== norm(n.sel)) {
    const j = JG.dados.jogadores[n.sel] = JG.dados.jogadores[n.sel] || {pos: JG.posDe(n.sel)}; j.apelidos = j.apelidos || [];
    if (!j.apelidos.some(a => norm(a) === norm(raw))) { j.apelidos.push(raw); novosAp++; } } });
  if (novosAp) JG.marcarMeta();
  const semData = JG.vivoTrocarData ? JG.vivoTrocarData(atual, st.data) : ''; if (semData) { er.textContent = semData; return; }
  atual.data = st.data; atual.times = Object.assign({A: [], B: [], C: [], D: []}, f.times); atual.men = f.men; atual.nt = f.nt; if (atual.torneio) atual.chegaram = f.chegaram; else JG.chegada.daIA(atual, f.ordem, f.chegaram);
  atual.partidas = f.partidas.map(p => Object.assign(clone(p), {por: JG.autorEu()}));
  const i = JG.ui.pilha.map(x => x.tela).lastIndexOf('dia'); if (i >= 0) JG.ui.pilha.length = i;
  trocar('dia'); toast('✨ Dia preenchido pela IA. ' + (criados.length ? criados.length + ' jogador(es) novo(s) cadastrado(s): complete o cadastro. ' : '') + 'Revise e toque em Salvar dia.', '#1B4E8C');
};

JG.iaBanner = () => { const l = (JG.iaNovos || []).filter(n => JG.dados.jogadores[n]); if (!l.length) return ''; return '<div class="jg-aviso warn"><span>🆕 Jogadores novos criados pela IA: <b>' + l.map(esc).join(', ') + '</b>. Complete telefone, apelido e situação no cadastro.</span><button class="jg-mini" data-jg="jogNovosIA">Completar</button></div>'; };

/* ── chave da IA ── */
JG.ACTS.iaCfg = () => ir('iaCfg');
SC.iaCfg = () => {
  const tem = !!JG.iaChave();
  return cab('Chave da IA') + '<div class="jg-sh-b">' +
    '<div class="jg-aviso ' + (tem ? 'ok' : 'warn') + '"><span>' + (tem ? '✅ Chave guardada neste aparelho.' : 'Sem chave: a leitura direta da foto fica desligada.') + '</span></div>' +
    '<label class="jg-lb">Chave da API da Anthropic</label><input type="password" class="jg-in" id="iaKey" autocomplete="off" placeholder="' + (tem ? 'já salva (digite para trocar)' : 'sk-ant-…') + '">' +
    '<label class="jg-lb">Modelo (opcional)</label><input class="jg-in" id="iaMod" value="' + esc(ls.get(K.model)) + '" placeholder="' + MODELO_PADRAO + '">' +
    '<details class="jg-novo"><summary>Como obter a chave</summary><ol class="jg-ol"><li>Entre em console.anthropic.com com a conta da Lancer.</li><li>Em Billing, adicione crédito e defina um limite mensal baixo.</li><li>Em API keys, crie uma chave e copie o texto que começa com sk-ant.</li><li>Cole acima. A chave fica só neste aparelho, nunca vai para o código do site nem para o GitHub.</li></ol>' +
    '<p class="jg-dica">A chave é diferente da assinatura do Claude e a cobrança é por uso: cada foto lida custa uma pequena fração do crédito. A foto é enviada à Anthropic para ser lida.</p></details>' +
    '<div class="jg-erro" id="jgErro"></div></div>' +
    rod((tem ? '<button class="jg-btn jg-perigo" data-jg="iaDelKey">Remover chave</button>' : '<button class="jg-btn" data-jg="voltar">Voltar</button>') + '<button class="jg-btn jg-pri" data-jg="iaSalvarKey">Salvar</button>');
};
JG.ACTS.iaSalvarKey = () => {
  const k = ($('iaKey').value || '').trim(), m = ($('iaMod').value || '').trim(), er = $('jgErro');
  if (!k && !JG.iaChave()) { er.textContent = 'Cole a chave.'; return; }
  if (k && !/^sk-ant-/.test(k)) { er.textContent = 'A chave deve começar com sk-ant-. Confira se copiou inteira.'; return; }
  if (k) ls.set(K.key, k); if (m) ls.set(K.model, m); else ls.del(K.model);
  toast('✅ Chave da IA salva neste aparelho', '#1B4E8C'); voltar();
  if (JG.ui.tela === 'ia') desenhar();
};
JG.ACTS.iaDelKey = () => { if (!confirm('Remover a chave da IA deste aparelho?')) return; ls.del(K.key); toast('Chave removida', '#1B4E8C'); voltar(); if (JG.ui.tela === 'ia') desenhar(); };

/* teste/uso interno */
JG._ia = {normalizar, reconhecer, construir, extrairJson, reduzir};
})();

/* ══════════════════════════════════════════════════════════════
   BANCO DE DADOS NA NUVEM (Supabase): login, administradores, jogadores,
   leitura e gravação. Só entra em ação quando a URL e a chave pública do
   projeto foram embutidas na montagem; sem elas, tudo funciona como antes (GitHub).
   Segurança: a chave pública (anon ou publishable) é pública por desenho. Quem decide o que cada
   pessoa pode ler ou gravar são as funções do banco (supabase_schema.sql), não este arquivo.
   ══════════════════════════════════════════════════════════════ */
(function(){
'use strict';
const JG = window.JOGOS, I = JG._int;
if (!I) return;
const {SC, ir, trocar, desenhar, voltar, cab, rod, toast} = I;
const {$, esc, norm, fmtData} = JG;
const LS = {sess: 'parebas_sb_sess', est: 'parebas_sb_est'};
const lsGet = k => { try { return localStorage.getItem(k); } catch (e) { return null; } };
const lsSet = (k, v) => { try { if (v == null) localStorage.removeItem(k); else localStorage.setItem(k, v); } catch (e) {} };
const clone = o => JSON.parse(JSON.stringify(o));
const ANON = {logado: false, email: '', admin: false, master: false, jogador: null, status: null};
const pronto = s => typeof s === 'string' && s && !/^__/.test(s);

JG.SB = {
  cfg(){ const b = JG.SBCFG || {}; return {url: String(pronto(b.url) ? b.url : '').trim().replace(/\/+$/, ''), key: String(pronto(b.key) ? b.key : '').trim()}; },
  ativo(){ const c = this.cfg(); return /^https:\/\/[^\/\s]+$/i.test(c.url) && c.key.length > 20; }
};
JG.eu = Object.assign({}, ANON);
if (!JG.SB.ativo()) return;               // modo GitHub: nada abaixo roda

document.body.classList.add('jg-sb-on');
JG.TXT = {em: '', conecte: 'Entre como administrador para publicar.', alvo: 'banco', conecteCurto: 'entre como administrador'};

/* ══ sessão e chamadas HTTP ══ */
let S = null, renovando = null;
const lerSessao = () => { try { S = JSON.parse(lsGet(LS.sess) || 'null'); } catch (e) { S = null; } if (S && !S.access_token) S = null; };
const gravarSessao = s => { S = s || null; lsSet(LS.sess, s ? JSON.stringify(s) : null); };
const sessDe = j => ({access_token: j.access_token, refresh_token: j.refresh_token, expires_at: j.expires_at || Math.floor(Date.now() / 1000) + (j.expires_in || 3600), user: {id: (j.user || {}).id, email: (j.user || {}).email}, trocar: !!((j.user || {}).user_metadata || {}).trocar_senha});

const MSG = {
  invalid_credentials: 'E-mail ou senha incorretos.',
  user_already_exists: 'Este e-mail já tem cadastro. Use Entrar. Se esqueceu a senha, fale com o administrador master.',
  email_exists: 'Este e-mail já tem cadastro. Use Entrar. Se esqueceu a senha, fale com o administrador master.',
  weak_password: 'Senha fraca: use ao menos 6 caracteres.',
  email_address_invalid: 'E-mail inválido.',
  over_request_rate_limit: 'Muitas tentativas. Aguarde alguns minutos e tente de novo.',
  over_email_send_rate_limit: 'O limite de e-mails do Supabase foi atingido. Peça um novo código ao administrador.',
  signup_disabled: 'O Supabase está com o cadastro de novos acessos desativado (Authentication, Sign In / Providers).',
  email_not_confirmed: 'O Supabase está exigindo confirmação por e-mail. O administrador precisa desativar "Confirm email" (Authentication, Sign In / Providers, Email).'
};
function msgErro(st, j){
  j = j || {}; const ec = j.error_code || (typeof j.code === 'string' ? j.code : ''); if (MSG[ec]) return MSG[ec];
  const t = String(j.message || j.msg || j.error_description || '');
  if (st === 401) return /jwt|token/i.test(t) ? 'Sua sessão expirou. Entre de novo.' : (t || 'Acesso não autorizado.');
  if (st >= 500) return 'O banco de dados está indisponível no momento (erro ' + st + '). Tente de novo em instantes.';
  return t || ('Erro ' + st);
}
async function bruto(caminho, metodo, corpo, token){
  const c = JG.SB.cfg(), h = {apikey: c.key, 'Content-Type': 'application/json'};
  if (token) h.Authorization = 'Bearer ' + token;     // nunca a chave pública como Bearer: ela não é um JWT (chaves sb_publishable)
  let r, txt;
  try { r = await fetch(c.url + caminho, {method: metodo, headers: h, body: corpo === undefined ? undefined : JSON.stringify(corpo), cache: 'no-store'}); txt = await r.text(); }
  catch (e) { const er = new Error('Sem conexão com o banco de dados.'); er.rede = true; throw er; }
  let j = null; try { j = txt ? JSON.parse(txt) : null; } catch (e) { j = {message: txt}; }
  if (!r.ok) { const er = new Error(msgErro(r.status, j)); er.status = r.status; er.codigo = j && (j.error_code || j.code); throw er; }
  return j;
}
function renovar(){
  if (!S || !S.refresh_token) return Promise.resolve(false);
  if (renovando) return renovando;
  renovando = (async () => {
    try { const j = await bruto('/auth/v1/token?grant_type=refresh_token', 'POST', {refresh_token: S.refresh_token}); gravarSessao(sessDe(j)); return true; }
    catch (e) { if (e.rede) return false; gravarSessao(null); definirEu(ANON); try { JG.render(); } catch (x) {} return false; }
    finally { renovando = null; }
  })();
  return renovando;
}
async function http(caminho, metodo, corpo){
  if (!S) return bruto(caminho, metodo, corpo, null);
  if (S.expires_at - 30 < Date.now() / 1000) { await renovar(); if (!S) return bruto(caminho, metodo, corpo, null); }
  try { return await bruto(caminho, metodo, corpo, S && S.access_token); }
  catch (e) {
    if (e.status === 401 && S) { const ok = await renovar(); if (ok && S) return bruto(caminho, metodo, corpo, S.access_token); if (!S) return bruto(caminho, metodo, corpo, null); }
    throw e;
  }
}
JG.sbRpc = (fn, args) => http('/rest/v1/rpc/' + fn, 'POST', {args: args || {}});

/* ══ quem sou eu ══ */
const sigEu = e => [e.logado ? 1 : 0, e.admin ? 1 : 0, e.master ? 1 : 0, e.jogador || '', e.status || ''].join('|');
const rotulo = e => e.jogador ? e.jogador.split(' ')[0] : e.admin ? 'Admin' : (e.email || 'Conta').split('@')[0];
function definirEu(e){ JG.eu = Object.assign({}, ANON, e || {}); JG.admin = !!(JG.eu.logado && JG.eu.admin); JG.atualizarConta(); }
JG.atualizarConta = function(){
  document.body.classList.add('jg-sb-on'); document.body.classList.toggle('jg-admin-on', !!JG.admin);
  document.body.classList.toggle('jg-master-on', !!(JG.eu && JG.eu.master));
  const e = JG.eu, b = $('jgContaBtn');
  if (b) { b.textContent = e.logado ? '👤 ' + rotulo(e) : '👤 Entrar'; b.title = e.logado ? 'Minha conta' : 'Entrar no sistema'; }
  const l = document.querySelector('.jg-bar .jg-pub[data-jg="login"]'); if (l) l.textContent = e.logado ? '👤 Minha conta' : '🔒 Entrar';
};
JG.token = () => (S && JG.admin) ? S.access_token : '';
JG.restaurarSessao = function(){ lerSessao(); const st = lerEstado(); definirEu(S && st && st.eu ? st.eu : ANON); };
JG.semAdmin = () => { if (JG.eu.logado) toast('Seu acesso é de jogador: só administradores lançam jogos.', '#f59e0b'); else ir('login'); };

/* estado guardado junto do cache: revisão, versões dos dias e cópia do cadastro como está no banco */
JG.rev = null; JG.vers = {}; JG.remMeta = null; JG.sigEu = null;
const salvarEstado = () => lsSet(LS.est, JSON.stringify({eu: JG.eu, sig: JG.sigEu, rev: JG.rev, vers: JG.vers, rem: JG.remMeta}));
function lerEstado(){ try { return JSON.parse(lsGet(LS.est) || 'null'); } catch (e) { return null; } }
const metaDe = d => clone({jogadores: d.jogadores || {}, pagos: d.pagos || {}, aplicados: d.aplicados || []});

/* ══ leitura ══ */
const buscarGitHub = JG.buscarRemoto;     // plano B de leitura se o banco estiver fora do ar e não houver cópia no aparelho
JG.buscarRemoto = async function(){
  try {
    const r = await JG.sbRpc('carregar', {rev: JG.rev});
    const eu = r.eu || ANON;
    if (S && !eu.logado) { gravarSessao(null); lsSet(LS.est, null); }       // sessão que o servidor não reconhece mais
    definirEu(eu);
    if (r.igual) {
      if (JG.sigEu !== sigEu(JG.eu)) { JG.rev = null; return JG.buscarRemoto(); }   // mudou o papel: precisa dos dados completos
      JG._mudou = false; JG.fonte = 'nuvem'; salvarEstado(); return true;
    }
    const remoto = JG.normalizar(r);
    JG.vers = r.versoes || {}; JG.remMeta = metaDe(remoto); JG.rev = r.rev; JG.sigEu = sigEu(JG.eu);
    JG.dados = JG.temPend() ? JG.aplicarPend(remoto) : remoto;
    JG.fonte = 'nuvem'; JG._mudou = true; JG.salvarCache(); salvarEstado(); return true;
  } catch (e) {
    if (JG.fonte !== 'cache') { const ok = await buscarGitHub(); if (ok) { JG.setSync('erro', 'Banco indisponível: mostrando a última cópia publicada no GitHub (somente leitura).'); return true; } JG.fonte = 'nenhuma'; }
    return false;
  }
};

/* ══ gravação ══ */
const estavel = o => JSON.stringify(o, (k, v) => (v && typeof v === 'object' && !Array.isArray(v)) ? Object.keys(v).sort().reduce((r, x) => { r[x] = v[x]; return r; }, {}) : v);
function diffMeta(){
  const loc = JG.dados, rem = JG.remMeta || {jogadores: {}, pagos: {}, aplicados: []}, out = {jogadores: {}, pagos: {}};
  const pub = o => { const c = Object.assign({}, o); delete c.tel; return estavel(c); };
  Object.keys(loc.jogadores || {}).forEach(n => {
    const a = loc.jogadores[n] || {}, b = rem.jogadores[n];
    if (!b) { out.jogadores[n] = Object.assign({}, a); if (!a.tel) delete out.jogadores[n].tel; return; }
    const mudouTel = (a.tel || '') !== (b.tel || '');
    if (pub(a) !== pub(b) || mudouTel) { const o = Object.assign({}, a); if (!mudouTel) delete o.tel; else if (!o.tel) o.tel = ''; out.jogadores[n] = o; }
  });
  Object.keys(loc.pagos || {}).forEach(a => Object.keys(loc.pagos[a] || {}).forEach(n => {
    if (((rem.pagos[a] || {})[n]) !== loc.pagos[a][n]) (out.pagos[a] = out.pagos[a] || {})[n] = loc.pagos[a][n];
  }));
  if (estavel(loc.aplicados || []) !== estavel(rem.aplicados || [])) out.aplicados = (loc.aplicados || []).slice();
  return out;
}
JG.sincronizar = async function(msg){
  if (!JG.temPend()) { JG.setSync('ok', 'Tudo sincronizado.'); return {ok: true, nada: true}; }
  if (!S || !JG.admin) { JG.setSync('local', 'Salvo só neste aparelho. ' + JG.TXT.conecte); return {ok: false, motivo: 'sem-token'}; }
  JG.setSync('enviando', 'Enviando ao banco…');
  const conflitos = [];
  try {
    const itens = []; JG.pend.dias.slice().forEach(dt => { const d = JG.dados.dias.find(x => x.data === dt); if (d) itens.push({dt, dia: clone(d)}); else JG.pend.dias = JG.pend.dias.filter(x => x !== dt); });
    const LOTE = 15, lotes = Math.max(1, Math.ceil(itens.length / LOTE));
    for (let i = 0; i < lotes; i++) {
      const parte = itens.slice(i * LOTE, (i + 1) * LOTE), ultimo = i === lotes - 1;
      const args = {dias: parte.map(x => ({dia: x.dia, versao: JG.vers[x.dt] || null}))};
      const del = JG.pend.del.slice(), meta = JG.pend.meta && ultimo ? diffMeta() : null;
      if (ultimo) { args.apagar = del; if (meta) args.meta = meta; }
      const r = await JG.sbRpc('gravar', args);
      Object.assign(JG.vers, r.versoes || {}); (r.conflitos || []).forEach(c => conflitos.push(c));
      parte.forEach(x => { JG.pend.dias = JG.pend.dias.filter(d => d !== x.dt); });
      if (ultimo) { del.forEach(dt => { delete JG.vers[dt]; }); JG.pend.del = JG.pend.del.filter(x => !del.includes(x)); if (meta) { JG.pend.meta = false; JG.remMeta = metaDe(JG.dados); } }
      JG.rev = null; JG.salvarCache(); salvarEstado();
    }
    await JG.buscarRemoto();                                    // traz também o que outros administradores gravaram
    let m = 'Salvo no banco.';
    if (conflitos.length) m = 'Salvo. Atenção: ' + conflitos.map(fmtData).join(', ') + ' havia sido alterado por outro administrador; a versão anterior ficou guardada no histórico do banco.';
    JG.setSync(conflitos.length ? 'aviso' : 'ok', m);
    if (conflitos.length) setTimeout(() => toast('⚠️ ' + m, '#f59e0b'), 2200);
    return {ok: true, conflitos};
  } catch (e) {
    let m = e.message || String(e);
    if (e.rede) m = 'Sem conexão com o banco. O lançamento ficou salvo neste aparelho e será enviado quando houver internet (toque em "Enviar agora").';
    else if (e.status === 403 || e.status === 401) m = 'O banco recusou a gravação: ' + m;
    JG.setSync('erro', m); return {ok: false, motivo: 'erro', msg: m};
  }
};

/* ══ telefones: no banco ficam protegidos por regra de acesso, não por senha no navegador ══ */
JG.telDisponivel = () => true; JG.telSenhaPropria = () => true; JG.telDesbloqueado = () => true; JG.telTrancar = () => {};
JG.telDesbloquear = async () => true; JG._senhaSessao = 'sb';
JG.telDe = async nome => String(((JG.dados.jogadores || {})[nome] || {}).tel || '');

/* ══ telas: entrar, primeiro acesso, conta ══ */
const fechar = () => JG.fecharTela();
const EMAIL = /^[^@\s]+@[^@\s]+\.[^@\s]+$/;
const ST = {1: 'Adimplente', 0: 'Inadimplente', 2: 'Convidado'};
const campo = id => (($(id) || {}).value || '');
const trava = (sel, sim) => { document.querySelectorAll(sel).forEach(b => { b.disabled = sim; }); };

JG.ACTS.login = () => { if (JG.eu.logado) ir('conta'); else ir('login'); };
JG.ACTS.conta = () => { JG.ui = {pilha: [], tela: null, params: {}}; ir(JG.eu.logado ? 'conta' : 'login'); };
SC.login = () => cab('Entrar') + '<div class="jg-sh-b"><p class="jg-dica">Entre com o e-mail e a senha do seu acesso. Jogadores acompanham o próprio desempenho; administradores lançam os jogos.</p>' +
  '<label class="jg-lb">E-mail</label><input type="email" id="sbEmail" class="jg-in" autocomplete="username" inputmode="email" autocapitalize="off" data-jgfoco data-jgenter="sbEntrar">' +
  '<label class="jg-lb">Senha</label><input type="password" id="sbSenha" class="jg-in" autocomplete="current-password" data-jgenter="sbEntrar">' +
  '<div class="jg-erro" id="jgErro"></div>' +
  '<button class="jg-btn" data-jg="sbTelaCriar">Criar cadastro</button>' +
  '<p class="jg-dica" style="margin-top:.5rem">Esqueceu a senha? Peça uma senha temporária ao administrador master.</p></div>' +
  rod('<button class="jg-btn" data-jg="fechar">Cancelar</button><button class="jg-btn jg-pri" id="sbBtn" data-jg="sbEntrar">Entrar</button>');
JG.ACTS.sbTelaCriar = () => ir('criar');
async function depoisDeEntrar(){
  JG.rev = null; JG.sigEu = null; await JG.buscarRemoto(); JG.reaplicar(); JG.atualizarConta();
  if (JG.admin && JG.temPend()) JG.sincronizar('Jogos: envio das alterações pendentes').then(() => JG.render());
}
JG.ACTS.sbEntrar = async () => {
  const em = campo('sbEmail').trim().toLowerCase(), sn = campo('sbSenha'), er = $('jgErro'); er.textContent = '';
  if (!EMAIL.test(em)) { er.textContent = 'Informe o e-mail do seu acesso.'; return; }
  if (!sn) { er.textContent = 'Digite a senha.'; return; }
  trava('#jgSheet .jg-btn', true);
  try { const j = await bruto('/auth/v1/token?grant_type=password', 'POST', {email: em, password: sn}); gravarSessao(sessDe(j)); }
  catch (e) { er.textContent = e.message; trava('#jgSheet .jg-btn', false); return; }
  await depoisDeEntrar();
  if (S && S.trocar) { JG.ui = {pilha: [], tela: null, params: {}}; ir('senhaNova', {prim: true}); return; }
  if (JG.eu.logado && !JG.eu.admin && JG.eu.status !== 'aprovado') { JG.ui = {pilha: [], tela: null, params: {}}; trocar('conta', {}); return; }
  fechar(); toast('Bem-vindo, ' + rotulo(JG.eu));
  if (JG.eu.jogador && !JG.eu.admin) JG.verMeuDesempenho();
};

SC.criar = () => cab('Criar cadastro') + '<div class="jg-sh-b"><p class="jg-dica">Preencha os dados abaixo. O administrador master recebe o pedido e autoriza o seu acesso.</p>' +
  '<label class="jg-lb">Nome completo</label><input id="sbNome" class="jg-in" autocomplete="name" maxlength="80" data-jgfoco>' +
  '<label class="jg-lb">E-mail</label><input type="email" id="sbEmail" class="jg-in" autocomplete="username" inputmode="email" autocapitalize="off">' +
  '<label class="jg-lb">Crie uma senha (mínimo 6 caracteres)</label><input type="password" id="sbSenha" class="jg-in" autocomplete="new-password">' +
  '<input type="password" id="sbSenha2" class="jg-in" autocomplete="new-password" placeholder="Repita a senha" data-jgenter="sbCriar">' +
  '<div class="jg-erro" id="jgErro"></div></div>' +
  rod('<button class="jg-btn" data-jg="voltar">Voltar</button><button class="jg-btn jg-pri" data-jg="sbCriar">Enviar cadastro</button>');
JG.ACTS.sbCriar = async () => {
  const nome = campo('sbNome').trim().replace(/\s+/g, ' '), em = campo('sbEmail').trim().toLowerCase(), s1 = campo('sbSenha'), s2 = campo('sbSenha2'), er = $('jgErro'); er.textContent = '';
  if (nome.length < 3) { er.textContent = 'Informe o seu nome.'; return; }
  if (!EMAIL.test(em)) { er.textContent = 'Informe um e-mail válido.'; return; }
  if (s1.length < 6) { er.textContent = 'A senha precisa ter ao menos 6 caracteres.'; return; }
  if (s1 !== s2) { er.textContent = 'As senhas não conferem.'; return; }
  trava('#jgSheet .jg-btn', true);
  try {
    const j = await bruto('/auth/v1/signup', 'POST', {email: em, password: s1, data: {nome}});
    if (!j || !j.access_token) throw new Error(MSG.email_not_confirmed);
    gravarSessao(sessDe(j));
  } catch (e) { er.textContent = e.message; trava('#jgSheet .jg-btn', false); return; }
  await depoisDeEntrar();
  JG.ui = {pilha: [], tela: null, params: {}}; trocar('conta', {});
  toast('Cadastro enviado. Aguarde a autorização.');
};

SC.senhaNova = p => cab((p && p.prim) ? 'Crie a sua senha' : (p && p.rec) ? 'Defina a nova senha' : 'Trocar senha') + '<div class="jg-sh-b">' +
  ((p && p.prim) ? '<p class="jg-dica">Você entrou com uma senha temporária. Crie agora a sua senha pessoal.</p>' : '') +
  '<input type="password" id="sbSenha" class="jg-in" autocomplete="new-password" placeholder="Nova senha (mínimo 6 caracteres)" data-jgfoco>' +
  '<input type="password" id="sbSenha2" class="jg-in" autocomplete="new-password" placeholder="Repita a nova senha" data-jgenter="sbSalvarSenha">' +
  '<div class="jg-erro" id="jgErro"></div></div>' + rod(((p && p.prim) ? '<button class="jg-btn" data-jg="sbSair">Sair</button>' : '<button class="jg-btn" data-jg="voltar">Cancelar</button>') + '<button class="jg-btn jg-pri" data-jg="sbSalvarSenha">Salvar senha</button>');
JG.ACTS.sbTrocarSenha = () => ir('senhaNova', {});
JG.ACTS.sbSalvarSenha = async () => {
  const a = campo('sbSenha'), b = campo('sbSenha2'), er = $('jgErro'); er.textContent = '';
  if (a.length < 6) { er.textContent = 'A senha precisa ter ao menos 6 caracteres.'; return; }
  if (a !== b) { er.textContent = 'As senhas não conferem.'; return; }
  try { await http('/auth/v1/user', 'PUT', {password: a, data: {trocar_senha: false}}); } catch (e) { er.textContent = e.message; return; }
  if (S && S.trocar) gravarSessao(Object.assign({}, S, {trocar: false}));
  toast('Senha alterada'); if (JG.ui.params && (JG.ui.params.rec || JG.ui.params.prim)) { await depoisDeEntrar(); fechar(); } else voltar();
};

SC.conta = () => {
  const e = JG.eu, ano = JG.anoPadrao(), j = e.jogador ? (JG.dados.jogadores[e.jogador] || {}) : null;
  let h = cab('Minha conta') + '<div class="jg-sh-b">';
  h += '<div class="jg-aviso ok"><span><b>' + esc(e.email) + '</b><br>' + (e.master ? 'Administrador master' : e.admin ? 'Administrador' : 'Jogador') + (e.jogador ? ' · ' + esc(e.jogador) : '') + '</span></div>';
  if (!e.admin && e.status === 'pendente') {
    h += '<div class="jg-aviso warn"><span>Cadastro aguardando a autorização do administrador master.</span></div>';
  } else if (!e.admin && e.status === 'recusado') {
    h += '<div class="jg-aviso warn"><span>Cadastro não autorizado. Fale com o administrador master.</span></div>';
  } else if (e.jogador) {
    h += '<div class="jg-lj"><span class="jg-nm">Situação em ' + ano + '</span><b>' + esc(ST[JG.pagoDe(e.jogador, ano)] || '') + '</b></div>';
    if (j && j.tel) h += '<div class="jg-lj"><span class="jg-nm">Telefone cadastrado</span><b>' + esc(j.tel) + '</b></div>';
    if (JG.SB && JG.SB.ativo() && e.status !== 'recusado') h += '<label class="jg-lb">Minha foto</label><div class="jg-foto">' + JG.avatar(e.jogador, 'g') +
      '<div class="jg-foto-bt"><label class="jg-btn">📷 Tirar foto<input type="file" accept="image/*" capture="user" hidden data-jgch="minhaFoto"></label><label class="jg-btn">🖼️ Galeria<input type="file" accept="image/*" hidden data-jgch="minhaFoto"></label>' +
      (JG.fotoDe(e.jogador) ? '<button type="button" class="jg-btn" data-jg="minhaFotoDel">Remover</button>' : '') + '</div></div>' +
      '<div class="jg-dica">A foto aparece <b>publicamente</b> no site, ao lado do seu nome.</div><div class="jg-erro" id="jgErroFoto"></div>';
    if (JG.SB && JG.SB.ativo() && e.status !== 'recusado' && JG.blocoMinhaFaixa) h += JG.blocoMinhaFaixa();
    h += '<button class="jg-btn jg-pri jg-grande" data-jg="sbMeuDesempenho">📈 Ver meu desempenho</button>';
  } else {
    h += '<div class="jg-dica">Sua conta ainda não está ligada a um nome de jogador. O administrador master faz essa ligação em Acessos e dados.</div>';
  }
  if (e.admin) {
    const bt = (acao, rot, cls) => '<button class="jg-btn jg-grande' + (cls || '') + '" data-jg="' + acao + '" style="margin-top:.5rem">' + rot + '</button>';
    h += bt('novoDia', '＋ Lançar partidas do dia', ' jg-pri') + bt('importar', '📥 Importar Excel') + bt('jogadores', '👥 Cadastro de jogadores') + bt('acessos', '⚙️ Acessos e dados');
    if (JG.pend.dias.length + JG.pend.del.length + (JG.pend.meta ? 1 : 0)) h += bt('sync', '🔄 Enviar agora');
  }
  if (e.master) {
    const m = (fn, rot) => '<button class="jg-btn jg-grande" onclick="JOGOS.fecharTela();' + fn + '" style="margin-top:.5rem">' + rot + '</button>';
    h += m('downloadModelo()', '📄 Modelo CSV') + m('openPwd()', '📂 Importar Base') + m('saveToStorage()', '💾 Salvar');
  }
  /* manuais em PDF: jogador baixa o do usuário, administrador o dele, master os dois */
  const manual = (arq, rot) => '<a class="jg-btn jg-grande" href="' + arq + '" download target="_blank" rel="noopener" style="margin-top:.5rem;display:flex;align-items:center;justify-content:center;box-sizing:border-box;text-decoration:none">' + rot + '</a>';
  if (e.master) h += manual('manual_usuario_perebas.pdf', '📘 Baixar manual do usuário') + manual('manual_administrador_perebas.pdf', '📕 Baixar manual do administrador');
  else h += e.admin ? manual('manual_administrador_perebas.pdf', '📕 Baixar manual') : manual('manual_usuario_perebas.pdf', '📘 Baixar manual');
  h += '<button class="jg-btn" data-jg="sbTrocarSenha" style="margin-top:.5rem">🔑 Trocar senha</button></div>';
  return h + rod('<button class="jg-btn" data-jg="fechar">Fechar</button><button class="jg-btn jg-perigo" data-jg="sbSair">Sair</button>');
};
JG.ACTS.sbMeuDesempenho = () => JG.verMeuDesempenho();
JG.verMeuDesempenho = function(){
  const n = JG.eu && JG.eu.jogador; if (!n) return;
  fechar(); if (window.ANALISE) { window.ANALISE.pref = n; window.ANALISE.foco = 0; const m = $('anaModo'); if (m) m.value = 'ano'; }
  const b = document.querySelector('.tab-btn[onclick*="\'profile\'"]'); if (b && typeof switchTab === 'function') switchTab('profile', b);
  try { if (window.renderAnalise) window.renderAnalise(); } catch (e) { console.warn(e); }
};
JG.ACTS.sair = JG.ACTS.sbSair = async () => {
  const q = JG.pend.dias.length + JG.pend.del.length + (JG.pend.meta ? 1 : 0);
  if (q && !confirm(q + ' alteração(ões) ainda estão só neste aparelho. Se você sair agora, elas ficam guardadas aqui até um administrador entrar de novo. Sair mesmo assim?')) return;
  try { if (S) await bruto('/auth/v1/logout', 'POST', {}, S.access_token); } catch (e) {}
  gravarSessao(null); lsSet(LS.est, null); definirEu(ANON); JG.rev = null; JG.sigEu = null; fechar();
  await JG.buscarRemoto(); JG.reaplicar(); toast('Você saiu', '#1B4E8C');
};

/* ══ administração: convites, papéis, migração e backup ══ */
JG.sbAc = {dados: null, erro: '', ultimo: null, carregando: false};
const siteUrl = () => location.origin + location.pathname;
/* passo a passo do ícone na tela inicial, anexado às mensagens de acesso */
const passosIcone = () => '\n\n📲 Para criar o ícone do app na tela inicial do celular:' +
  '\n\niPhone (abra o link no Safari):\n1. Toque no botão Compartilhar.\n2. Escolha "Adicionar à Tela de Início".\n3. Toque em "Adicionar".' +
  '\n\nAndroid (abra o link no Chrome):\n1. Toque no menu de três pontos.\n2. Escolha "Adicionar à tela inicial" ou "Instalar app".\n3. Confirme.';
JG.ACTS.acessos = I.exigeAdmin(async () => { JG.ui = {pilha: [], tela: null, params: {}}; JG.sbAc.ultimo = null; ir('acessos'); await recarregarAcessos(); });
async function recarregarAcessos(){
  JG.sbAc.carregando = true; JG.sbAc.erro = ''; if (JG.ui.tela === 'acessos') desenhar();
  try { JG.sbAc.dados = await JG.sbRpc('acessos_listar'); } catch (e) { JG.sbAc.erro = e.message; }
  JG.sbAc.carregando = false; if (JG.ui.tela === 'acessos') desenhar();
}
const dtCurta = iso => { const d = new Date(iso); return isNaN(d) ? '' : d.toLocaleDateString('pt-BR'); };
SC.acessos = () => {
  const A = JG.sbAc, D = A.dados;
  let h = cab('Acessos e dados') + '<div class="jg-sh-b">';
  if (A.erro) h += '<div class="jg-erro" style="display:block">' + esc(A.erro) + '</div>';
  h += '<div class="jg-bl"><div class="jg-bl-h"><b>Jogadores</b></div><button class="jg-btn" data-jg="jogadores">👥 Cadastrar jogadores</button></div>';
  h += '<div class="jg-bl"><div class="jg-bl-h"><b>Criar usuário de jogador</b></div><div class="jg-dica">O acesso já nasce autorizado. O app gera uma senha provisória para você enviar ao jogador.</div>' +
    '<input id="sbNovoNome" class="jg-in" maxlength="80" autocomplete="off" placeholder="Nome completo">' +
    '<input type="email" id="sbNovoEmail" class="jg-in" autocomplete="off" inputmode="email" autocapitalize="off" placeholder="E-mail do jogador">' +
    '<select class="jg-in" id="sbNovoJog" aria-label="Nome de jogador"><option value="">Sem vínculo</option>' + JG.roster().map(n => '<option>' + esc(n) + '</option>').join('') + '</select>' +
    '<button class="jg-btn jg-pri" data-jg="sbCriarUsuario">Criar usuário</button><div class="jg-erro" id="jgErroNovo" style="display:block"></div></div>';
  if (A.ultimo) {
    const c = A.ultimo, txt = 'Seu acesso ao dashboard do Perebas: abra ' + siteUrl() + ', toque em "👤 Entrar" e use o e-mail ' + c.email + ' com a senha provisória ' + c.senha + '. Depois, troque a senha em "Trocar senha".' + passosIcone();
    h += '<div class="jg-bl"><div class="jg-bl-h"><b>Usuário criado: ' + esc(c.email) + '</b></div><div class="jg-codigo">' + esc(c.senha) + '</div><div class="jg-dica">Senha provisória, mostrada só agora. Envie apenas ao próprio jogador.</div>' +
      '<div class="jg-acoes"><button class="jg-btn" data-jg="sbCopiar" data-t="' + esc(txt) + '">📋 Copiar mensagem</button><a class="jg-btn" target="_blank" rel="noopener" href="https://wa.me/?text=' + encodeURIComponent(txt) + '">WhatsApp</a></div></div>';
  }
  if (A.carregando && !D) h += '<div class="jg-dica">Carregando…</div>';
  if (D) {
    const opcoes = atual => '<option value="">Sem vínculo</option>' + JG.roster().map(n => '<option' + (n === atual ? ' selected' : '') + '>' + esc(n) + '</option>').join('');
    const pend = D.perfis.filter(p => p.status === 'pendente'), demais = D.perfis.filter(p => p.status !== 'pendente');
    if (JG.eu.master) h += '<div class="jg-bl"><div class="jg-bl-h"><b>Cadastros aguardando autorização</b><span class="jg-dica">' + pend.length + '</span></div>' +
      (pend.length ? '<div class="jg-dica">Antes de liberar, confira se a pessoa já está cadastrada, mesmo com outro nome ou apelido.</div>' + pend.map(p => '<div class="jg-ac"><b>' + esc(p.nome || p.email) + '</b><span class="jg-dica">' + esc(p.email) + '</span>' +
        conferencia(p, D.perfis) +
        '<button class="jg-mini" data-jg="sbAprovar" data-u="' + esc(p.user_id) + '">✅ Vincular e liberar</button><button class="jg-mini jg-perigo" data-jg="sbRecusar" data-u="' + esc(p.user_id) + '">Recusar</button><div class="jg-erro" id="err_' + esc(p.user_id) + '" style="display:block"></div></div>').join('') : '<div class="jg-dica">Nenhum cadastro pendente.</div>') + '</div>';
    h += '<div class="jg-bl"><div class="jg-bl-h"><b>Contas</b><span class="jg-dica">' + demais.length + '</span></div>' + demais.map(p => { const rec = p.status === 'recusado'; return '<div class="jg-ac"><b>' + esc(p.email) + (p.user_id === D.eu_id ? ' (você)' : '') + '</b><span class="jg-dica">' + esc(rec ? 'Recusado' : (p.master ? 'Administrador master' : p.admin ? 'Administrador' : 'Jogador') + (p.jogador ? ' · ' + p.jogador : ' · sem vínculo')) + '</span>' +
      (JG.eu.master && !rec ? '<select class="jg-in" data-jgch="sbVinculo" data-u="' + esc(p.user_id) + '" aria-label="Nome de jogador">' + opcoes(p.jogador) + '</select>' : '') +
      (JG.eu.master && !p.master && !rec ? '<button class="jg-mini" data-jg="sbPapel" data-u="' + esc(p.user_id) + '" data-a="' + (p.admin ? 0 : 1) + '">' + (p.admin ? 'Remover admin' : 'Tornar admin') + '</button>' : '') +
      (JG.eu.master && !p.master ? (rec ? '<button class="jg-mini" data-jg="sbAprovar" data-u="' + esc(p.user_id) + '">Autorizar</button>' : '<button class="jg-mini jg-perigo" data-jg="sbRecusar" data-u="' + esc(p.user_id) + '">Bloquear</button>') : '') + '</div>'; }).join('') + '</div>';
  }
  if (JG.eu.master) h += '<div class="jg-bl"><div class="jg-bl-h"><b>Histórico de edições</b></div><div class="jg-dica">Tudo o que administradores e usuários alteraram.</div><button class="jg-btn" data-jg="sbHistorico">📜 Ver histórico</button></div>';
  h += '<div class="jg-bl"><div class="jg-bl-h"><b>Dados</b></div><div class="jg-dica">Cópia de segurança: o plano gratuito do Supabase não faz backup automático. Baixe o arquivo de vez em quando e guarde com cuidado: ele contém os telefones.</div>' +
    '<button class="jg-btn" data-jg="sbBackup">💾 Baixar backup (.json)</button>' +
    '<details class="jg-novo"><summary>Migrar do GitHub (uma vez)</summary><div class="jg-dica">Copia para o banco todos os dias, o cadastro e as situações do arquivo ' + esc(JG.cfg().path) + ' publicado neste site. Dias com a mesma data são substituídos pelos do arquivo.</div><button class="jg-btn jg-perigo" data-jg="sbMigrar">Migrar agora</button></details>' +
    '<div class="jg-erro" id="jgErro"></div><div class="jg-ok" id="jgOkMsg"></div></div></div>';
  return h + rod('<button class="jg-btn" data-jg="fechar">Fechar</button>');
};

/* ══ histórico de edições (só o administrador master) ══ */
JG.sbHist = {itens: [], mais: false, erro: '', carregando: false};
async function lerHistorico(antes){
  const H = JG.sbHist; H.carregando = true; H.erro = ''; if (JG.ui.tela === 'historico') desenhar();
  try { const x = await JG.sbRpc('historico_listar', antes ? {antes} : {}); H.itens = antes ? H.itens.concat(x.itens) : x.itens; H.mais = x.mais; }
  catch (e) { H.erro = e.message; }
  H.carregando = false; if (JG.ui.tela === 'historico') desenhar();
}
const dtHora = iso => { const d = new Date(iso); return isNaN(d) ? '' : d.toLocaleString('pt-BR', {dateStyle: 'short', timeStyle: 'short'}); };
SC.historico = () => {
  const H = JG.sbHist;
  let h = cab('Histórico de edições') + '<div class="jg-sh-b">';
  if (H.erro) h += '<div class="jg-erro" style="display:block">' + esc(H.erro) + '</div>';
  h += H.itens.map(x => '<div class="jg-ac"><b>' + esc(x.area + (x.item ? ': ' + x.item : '')) + '</b><span class="jg-dica">' + esc(x.acao + (x.detalhe ? ' · ' + x.detalhe : '')) + '<br>' + esc(dtHora(x.em) + ' · ' + x.autor + ' (' + x.papel + ')') + '</span></div>').join('');
  if (H.carregando) h += '<div class="jg-dica">Carregando…</div>';
  else if (!H.itens.length && !H.erro) h += '<div class="jg-dica">Nenhuma edição registrada ainda.</div>';
  else if (H.mais) h += '<button class="jg-btn" data-jg="sbHistMais">Ver mais antigas</button>';
  return h + '</div>' + rod('<button class="jg-btn" data-jg="voltar">Voltar</button><button class="jg-btn" data-jg="fechar">Fechar</button>');
};
JG.ACTS.sbHistorico = () => { if (!JG.eu.master) return; JG.sbHist = {itens: [], mais: false, erro: '', carregando: true}; ir('historico'); lerHistorico(); };
JG.ACTS.sbHistMais = () => { const u = JG.sbHist.itens[JG.sbHist.itens.length - 1]; if (u) lerHistorico(u.id); };

async function acaoAdm(fn, args, depois){
  try { const r = await JG.sbRpc(fn, args); if (depois) await depois(r); } catch (e) { JG.sbAc.erro = e.message; if (JG.ui.tela === 'acessos') desenhar(); return; }
  await recarregarAcessos();
}
const recarregarEu = async () => { JG.rev = null; await JG.buscarRemoto(); JG.reaplicar(); };
/* conferência antes de liberar: nomes parecidos já cadastrados (nome ou apelido) */
const palavras = t => JG.norm(String(t || '')).split(/[^a-z0-9]+/).filter(w => w.length > 2);
function parecidos(p){
  const alvo = palavras(p.nome).concat(palavras(String(p.email || '').split('@')[0]));
  return JG.roster().map(n => {
    const dele = [n].concat((JG.dados.jogadores[n] || {}).apelidos || []).flatMap(palavras);
    const pts = dele.reduce((t, w) => t + (alvo.includes(w) ? 3 : alvo.some(a => (a.length > 3 && w.length > 3 && a.slice(0, 4) === w.slice(0, 4)) || (w.length > 3 && a.includes(w))) ? 1 : 0), 0);
    return {n, pts};
  }).filter(x => x.pts > 0).sort((a, b) => b.pts - a.pts).slice(0, 8).map(x => x.n);
}
function conferencia(p, perfis){
  const dono = n => perfis.find(x => x.jogador === n && x.user_id !== p.user_id);
  const op = n => { const d = dono(n), ap = ((JG.dados.jogadores[n] || {}).apelidos || []); return '<option value="' + esc(n) + '"' + (d ? ' disabled' : '') + '>' + esc(n) + (ap.length ? ' (' + ap.map(esc).join(', ') + ')' : '') + (d ? ' - já tem acesso' : '') + '</option>'; };
  const sim = parecidos(p), resto = JG.roster().filter(n => !sim.includes(n)).sort((a, b) => a.localeCompare(b, 'pt-BR'));
  return '<span class="jg-dica">' + (sim.length ? '⚠️ Nomes parecidos no cadastro: ' + sim.map(esc).join(', ') : 'Nenhum nome parecido encontrado. Confira a lista completa.') + '</span>' +
    '<select class="jg-in" id="jog_' + esc(p.user_id) + '" data-nome="' + esc(p.nome || '') + '" aria-label="Jogador correspondente"><option value="">Escolha o jogador correspondente</option>' +
    (sim.length ? '<optgroup label="Nomes parecidos">' + sim.map(op).join('') + '</optgroup>' : '') + '<optgroup label="Todos os cadastrados">' + resto.map(op).join('') + '</optgroup>' +
    '<optgroup label="Não está na lista"><option value="__novo__">Jogador novo: criar cadastro</option></optgroup></select>';
}
JG.ACTS.sbAprovar = async d => {
  const sel = $('jog_' + d.u), er = $('err_' + d.u);
  if (!sel) return acaoAdm('cadastro_decidir', {user_id: d.u, decisao: 'aprovar'}, recarregarEu);   // reativar conta bloqueada
  er.textContent = ''; let jogador = sel.value;
  if (!jogador) { er.textContent = 'Escolha o jogador correspondente ou "Jogador novo".'; return; }
  if (jogador === '__novo__') {
    jogador = JG.canon(JG.nomeProprio(sel.dataset.nome || ''));
    if (jogador.length < 2) { er.textContent = 'A conta não informou um nome. Cadastre o jogador primeiro.'; return; }
    if (JG.roster().some(x => JG.norm(x) === JG.norm(jogador))) { er.textContent = 'Já existe o cadastro "' + jogador + '". Escolha-o na lista.'; return; }
    if (!confirm('Criar o cadastro de ' + jogador + ' e liberar o acesso?')) return;
    JG.dados.jogadores[jogador] = {pos: 'MEI'}; JG.marcarMeta();
    const r = await JG.persistir('Cadastro de jogador: ' + jogador);
    if (!r.ok) { er.textContent = 'Não consegui salvar o cadastro: ' + (r.msg || 'sem conexão'); return; }
  } else if (!confirm('Vincular esta conta a ' + jogador + ' e liberar o acesso?')) return;
  await acaoAdm('cadastro_decidir', {user_id: d.u, decisao: 'aprovar', jogador}, recarregarEu);
};
JG.ACTS.sbRecusar = d => { if (!confirm('Negar o acesso desta conta?')) return; acaoAdm('cadastro_decidir', {user_id: d.u, decisao: 'recusar'}, recarregarEu); };
JG.CHG.sbVinculo = (v, el) => acaoAdm('acesso_alterar', {user_id: el.dataset.u, jogador: v}, recarregarEu);
const senhaProvisoria = () => { const c = 'abcdefghjkmnpqrstuvwxyz23456789', a = new Uint32Array(10); crypto.getRandomValues(a); return Array.from(a, x => c[x % c.length]).join(''); };
JG.senhaProvisoria = senhaProvisoria;
JG.ACTS.sbCriarUsuario = async () => {
  const nome = campo('sbNovoNome').trim().replace(/\s+/g, ' '), email = campo('sbNovoEmail').trim().toLowerCase(), jogador = campo('sbNovoJog'), er = $('jgErroNovo'); er.textContent = '';
  if (nome.length < 3) { er.textContent = 'Informe o nome do jogador.'; return; }
  if (!EMAIL.test(email)) { er.textContent = 'Informe um e-mail válido.'; return; }
  const senha = senhaProvisoria();
  trava('#jgSheet .jg-btn', true);
  try {
    await JG.sbRpc('usuario_preautorizar', {email, jogador});
    await bruto('/auth/v1/signup', 'POST', {email, password: senha, data: {nome, trocar_senha: true}});   // a sessão do administrador continua a mesma
  } catch (e) { er.textContent = e.message; trava('#jgSheet .jg-btn', false); return; }
  JG.sbAc.ultimo = {email, senha};
  await recarregarAcessos();
  toast('Usuário criado');
};
/* cria o acesso do jogador com senha temporária, trocada no primeiro acesso */
JG.ACTS.sbAcessoTemp = async () => {
  const jogador = JG.cad.nome, email = campo('cadEmail').trim().toLowerCase(), senha = campo('cadSenhaTemp').trim(), er = $('jgErroEmail'), ok = $('jgOkEmail'), msg = $('cadMsgAcesso');
  er.textContent = ''; ok.textContent = ''; msg.innerHTML = '';
  if (!EMAIL.test(email)) { er.textContent = 'Informe um e-mail válido.'; return; }
  if (senha.length < 6) { er.textContent = 'A senha temporária precisa ter ao menos 6 caracteres.'; return; }
  trava('#jgSheet .jg-btn', true);
  try {
    const perfis = (await JG.sbRpc('acessos_listar', {})).perfis;
    const doJogador = perfis.find(p => p.jogador === jogador), doEmail = perfis.find(p => (p.email || '').toLowerCase() === email);
    const existente = doJogador || doEmail;
    if (existente) {   // conta já criada: só o master redefine a senha
      if ((existente.email || '').toLowerCase() !== email || existente.jogador !== jogador) throw new Error(doJogador ? jogador + ' já tem acesso com o e-mail ' + doJogador.email + '.' : 'Este e-mail já tem conta. O vínculo é feito em "Acessos e dados".');
      if (!JG.eu.master) throw new Error('Este jogador já tem acesso. Só o administrador master redefine a senha.');
      if (!confirm('Definir nova senha temporária para ' + jogador + '? A senha atual deixa de valer.')) { trava('#jgSheet .jg-btn', false); return; }
      await JG.sbRpc('senha_temporaria_definir', {user_id: existente.user_id, senha});
    } else {
      await JG.sbRpc('usuario_preautorizar', {email, jogador});
      await bruto('/auth/v1/signup', 'POST', {email, password: senha, data: {nome: jogador, trocar_senha: true}});
    }
    JG.cad.email = email; JG.cad.situacao = 'aguardando'; if (JG.sits) JG.sits[jogador] = 'aguardando'; const sn = $('cadSinal'); if (sn) sn.outerHTML = JG.sinalAcesso('aguardando');
    try { JG.cad.conta = (await JG.sbRpc('acessos_listar', {})).perfis.find(x => x.jogador === jogador) || null; const pp = $('cadPapel'); if (pp) pp.innerHTML = JG.papelHtml(); } catch (e) {}
    const txt = 'Seu acesso ao dashboard do Perebas: abra ' + siteUrl() + ', toque em "Entrar" e use o e-mail ' + email + ' com a senha temporária ' + senha + '. Em seguida o app pedirá a sua senha pessoal.' + passosIcone();
    ok.textContent = 'Senha temporária definida. Envie os dados somente ao próprio jogador.';
    msg.innerHTML = '<div class="jg-acoes"><button type="button" class="jg-btn" data-jg="sbCopiar" data-t="' + esc(txt) + '">📋 Copiar mensagem</button><a class="jg-btn" target="_blank" rel="noopener" href="https://wa.me/?text=' + encodeURIComponent(txt) + '">WhatsApp</a></div>';
  } catch (e) { er.textContent = e.message; }
  trava('#jgSheet .jg-btn', false);
};

JG.ACTS.sbPapel = d => { if (+d.a === 0 && !confirm('Remover o acesso de administrador desta conta?')) return; acaoAdm('acesso_alterar', {user_id: d.u, admin: +d.a === 1}, async () => { JG.rev = null; await JG.buscarRemoto(); JG.reaplicar(); }); };
JG.ACTS.sbDesvincular = d => { if (!confirm('Desligar esta conta do nome de jogador?')) return; acaoAdm('acesso_alterar', {user_id: d.u, desvincular: true}, async () => { JG.rev = null; await JG.buscarRemoto(); }); };
JG.ACTS.sbCopiar = async d => { try { await navigator.clipboard.writeText(d.t); toast('Mensagem copiada'); } catch (e) { toast('Não consegui copiar. Selecione o código e copie.', '#f59e0b'); } };

JG.ACTS.sbBackup = () => {
  const blob = new Blob([JG.serializar(JG.dados)], {type: 'application/json'}), a = document.createElement('a');
  a.href = URL.createObjectURL(blob); a.download = 'perebas_backup_' + JG.hoje() + '.json'; document.body.appendChild(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(a.href), 4000);
  toast('Backup baixado. Guarde com cuidado: tem telefones.', '#1B4E8C');
};
JG.ACTS.sbMigrar = async () => {
  const er = $('jgErro'), ok = $('jgOkMsg'); er.textContent = ''; ok.textContent = '';
  if (!confirm('Copiar para o banco os dados do arquivo publicado no GitHub? Dias com a mesma data serão substituídos pelos do arquivo.')) return;
  let src;
  try { const r = await fetch(JG.cfg().path + (JG.cfg().path.includes('?') ? '&' : '?') + 'v=' + Date.now(), {cache: 'no-store'}); if (!r.ok) throw new Error('HTTP ' + r.status); src = JG.normalizar(await r.json()); }
  catch (e) { er.textContent = 'Não consegui ler o arquivo jogos.json deste site (' + (e.message || e) + '). Abra o site publicado (não o arquivo baixado) e tente de novo.'; return; }
  let tels = 0; Object.keys(src.jogadores).forEach(n => { const t = src.jogadores[n] && src.jogadores[n].tel; if (typeof t === 'string' && /^v\d+\./.test(t)) { tels++; delete src.jogadores[n].tel; } });
  src.dias.forEach(d => { const i = JG.dados.dias.findIndex(x => x.data === d.data); if (i >= 0) JG.dados.dias[i] = d; else JG.dados.dias.push(d); JG.marcarDia(d.data); });
  JG.dados.dias.sort((a, b) => a.data < b.data ? -1 : 1);
  Object.keys(src.jogadores).forEach(n => { JG.dados.jogadores[n] = Object.assign({}, JG.dados.jogadores[n] || {}, src.jogadores[n]); });
  Object.keys(src.pagos).forEach(a => { JG.dados.pagos[a] = Object.assign({}, JG.dados.pagos[a] || {}, src.pagos[a]); });
  JG.dados.aplicados = [...new Set((JG.dados.aplicados || []).concat(src.aplicados || []))].sort((a, b) => a - b);
  JG.marcarMeta(); ok.textContent = 'Enviando ' + src.dias.length + ' dia(s) e o cadastro…';
  const r = await JG.persistir('Migração do GitHub para o banco');
  if (r.ok) { ok.textContent = '✅ Migração concluída: ' + src.dias.length + ' dia(s), ' + Object.keys(src.jogadores).length + ' jogador(es).' + (tels ? ' ' + tels + ' telefone(s) criptografado(s) do modelo antigo não foram copiados: cadastre-os de novo.' : ''); er.textContent = ''; }
  else { ok.textContent = ''; er.textContent = r.msg || 'Não consegui enviar.'; }
};

/* ══ link de recuperação de senha e chegada ══ */
function lerLinkRecuperacao(){
  const h = location.hash.replace(/^#/, ''); if (!h) return false;
  const q = new URLSearchParams(h);
  if (q.get('error_description')) { history.replaceState(null, '', location.pathname + location.search); setTimeout(() => toast('Link inválido ou vencido: peça outro.', '#f59e0b'), 600); return false; }
  const tok = q.get('access_token'); if (!tok || q.get('type') !== 'recovery') return false;
  let c = {}; try { c = JSON.parse(atob(tok.split('.')[1].replace(/-/g, '+').replace(/_/g, '/'))); } catch (e) {}
  gravarSessao({access_token: tok, refresh_token: q.get('refresh_token') || '', expires_at: +q.get('expires_at') || c.exp || 0, user: {id: c.sub, email: c.email}});
  history.replaceState(null, '', location.pathname + location.search); return true;
}
let consultando = false;
JG.tick = async function(){
  if (consultando) return; consultando = true;
  try { await passo(); } finally { consultando = false; }
};
async function passo(){
  if (document.hidden || (JG.sync && JG.sync.estado === 'enviando')) return;
  if (JG.temPend() && JG.admin) { await JG.sincronizar('Jogos: envio automático'); JG.render(); return; }
  const ok = await JG.buscarRemoto(); if (ok && JG._mudou) JG.reaplicar();
}
JG.boot = async function(){
  JG.carregarCache(); JG.restaurarSessao();
  const rec = lerLinkRecuperacao(); if (rec) { lerSessao(); }
  const st = lerEstado(); if (st && JG.fonte === 'cache' && S) { JG.rev = st.rev; JG.vers = st.vers || {}; JG.remMeta = st.rem || null; JG.sigEu = st.sig || null; }
  JG.reaplicar(); JG.atualizarConta();
  if (rec) { JG.ui = {pilha: [], tela: null, params: {}}; ir('senhaNova', {rec: true}); }
  else if (S && S.trocar) { JG.ui = {pilha: [], tela: null, params: {}}; ir('senhaNova', {prim: true}); }
  const ok = await JG.buscarRemoto(); JG.reaplicar(); JG.atualizarConta();
  if (JG.temPend() && JG.admin && ok) JG.sincronizar('Jogos: envio das alterações pendentes').then(() => JG.render());
  let ciclo = 0;                              // consulta a cada 5 s; com envio pendente, nova tentativa só a cada 60 s
  setInterval(() => { ciclo++; if (!(JG.temPend() && JG.admin) || ciclo % 12 === 0) JG.tick(); }, 5000);
  document.addEventListener('visibilitychange', () => { if (!document.hidden) JG.tick(); });
  window.addEventListener('online', () => JG.tick());
};
JG.atualizarConta();
})();

/* ══════════════════════════════════════════════════════════════
   ANÁLISE INDIVIDUAL DE DESEMPENHO (aba "Análise de Desempenho")
   Por ano (base do dashboard) ou por mês de um ano (aba Jogos do ano).
   ══════════════════════════════════════════════════════════════ */
(function(){
'use strict';
const A = window.ANALISE = {};
const nf = (v, d) => Number(v).toLocaleString('pt-BR', {minimumFractionDigits: d, maximumFractionDigits: d});
const esc = s => String(s).replace(/[&<>"]/g, c => ({'&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;'}[c]));
const ord = n => n + 'º';
const sgn = (v, d) => (v > 0 ? '+' : v < 0 ? '−' : '') + nf(Math.abs(v), d);
const MIN = () => (window.JOGOS && JOGOS.MIN_JOGOS) || 5;
const anosTxt = () => { const s = [...new Set((typeof rawData !== 'undefined' ? rawData : []).map(r => +r.ano).filter(Boolean))].sort(); return s.length > 1 ? s[0] + ' a ' + s[s.length - 1] : String(s[0] || ''); };

const MET = {
  aprov: {nome: 'Aproveitamento (%)', get: p => p.pj ? p.aprov : null, fmt: v => nf(v, 1) + '%', dif: v => sgn(v, 1) + ' p.p.', dir: 1},
  pts:   {nome: 'Pontos', get: p => p.pj ? p.pts : null, fmt: v => nf(v, 0), dif: v => sgn(v, 0) + ' pts', dir: 1},
  ptj:   {nome: 'Pontos por jogo', get: p => p.pj ? p.pts / p.pj : null, fmt: v => nf(v, 2), dif: v => sgn(v, 2), dir: 1},
  gaspj: {nome: 'Gols + assistências por jogo', get: p => p.pj ? (p.g + p.as) / p.pj : null, fmt: v => nf(v, 2), dif: v => sgn(v, 2), dir: 1},
  cart:  {nome: 'Cartões por jogo (menor é melhor)', get: p => p.pj ? (p.cam + p.caz + p.cav) / p.pj : null, fmt: v => nf(v, 2), dif: v => sgn(v, 2), dir: -1}
};
A.MET = MET;

const okPago = (nome, ano) => {
  const sp = (typeof _filtroPago === 'function') ? _filtroPago() : '';
  if (!sp) return true;
  const p = JOGOS.pagoDe(nome, ano);
  return sp === 'ad' ? p === 1 : sp === 'in' ? p === 0 : p === 2;
};
const okRow = r => (typeof _okPago === 'function') ? _okPago(r) : true;
const rankPts = (lista, me) => 1 + lista.filter(x => x.pts > me.pts).length;
const media = (lista, get) => { const v = lista.map(get).filter(x => x != null && isFinite(x)); return v.length ? v.reduce((a, b) => a + b, 0) / v.length : null; };
const dp = v => { if (v.length < 2) return 0; const m = v.reduce((a, b) => a + b, 0) / v.length; return Math.sqrt(v.reduce((s, x) => s + (x - m) * (x - m), 0) / v.length); };

/* nomes disponíveis no seletor */
/* linhas de todos os anos: base do dashboard + anos que só existem em Jogos do ano (ainda não aplicados) */
A.linhas = () => {
  const anos = new Set(rawData.map(r => +r.ano)); let L = rawData.slice();
  if (window.JOGOS) JOGOS.anos().forEach(a => { if (!anos.has(a)) L = L.concat(JOGOS.linhasDash(a)); });
  return L;
};
A.jogadores = () => [...new Set(A.linhas().filter(r => +r.pj > 0).map(r => r.nome).filter(Boolean))].sort((a, b) => a.localeCompare(b, 'pt-BR'));
A.anosMes = () => (window.JOGOS ? JOGOS.anos() : []);
/* botões dos anos em que o jogador jogou */
A.foco = 0;
A.anosDe = nome => [...new Set(A.linhas().filter(r => r.nome === nome && +r.pj > 0).map(r => +r.ano))].sort();
A.botoesAnos = jog => {
  const el = $('anaAnos'); if (!el) return;
  const anos = A.anosDe(jog), modo = $('anaModo').value || 'ano', sel = modo === 'mes' ? +$('anaAno').value : modo === 'ano' ? A.foco : -1;
  const visivel = a => A.linhas().some(r => r.nome === jog && +r.ano === a && +r.pj > 0 && okRow(r));
  const bt = (a, t, ok) => '<button type="button" class="jg-fl' + (sel === a ? ' on' : '') + '"' + (ok ? ' onclick="ANALISE.verAno(' + a + ')"' : ' disabled style="opacity:.4" title="Fora do filtro $ neste ano"') + '>' + t + '</button>';
  el.innerHTML = anos.length ? bt(0, 'Todos os anos', true) + anos.map(a => bt(a, a, visivel(a))).join('') : '';
};
A.verAno = a => {
  const porMes = a && A.anosMes().includes(a);
  A.foco = porMes ? 0 : a; $('anaModo').value = porMes ? 'mes' : 'ano';
  if (porMes) { if (![...$('anaAno').options].some(o => +o.value === a)) $('anaAno').add(new Option(a, a)); $('anaAno').value = a; }
  A.render();
};

/* ── cálculo dos períodos ── */
function periodosAno(nome){
  const L = A.linhas(), anos = [...new Set(L.map(r => +r.ano))].sort();
  const out = [];
  anos.forEach(ano => {
    const pool = aggData(L.filter(r => +r.ano === ano && okRow(r))).filter(p => p.pj > 0);
    const me = pool.find(p => p.nome === nome);
    if (!me) return;
    out.push({id: ano, label: String(ano), me, pool});
  });
  return out;
}
function periodosMes(nome, ano){
  const R = JOGOS.porPeriodo(ano, 'mes'), out = [];
  R.ids.forEach((i, k) => {
    const mk = n => { const x = (R.jog[n] || {})[i]; if (!x || !x.pj) return null;
      return {nome: n, pos: JOGOS.posDe(n), pj: x.pj, pts: JOGOS.pontos(x), aprov: JOGOS.aprov(x), g: x.g, as: x.as, zmv: x.zmv, cam: x.cam, caz: x.caz, cav: x.cav, men: x.men, h715: x.h715}; };
    const pool = Object.keys(R.jog).filter(n => okPago(n, ano)).map(mk).filter(Boolean);
    const me = mk(nome);
    out.push({id: i, label: R.labels[k], me, pool});
  });
  return out;
}

function resumoMes(nome, ano){
  const todos = JOGOS.agregar(JOGOS.diasDoAno(ano));
  const poolA = Object.values(todos).filter(x => x.pj > 0 && okPago(x.nome, ano)).map(x => ({nome: x.nome, pos: JOGOS.posDe(x.nome), pts: JOGOS.pontos(x), pj: x.pj, aprov: JOGOS.aprov(x), g: x.g, as: x.as, zmv: x.zmv, cam: x.cam, caz: x.caz, cav: x.cav, men: x.men, h715: x.h715}));
  const me = poolA.find(x => x.nome === nome);
  return me ? {label: String(ano), me, pool: poolA, rank: rankPts(poolA, me), total: poolA.length} : null;
}

A.calc = function(nome, modo, ano, met){
  const M = MET[met] || MET.aprov;
  let per = modo === 'mes' ? periodosMes(nome, ano) : periodosAno(nome);
  if (modo === 'ano' && A.foco) per = per.filter(p => p.id === A.foco);
  per.forEach(p => {
    p.v = p.me ? M.get(p.me) : null;
    p.grupo = media(p.pool, M.get);
    p.dif = (p.v != null && p.grupo != null) ? p.v - p.grupo : null;
    p.rank = p.me ? rankPts(p.pool, p.me) : null; p.total = p.pool.length;
  });
  const com = per.filter(p => p.v != null);
  const ok = com.filter(p => p.me.pj >= MIN()), base = ok.length >= 2 ? ok : com;
  let best = null, worst = null;
  if (base.length >= 2) {
    const mel = (a, b) => M.dir > 0 ? a.v > b.v : a.v < b.v;
    best = base[0]; worst = base[0];
    base.forEach(p => { if (mel(p, best)) best = p; if (mel(worst, p)) worst = p; });
    if (best === worst) { best = null; worst = null; }
  }
  const res = {modo, ano, met, M, per, com, best, worst, usouAmostraMinima: ok.length >= 2, nome};
  if (com.length) {
    if (modo === 'mes') {
      const rm = resumoMes(nome, ano); if (rm) res.resumo = rm;
    } else {
      const u = com[com.length - 1];
      res.resumo = {label: u.label, me: u.me, pool: u.pool, rank: u.rank, total: u.total};
    }
  }
  res.comentarios = comentarios(res);
  return res;
};

function comentarios(R){
  const {per, com, best, worst, M, nome, modo, ano} = R, c = [];
  if (!com.length) return c;
  const ult = com[com.length - 1], pos = (R.resumo && R.resumo.me.pos) || ult.me.pos || '';
  const unid = modo === 'mes' ? 'mês' : 'ano';
  // 1) ranking
  const rs = R.resumo;
  if (rs) {
    c.push((modo === 'mes' ? 'Em ' + ano : 'Em ' + rs.label) + ', ' + nome + ' ' + (modo === 'mes' ? 'ocupa o ' : 'ficou em ') + ord(rs.rank) + ' lugar entre ' + rs.total + ' jogadores no ranking de pontos, com ' + nf(rs.me.pts, 0) + ' pontos em ' + rs.me.pj + ' jogos' + (modo === 'mes' ? ' e aproveitamento de ' + nf(rs.me.aprov, 1) + '%.' : '.'));
    const ps = rs.me.pos || '', pares = rs.pool.filter(x => x.pos === ps);
    if (ps && pares.length >= 3) c.push('Entre os ' + pares.length + ' jogadores da posição ' + ps + (modo === 'mes' ? ' em ' + ano : ' em ' + rs.label) + ', ocupa o ' + ord(rankPts(pares, rs.me)) + ' lugar em pontos.');
  }
  if (modo !== 'mes' && com.length > 1) {
    const tot = aggData(A.linhas().filter(okRow)).filter(p => p.pj > 0), me = tot.find(p => p.nome === nome);
    if (me) c.push('No acumulado de ' + com[0].label + ' a ' + ult.label + ', soma ' + nf(me.pts, 0) + ' pontos em ' + me.pj + ' jogos, com aproveitamento de ' + nf(me.aprov, 1) + '%, e ocupa o ' + ord(rankPts(tot, me)) + ' lugar entre ' + tot.length + ' jogadores.');
  }
  // 2) melhor e pior
  if (best && worst) {
    const det = p => p.label + ' (' + M.fmt(p.v) + ' em ' + p.me.pj + ' jogo' + (p.me.pj === 1 ? '' : 's') + ', ' + ord(p.rank) + ' lugar de ' + p.total + ' no ranking de pontos do ' + unid + ')';
    c.push('Melhor ' + unid + ': ' + det(best) + '. Pior ' + unid + ': ' + det(worst) + '. A distância entre os dois é de ' + M.dif(Math.abs(best.v - worst.v)).replace(/^\+/, '') + '.');
    if (!R.usouAmostraMinima) c.push('Há poucos períodos com ' + MIN() + ' jogos ou mais, então a escolha do melhor e do pior considera todos os períodos em que ele jogou.');
    else if (com.length > R.com.filter(p => p.me.pj >= MIN()).length) c.push('Períodos com menos de ' + MIN() + ' jogos ficaram fora da escolha do melhor e do pior.');
  } else if (com.length === 1) c.push('Só há um ' + unid + ' com jogos registrados, então ainda não dá para apontar melhor e pior.');
  // 3) comparação com o grupo
  const cg = com.filter(p => p.dif != null);
  if (cg.length) {
    const acima = cg.filter(p => M.dir > 0 ? p.dif > 0 : p.dif < 0).length, mdif = media(cg, p => p.dif);
    const melhor = M.dir > 0 ? mdif > 0 : mdif < 0;
    c.push('Em ' + M.nome.replace(/ \((menor é melhor|%)\)/, '').toLowerCase() + ', ficou melhor que a média do grupo em ' + acima + ' de ' + cg.length + (modo === 'mes' ? ' meses' : ' anos') + ', com diferença média de ' + M.dif(mdif) + ' (' + (melhor ? 'acima' : 'abaixo') + ' da média).');
  }
  // 4) tendência
  if (com.length >= 2) {
    const a = com[0], b = com[com.length - 1], d = b.v - a.v, bom = M.dir > 0 ? d > 0 : d < 0;
    const eps = M.dir > 0 && M.nome.startsWith('Aprov') ? 1 : 0.005;
    c.push('Entre ' + a.label + ' e ' + b.label + ', o indicador foi de ' + M.fmt(a.v) + ' para ' + M.fmt(b.v) + ': ' + (Math.abs(d) < eps ? 'desempenho estável.' : bom ? 'evolução de ' + M.dif(Math.abs(d)).replace(/^\+/, '') + '.' : 'queda de ' + M.dif(Math.abs(d)).replace(/^\+/, '') + '.'));
  }
  // 5) regularidade
  if (com.length >= 3) {
    const v = com.map(p => p.v), m = v.reduce((x, y) => x + y, 0) / v.length, cv = m ? dp(v) / Math.abs(m) : 0;
    c.push('Regularidade: ' + (cv < 0.15 ? 'alta, com pouca oscilação' : cv < 0.3 ? 'moderada' : 'baixa, com oscilação forte') + ' entre os períodos (variação de ' + nf(cv * 100, 0) + '% em relação à média).');
  }
  // 6) ataque, defesa e disciplina no conjunto
  const S = com.reduce((s, p) => { ['pj', 'g', 'as', 'zmv', 'cam', 'caz', 'cav', 'men'].forEach(k => s[k] += (+p.me[k] || 0)); return s; }, {pj: 0, g: 0, as: 0, zmv: 0, cam: 0, caz: 0, cav: 0, men: 0});
  const poolAll = com.reduce((l, p) => l.concat(p.pool), []);
  const gMed = media(poolAll, x => (x.g + x.as) / x.pj), cMed = media(poolAll, x => (x.cam + x.caz + x.cav) / x.pj);
  const gas = (S.g + S.as) / S.pj;
  if (pos === 'GOL' || S.zmv > 0) c.push('Defesa: acumulou ' + S.zmv + ' ZMV (zaga menos vazada) no período analisado.');
  if (S.g + S.as > 0 || pos !== 'GOL') c.push('Ataque: ' + S.g + ' gol' + (S.g === 1 ? '' : 's') + ' e ' + S.as + ' assistência' + (S.as === 1 ? '' : 's') + ' (' + nf(gas, 2) + ' G+AS por jogo' + (gMed != null ? ', contra ' + nf(gMed, 2) + ' da média do grupo' : '') + ').');
  const cart = S.cam + S.caz + S.cav;
  c.push('Disciplina: ' + cart + (cart === 1 ? ' cartão' : ' cartões') + ' (' + S.cam + (S.cam === 1 ? ' amarelo' : ' amarelos') + ', ' + S.caz + (S.caz === 1 ? ' azul' : ' azuis') + ', ' + S.cav + (S.cav === 1 ? ' vermelho' : ' vermelhos') + ') e ' + S.men + ' MEN, ou ' + nf(cart / S.pj, 2) + ' cartões por jogo' + (cMed != null ? ', ' + (cart / S.pj <= cMed ? 'abaixo ou igual à' : 'acima da') + ' média do grupo de ' + nf(cMed, 2) : '') + '.');
  // 7) presença
  const part = com.map(p => p.me.pj / Math.max(...p.pool.map(x => x.pj)) * 100), pm = part.reduce((a, b) => a + b, 0) / part.length;
  c.push('Assiduidade: disputou em média ' + nf(pm, 0) + '% dos jogos de quem mais jogou em cada ' + unid + '.');
  return c.map(t => t.replace(/\.\.+/g, '.'));
}


/* ── Meses lado a lado entre anos ── */
const PAL = ['#60a5fa', '#f59e0b', '#a78bfa', '#f472b6', '#22d3ee', '#5aa81a'];
A.calcComp = function(nome, met){
  const M = MET[met] || MET.aprov, anos = A.anosMes(), cel = {}, yr = {};
  anos.forEach(ano => {
    cel[ano] = {};
    periodosMes(nome, ano).forEach(p => {
      p.ano = ano; p.v = p.me ? M.get(p.me) : null; p.grupo = media(p.pool, M.get);
      p.dif = (p.v != null && p.grupo != null) ? p.v - p.grupo : null;
      p.rank = p.me ? rankPts(p.pool, p.me) : null; p.total = p.pool.length; cel[ano][p.id] = p;
    });
    const rs = resumoMes(nome, ano); if (rs) yr[ano] = {...rs, v: M.get(rs.me)};
  });
  const com = anos.filter(a => Object.values(cel[a]).some(p => p.v != null));
  const todas = []; com.forEach(a => Object.values(cel[a]).forEach(p => { if (p.v != null) todas.push(p); }));
  const usable = lista => { const ok = lista.filter(p => p.me.pj >= MIN()); return ok.length >= 2 ? ok : lista; };
  const mel = (a, b) => M.dir > 0 ? a.v > b.v : a.v < b.v;
  const extremos = lista => { const u = usable(lista); if (u.length < 2) return {}; let b = u[0], w = u[0]; u.forEach(p => { if (mel(p, b)) b = p; if (mel(w, p)) w = p; }); return b === w ? {} : {best: b, worst: w}; };
  const porAno = {}; com.forEach(a => { const l = Object.values(cel[a]).filter(p => p.v != null); porAno[a] = {...extremos(l), n: l.length, media: media(usable(l), p => p.v)}; });
  const geral = extremos(todas);
  const R = {M, nome, met, anos, com, cel, yr, porAno, best: geral.best || null, worst: geral.worst || null, todas};
  R.comentarios = comentariosComp(R);
  return R;
};

function comentariosComp(R){
  const {M, nome, com, cel, yr, porAno} = R, c = [], mes = i => JOGOS.MES3[i], nomeM = M.nome.replace(/ \((menor é melhor|%)\)/, '').toLowerCase();
  if (!com.length) return c;
  // 1) ano a ano
  com.forEach(a => {
    const x = porAno[a], y = yr[a];
    let t = 'Em ' + a + ', ' + nome + (y ? ' terminou em ' + ord(y.rank) + ' lugar entre ' + y.total + ' jogadores no ranking de pontos (' + nf(y.me.pts, 0) + ' pontos em ' + y.me.pj + ' jogos)' : ' jogou');
    if (x.best) t += '; melhor mês: ' + mes(x.best.id) + ' (' + M.fmt(x.best.v) + '), pior mês: ' + mes(x.worst.id) + ' (' + M.fmt(x.worst.v) + ')';
    else t += '; só há um mês com jogos, então não há melhor e pior mês';
    c.push(t + '.');
  });
  // 2) último ano contra o anterior
  if (com.length >= 2) {
    const a1 = com[com.length - 2], a2 = com[com.length - 1], par = [];
    for (let m = 0; m < 12; m++) { const p = cel[a1][m], q = cel[a2][m]; if (p && q && p.v != null && q.v != null) par.push({m, d: q.v - p.v}); }
    if (par.length) {
      const bom = d => M.dir > 0 ? d > 0 : d < 0, sobe = par.filter(x => bom(x.d)).length, md = media(par, x => x.d);
      const mx = par.reduce((b, x) => (M.dir > 0 ? x.d > b.d : x.d < b.d) ? x : b, par[0]), mn = par.reduce((b, x) => (M.dir > 0 ? x.d < b.d : x.d > b.d) ? x : b, par[0]);
      c.push('Comparando ' + a2 + ' com ' + a1 + ', ' + nomeM + ' melhorou em ' + sobe + ' de ' + par.length + ' meses comparáveis, com variação média de ' + M.dif(md) + '. A maior melhora foi em ' + mes(mx.m) + ' (' + M.dif(mx.d) + ') e a maior piora em ' + mes(mn.m) + ' (' + M.dif(mn.d) + ').');
    } else c.push('Não há meses com jogos nos dois últimos anos para comparar mês a mês.');
  }
  // 3) sazonalidade
  const sz = []; for (let m = 0; m < 12; m++) { const v = com.map(a => cel[a][m]).filter(p => p && p.v != null && p.me.pj >= MIN()).map(p => p.v); if (v.length >= 2) sz.push({m, v: v.reduce((x, y) => x + y, 0) / v.length, n: v.length}); }
  if (sz.length >= 4) {
    const ord2 = sz.slice().sort((a, b) => M.dir > 0 ? b.v - a.v : a.v - b.v);
    c.push('Considerando só os meses que aparecem em mais de um ano, a média mais forte está em ' + mes(ord2[0].m) + ' (' + M.fmt(ord2[0].v) + ') e em ' + mes(ord2[1].m) + ' (' + M.fmt(ord2[1].v) + '), e a mais fraca em ' + mes(ord2[ord2.length - 1].m) + ' (' + M.fmt(ord2[ord2.length - 1].v) + ').');
  }
  // 4) evolução anual
  const ya = com.filter(a => yr[a]);
  if (ya.length >= 2) {
    const f = yr[ya[0]], l = yr[ya[ya.length - 1]], d = l.v - f.v, bom = M.dir > 0 ? d > 0 : d < 0;
    c.push('No ano inteiro, o indicador foi de ' + M.fmt(f.v) + ' em ' + ya[0] + ' para ' + M.fmt(l.v) + ' em ' + ya[ya.length - 1] + ': ' + (Math.abs(d) < 0.005 ? 'desempenho estável.' : (bom ? 'evolução de ' : 'queda de ') + M.dif(Math.abs(d)).replace(/^\+/, '') + '.'));
    const pos = ya.map(a => a + ': ' + ord(yr[a].rank) + ' de ' + yr[a].total).join('; ');
    c.push('Posição no ranking de pontos por ano: ' + pos + '.');
  }
  // 5) melhor e pior da história
  if (R.best && R.worst) c.push('Entre todos os meses de todos os anos, o melhor foi ' + mes(R.best.id) + '/' + R.best.ano + ' (' + M.fmt(R.best.v) + ', ' + ord(R.best.rank) + ' de ' + R.best.total + ' no mês) e o pior foi ' + mes(R.worst.id) + '/' + R.worst.ano + ' (' + M.fmt(R.worst.v) + ', ' + ord(R.worst.rank) + ' de ' + R.worst.total + ' no mês).');
  if (com.length === 1) c.push('Só há um ano com partidas na aba Jogos do ano. Importe os outros anos para acompanhar a evolução entre eles.');
  return c.map(t => t.replace(/\.\.+/g, '.'));
}

function renderComp(jog, met, root){
  const R = A.calcComp(jog, met); A.ultimoComp = R; const M = R.M, MS = JOGOS.MES3;
  if (!R.com.length) { root.innerHTML = '<div class="ana-vazio">' + esc(jog) + ' não tem jogos registrados na aba Jogos do ano com o filtro $ atual.</div>'; if (charts.cAna) { charts.cAna.destroy(); delete charts.cAna; } return; }
  const card = (l, v, cor, sub) => '<div class="kpi"><p class="kpi-lbl" style="margin-top:0">' + l + '</p><p class="kpi-name" style="color:' + cor + ';white-space:normal">' + v + '</p>' + (sub ? '<p class="ana-sub">' + sub + '</p>' : '') + '</div>';
  const ya = R.com.filter(a => R.yr[a]), vals = ya.map(a => R.yr[a].v);
  const melhorAno = ya.length ? ya.reduce((b, a) => (M.dir > 0 ? R.yr[a].v > R.yr[b].v : R.yr[a].v < R.yr[b].v) ? a : b, ya[0]) : null;
  let evo = '—', evoSub = 'precisa de 2 anos';
  if (ya.length >= 2) { const d = R.yr[ya[ya.length - 1]].v - R.yr[ya[0]].v; evo = M.dif(d); evoSub = ya[0] + ' → ' + ya[ya.length - 1] + ' (' + M.fmt(R.yr[ya[0]].v) + ' → ' + M.fmt(R.yr[ya[ya.length - 1]].v) + ')'; }
  let h = '<div class="ana-kpis">' +
    card('Melhor mês de todos os anos', R.best ? MS[R.best.id] + '/' + R.best.ano : '—', '#5aa81a', R.best ? M.fmt(R.best.v) + ' · ' + ord(R.best.rank) + ' de ' + R.best.total : 'sem comparação') +
    card('Pior mês de todos os anos', R.worst ? MS[R.worst.id] + '/' + R.worst.ano : '—', '#e63c41', R.worst ? M.fmt(R.worst.v) + ' · ' + ord(R.worst.rank) + ' de ' + R.worst.total : 'sem comparação') +
    card('Melhor ano', melhorAno ? melhorAno : '—', '#f59e0b', melhorAno ? M.fmt(R.yr[melhorAno].v) + ' · ' + ord(R.yr[melhorAno].rank) + ' de ' + R.yr[melhorAno].total : 'sem dados') +
    card('Evolução entre anos', evo, '#60a5fa', evoSub) + '</div>';
  h += '<div class="ana-chart" style="position:relative;height:360px"><canvas id="cAna"></canvas></div>';
  const ult = R.com[R.com.length - 1], pen = R.com.length >= 2 ? R.com[R.com.length - 2] : null;
  h += '<div class="ana-scroll"><table class="ana-tab" style="min-width:' + (300 + R.com.length * 120) + 'px"><thead><tr><th>Mês</th>' + R.com.map(a => '<th>' + a + '</th>').join('') + (pen ? '<th>' + ult + ' vs ' + pen + '</th>' : '') + '</tr></thead><tbody>';
  for (let m = 0; m < 12; m++) {
    const cs = R.com.map(a => R.cel[a][m]);
    if (cs.every(p => !p || p.v == null)) continue;
    h += '<tr><td><b>' + MS[m] + '</b></td>' + cs.map(p => {
      if (!p || p.v == null) return '<td class="ana-off">—</td>';
      const cls = p === R.best ? 'ana-best' : p === R.worst ? 'ana-worst' : '';
      return '<td class="' + cls + '"><b>' + M.fmt(p.v) + '</b> <span class="ana-dim2">' + p.me.pj + ' j' + (p.me.pj < MIN() ? ' *' : '') + '</span></td>';
    }).join('');
    if (pen) { const p = R.cel[pen][m], q = R.cel[ult][m]; if (p && q && p.v != null && q.v != null) { const d = q.v - p.v, bom = M.dir > 0 ? d >= 0 : d <= 0; h += '<td style="color:' + (bom ? '#5aa81a' : '#e63c41') + ';font-weight:700">' + M.dif(d) + '</td>'; } else h += '<td class="ana-off">—</td>'; }
    h += '</tr>';
  }
  h += '<tr class="ana-tot"><td><b>Ano inteiro</b></td>' + R.com.map(a => R.yr[a] ? '<td><b>' + M.fmt(R.yr[a].v) + '</b> <span class="ana-dim2">' + ord(R.yr[a].rank) + ' de ' + R.yr[a].total + '</span></td>' : '<td class="ana-off">—</td>').join('') + (pen && R.yr[ult] && R.yr[pen] ? '<td style="font-weight:700">' + M.dif(R.yr[ult].v - R.yr[pen].v) + '</td>' : (pen ? '<td class="ana-off">—</td>' : '')) + '</tr>';
  h += '</tbody></table></div><p class="ana-nota">Cada célula mostra o indicador escolhido no mês e o número de jogos (j). * Menos de ' + MIN() + ' jogos: fica fora da escolha do melhor e do pior mês quando há outros meses para comparar. Verde e vermelho nas células marcam o melhor e o pior mês de todos os anos. Posição = ranking de pontos entre os jogadores com jogos no período, respeitando o filtro $ do topo.</p>';
  h += '<div class="ana-com"><p class="sec">Leitura da evolução de ' + esc(jog) + ' entre os anos</p><ul>' + R.comentarios.map(t => '<li>' + esc(t) + '</li>').join('') + '</ul></div>';
  root.innerHTML = h; desenharComp(R);
}

function desenharComp(R){
  try {
    const M = R.M, cd = gc(), dark = isDark(), ult = R.com[R.com.length - 1];
    const ds = R.com.map((a, i) => { const last = a === ult, cor = PAL[(R.com.length - 1 - i) % PAL.length];
      return {label: String(a), data: Array.from({length: 12}, (_, m) => { const p = R.cel[a][m]; return p && p.v != null ? p.v : null; }), borderColor: cor, backgroundColor: cor + '33', borderWidth: last ? 4 : 2, tension: .25, spanGaps: false, pointRadius: last ? 5 : 3, pointBackgroundColor: cor}; });
    mc('cAna', {type: 'line', data: {labels: JOGOS.MES3.slice(), datasets: ds}, options: {
      responsive: true, maintainAspectRatio: false, interaction: {mode: 'index', intersect: false},
      plugins: {...cd.plugins, legend: {labels: {color: dark ? '#eef1ff' : '#0b1233', font: {size: 13}}},
        title: {display: true, text: R.nome + ' · ' + M.nome + ' · meses lado a lado entre os anos', color: dark ? '#eef1ff' : '#0b1233', font: {size: 14, weight: 'bold'}},
        tooltip: {callbacks: {label: c => c.dataset.label + ': ' + (c.parsed.y == null ? '—' : M.fmt(c.parsed.y))}},
        datalabels: {display: c => c.datasetIndex === ds.length - 1 && c.dataset.data[c.dataIndex] != null, align: 'top', anchor: 'end', offset: 4, color: dark ? '#eef1ff' : '#0b1233', font: {size: 12, weight: 'bold'}, formatter: v => M.fmt(v)}},
      scales: {x: {...cd.scales.x, ticks: {...cd.scales.x.ticks, font: {size: 12}}}, y: {...cd.scales.y, beginAtZero: true, grace: '12%', ticks: {...cd.scales.y.ticks, font: {size: 12}}}}}, plugins: [ChartDataLabels]});
  } catch (e) { console.error('analise: gráfico comparativo', e); }
}

/* ── tela ── */
const $ = id => document.getElementById(id);
function opt(list, sel, fmt){ return list.map(v => '<option value="' + esc(v) + '"' + (String(v) === String(sel) ? ' selected' : '') + '>' + esc(fmt ? fmt(v) : v) + '</option>').join(''); }

A.render = function(){
  const root = $('anaCorpo'); if (!root || typeof rawData === 'undefined' || !rawData.length) return;
  const nomes = A.jogadores();
  let jog = $('anaJog').value; if (A.pref) { if (nomes.includes(A.pref)) jog = A.pref; A.pref = null; } if (!nomes.includes(jog)) { const a = aggData(filteredData); jog = a.length ? a[0].nome : nomes[0]; }
  $('anaJog').innerHTML = opt(nomes, jog);
  const modo = $('anaModo').value || 'ano';
  const anos = A.anosMes(); let ano = +$('anaAno').value; if (!anos.includes(ano)) ano = anos.length ? anos[anos.length - 1] : 0;
  $('anaAno').innerHTML = opt(anos, ano); $('anaAno').style.display = modo === 'mes' ? '' : 'none';
  if (A.focoJog !== jog) { A.focoJog = jog; A.foco = 0; }
  if (A.foco && !A.anosDe(jog).includes(A.foco)) A.foco = 0;
  A.botoesAnos(jog);
  if (!$('anaMet').options.length) $('anaMet').innerHTML = Object.keys(MET).map(k => '<option value="' + k + '">' + MET[k].nome + '</option>').join('');
  const met = $('anaMet').value || 'aprov';
  if (modo === 'comp' && !anos.length) { root.innerHTML = '<div class="ana-vazio">Ainda não há partidas na aba <b>Jogos do ano</b>. A comparação mensal entre anos usa essas partidas: lance os jogos ou importe o histórico das planilhas de cada ano.</div>'; if (charts.cAna) { charts.cAna.destroy(); delete charts.cAna; } return; }
  if (modo === 'comp') { renderComp(jog, met, root); return; }
  if (modo === 'mes' && !anos.length) { root.innerHTML = '<div class="ana-vazio">Ainda não há partidas na aba <b>Jogos do ano</b>. A análise por mês usa essas partidas: lance os jogos ou importe o histórico das planilhas e escolha o ano aqui.</div>'; if (charts.cAna) { charts.cAna.destroy(); delete charts.cAna; } return; }
  const R = A.calc(jog, modo, ano, met); A.ultimo = R;
  if (!R.com.length) { root.innerHTML = '<div class="ana-vazio">' + esc(jog) + ' não tem jogos registrados ' + (modo === 'mes' ? 'em ' + ano : 'na base') + ' com o filtro $ atual.</div>'; if (charts.cAna) { charts.cAna.destroy(); delete charts.cAna; } return; }
  const M = R.M, ult = R.com[R.com.length - 1], rs = R.resumo || {label: ult.label, rank: ult.rank, total: ult.total, me: ult.me};
  const card = (l, v, cor, sub) => '<div class="kpi"><p class="kpi-lbl" style="margin-top:0">' + l + '</p><p class="kpi-name" style="color:' + cor + ';white-space:normal">' + v + '</p>' + (sub ? '<p class="ana-sub">' + sub + '</p>' : '') + '</div>';
  const un = modo === 'mes' ? 'Mês' : 'Ano';
  let h = '<div class="ana-kpis">' +
    card('Posição no ranking (' + rs.label + ')', ord(rs.rank) + ' de ' + rs.total, '#f59e0b', nf(rs.me.pts, 0) + ' pts em ' + rs.me.pj + ' jogos') +
    card('Posição em campo', esc(rs.me.pos || ult.me.pos || '—'), '#60a5fa', 'Aprov. ' + nf(rs.me.aprov, 1) + '% em ' + rs.label) +
    card('Melhor ' + un.toLowerCase(), R.best ? esc(R.best.label) : '—', '#5aa81a', R.best ? M.fmt(R.best.v) + ' · ' + ord(R.best.rank) + ' de ' + R.best.total : 'sem comparação') +
    card('Pior ' + un.toLowerCase(), R.worst ? esc(R.worst.label) : '—', '#e63c41', R.worst ? M.fmt(R.worst.v) + ' · ' + ord(R.worst.rank) + ' de ' + R.worst.total : 'sem comparação') +
    '</div>';
  h += '<div class="ana-chart" style="position:relative;height:340px"><canvas id="cAna"></canvas></div>';
  h += '<div class="ana-scroll"><table class="ana-tab"><thead><tr><th>' + un + '</th><th>Jogos</th><th>Pts</th><th>Aprov.</th><th>G</th><th>AS</th><th>ZMV</th><th>Cartões</th><th>Posição</th><th>' + esc(M.nome.replace(/ \(menor é melhor\)/, '')) + '</th><th>Grupo</th><th>Destaque</th></tr></thead><tbody>';
  R.per.forEach(p => {
    if (!p.me) { h += '<tr class="ana-off"><td>' + esc(p.label) + '</td><td colspan="11">Não jogou</td></tr>'; return; }
    const tag = p === R.best ? '<span class="badge" style="background:#5aa81a22;color:#5aa81a">Melhor</span>' : p === R.worst ? '<span class="badge" style="background:#e63c4122;color:#e63c41">Pior</span>' : '';
    const cor = p.dif == null ? '' : ((M.dir > 0 ? p.dif >= 0 : p.dif <= 0) ? '#5aa81a' : '#e63c41');
    h += '<tr' + (p === R.best ? ' class="ana-best"' : p === R.worst ? ' class="ana-worst"' : '') + '><td><b>' + esc(p.label) + '</b></td><td>' + p.me.pj + (p.me.pj < MIN() ? ' <span class="ana-dim" title="Menos de ' + MIN() + ' jogos">*</span>' : '') + '</td><td>' + nf(p.me.pts, 0) + '</td><td>' + nf(p.me.aprov, 1) + '%</td><td>' + p.me.g + '</td><td>' + p.me.as + '</td><td>' + p.me.zmv + '</td><td>' + (p.me.cam + p.me.caz + p.me.cav) + '</td><td>' + ord(p.rank) + ' de ' + p.total + '</td><td><b>' + M.fmt(p.v) + '</b></td><td style="color:' + cor + '">' + (p.grupo != null ? M.fmt(p.grupo) + ' (' + M.dif(p.dif) + ')' : '—') + '</td><td>' + tag + '</td></tr>';
  });
  h += '</tbody></table></div><p class="ana-nota">* Menos de ' + MIN() + ' jogos no período: fica fora da escolha do melhor e do pior quando há outros períodos. Posição = ranking de pontos entre os jogadores com jogos no período, respeitando o filtro $ do topo. Grupo = média simples dos jogadores que jogaram no período.</p>';
  h += '<div class="ana-com"><p class="sec">Leitura do desempenho de ' + esc(jog) + '</p><ul>' + R.comentarios.map(t => '<li>' + esc(t) + '</li>').join('') + '</ul></div>';
  root.innerHTML = h;
  desenhar(R);
};

function desenhar(R){
  try {
    const M = R.M, cd = gc(), dark = isDark();
    const idxB = R.per.indexOf(R.best), idxW = R.per.indexOf(R.worst);
    const cor = (i, p) => i === idxB ? '#f59e0b' : i === idxW ? '#e63c41' : '#5aa81a';
    const ds = [
      {label: R.nome, data: R.per.map(p => p.v), borderColor: '#5aa81a', backgroundColor: '#5aa81a33', borderWidth: 3, tension: .25, spanGaps: false,
       pointRadius: R.per.map((p, i) => i === idxB || i === idxW ? 8 : 5), pointBackgroundColor: R.per.map(cor), pointBorderColor: R.per.map(cor)},
      {label: 'Média do grupo', data: R.per.map(p => p.grupo), borderColor: '#60a5fa', backgroundColor: 'transparent', borderWidth: 2, borderDash: [6, 5], tension: .25, pointRadius: 3, pointBackgroundColor: '#60a5fa'}
    ];
    mc('cAna', {type: 'line', data: {labels: R.per.map(p => p.label), datasets: ds}, options: {
      responsive: true, maintainAspectRatio: false, interaction: {mode: 'index', intersect: false},
      plugins: {...cd.plugins, legend: {labels: {color: dark ? '#eef1ff' : '#0b1233', font: {size: 13}}},
        title: {display: true, text: R.nome + ' · ' + M.nome + (R.modo === 'mes' ? ' · ' + R.ano : ' · por ano'), color: dark ? '#eef1ff' : '#0b1233', font: {size: 14, weight: 'bold'}},
        tooltip: {callbacks: {label: c => c.dataset.label + ': ' + (c.parsed.y == null ? '—' : M.fmt(c.parsed.y))}},
        datalabels: {display: c => c.datasetIndex === 0 && c.dataset.data[c.dataIndex] != null, align: 'top', anchor: 'end', offset: 4, color: dark ? '#eef1ff' : '#0b1233', font: {size: 12, weight: 'bold'}, formatter: v => M.fmt(v)}},
      scales: {x: {...cd.scales.x, ticks: {...cd.scales.x.ticks, font: {size: 12}}}, y: {...cd.scales.y, beginAtZero: true, grace: '12%', ticks: {...cd.scales.y.ticks, font: {size: 12}}}}}, plugins: [ChartDataLabels]});
  } catch (e) { console.error('analise: gráfico', e); }
}

/* ── impressão da análise individual (folha A4 em tema claro, aberta em nova aba) ── */
const AZ = '#1B4E8C', CZ = '#A3A3A3', TX = '#2D3748';
function imgGrafico(tipo, R){
  const M = R.M, cv = document.createElement('canvas'); cv.width = 1000; cv.height = 400;
  let labels, ds, titulo;
  if (tipo === 'comp') {
    const ult = R.com[R.com.length - 1], tons = ['#7C9CC7', CZ, TX, '#C9D6EA'];
    labels = JOGOS.MES3.slice(); titulo = R.nome + ' · ' + M.nome + ' · meses lado a lado entre os anos';
    let k = 0;
    ds = R.com.map(a => { const last = a === ult, cor = last ? AZ : tons[k++ % tons.length];
      return {label: String(a), data: Array.from({length: 12}, (_, m) => { const p = R.cel[a][m]; return p && p.v != null ? p.v : null; }), borderColor: cor, backgroundColor: cor, borderWidth: last ? 4 : 2, tension: .25, spanGaps: false, pointRadius: last ? 5 : 3, pointBackgroundColor: cor}; });
  } else {
    const iB = R.per.indexOf(R.best), iW = R.per.indexOf(R.worst);
    labels = R.per.map(p => p.label); titulo = R.nome + ' · ' + M.nome + (R.modo === 'mes' ? ' · ' + R.ano : ' · por ano');
    const cor = i => i === iW ? TX : AZ;
    ds = [{label: R.nome, data: R.per.map(p => p.v), borderColor: AZ, backgroundColor: AZ, borderWidth: 3, tension: .25, spanGaps: false,
           pointRadius: R.per.map((p, i) => i === iB || i === iW ? 8 : 5), pointBackgroundColor: R.per.map((p, i) => cor(i)), pointBorderColor: R.per.map((p, i) => cor(i))},
          {label: 'Média do grupo', data: R.per.map(p => p.grupo), borderColor: CZ, backgroundColor: CZ, borderWidth: 2, borderDash: [6, 5], tension: .25, pointRadius: 3, pointBackgroundColor: CZ}];
  }
  const ch = new Chart(cv, {type: 'line', data: {labels, datasets: ds}, options: {
    responsive: false, animation: false, devicePixelRatio: 2,
    plugins: {legend: {labels: {color: TX, font: {size: 13}}}, title: {display: true, text: titulo, color: AZ, font: {size: 15, weight: 'bold'}}, tooltip: {enabled: false},
      datalabels: {display: c => c.datasetIndex === (tipo === 'comp' ? ds.length - 1 : 0) && c.dataset.data[c.dataIndex] != null, align: 'top', anchor: 'end', offset: 4, color: TX, font: {size: 12, weight: 'bold'}, formatter: v => M.fmt(v)}},
    scales: {x: {grid: {color: '#E5E7EB'}, ticks: {color: TX, font: {size: 12}}}, y: {grid: {color: '#E5E7EB'}, beginAtZero: true, grace: '12%', ticks: {color: TX, font: {size: 12}}}}},
    plugins: [ChartDataLabels, {id: 'fundo', beforeDraw: c => { c.ctx.save(); c.ctx.fillStyle = '#fff'; c.ctx.fillRect(0, 0, c.width, c.height); c.ctx.restore(); }}]});
  const url = cv.toDataURL('image/png'); ch.destroy(); return url;
}

A.imprimir = function(){
  const root = $('anaCorpo'), kp = root && root.querySelector('.ana-kpis');
  if (!kp) { if (typeof showToast === 'function') showToast('Escolha um jogador com jogos no período para imprimir a análise.', '#c42a30'); return; }
  const modo = $('anaModo').value || 'ano', R = modo === 'comp' ? A.ultimoComp : A.ultimo;
  if (!R) return;
  const limpa = el => { const c = el.cloneNode(true); [c, ...c.querySelectorAll('[style]')].forEach(e => { if (e.style) { e.style.color = ''; e.style.background = ''; e.style.minWidth = ''; e.style.whiteSpace = ''; } });
    c.querySelectorAll('.badge').forEach(b => { b.className = /melhor/i.test(b.textContent) ? 'bd bd-m' : 'bd bd-p'; b.removeAttribute('style'); b.removeAttribute('title'); });
    c.querySelectorAll('[title]').forEach(e => e.removeAttribute('title')); return c.outerHTML; };
  const q = s => root.querySelector(s);
  const jog = R.nome, now = new Date(), p2 = n => ('0' + n).slice(-2);
  const dataBr = p2(now.getDate()) + '/' + p2(now.getMonth() + 1) + '/' + now.getFullYear() + ' ' + p2(now.getHours()) + ':' + p2(now.getMinutes());
  const dataIso = now.getFullYear() + '-' + p2(now.getMonth() + 1) + '-' + p2(now.getDate());
  const slug = jog.normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/[^A-Za-z0-9]+/g, '');
  const fp = document.getElementById('fPago'), fpTxt = fp && !fp.disabled && fp.value ? fp.options[fp.selectedIndex].text : 'Todos os jogadores';
  const base = (document.getElementById('updDate') || {}).textContent || '—';
  const lg = document.getElementById('hdr-logo'), img = lg ? (lg.tagName === 'IMG' ? lg : lg.querySelector('img')) : null, logo = img ? img.src : '';
  const modoTxt = modo === 'mes' ? 'Evolução por mês de ' + R.ano : modo === 'comp' ? 'Meses lado a lado entre os anos' : 'Evolução por ano';
  const grafico = imgGrafico(modo === 'comp' ? 'comp' : 'ano', R);
  const css = '@page{size:A4 portrait;margin:14mm 12mm 18mm 12mm;@bottom-right{content:"Página " counter(page) " de " counter(pages);font:8pt Inter,Arial,sans-serif;color:' + TX + '}@bottom-left{content:"Perebas Society Laguna · Análise individual · ' + jog.replace(/["\\]/g, '') + '";font:8pt Inter,Arial,sans-serif;color:' + TX + '}}' +
    '*{box-sizing:border-box;-webkit-print-color-adjust:exact;print-color-adjust:exact}body{margin:0;font-family:Inter,Arial,sans-serif;color:' + TX + ';font-size:9.5pt;line-height:1.4}' +
    '#bar{position:sticky;top:0;background:' + AZ + ';color:#fff;padding:8px 16px;display:flex;justify-content:space-between;align-items:center;font-size:10pt}#bar button{background:#fff;color:' + AZ + ';border:0;border-radius:6px;padding:6px 16px;font-weight:700;cursor:pointer;font-size:10pt}#bar .h{font-size:8pt;opacity:.9;margin-right:10px}' +
    '.pg{max-width:186mm;margin:0 auto;padding:10px 0 20mm}.cab{display:flex;align-items:center;gap:12px;border-bottom:1.5px solid ' + CZ + ';padding-bottom:8px;margin-bottom:10px}.cab img{width:17mm;height:17mm;object-fit:contain}' +
    'h1{margin:0;font-size:17pt;color:' + AZ + ';font-weight:800}.jg{font-size:13pt;font-weight:700;margin-top:1px}.meta{font-size:8pt;margin-top:2px}' +
    '.ana-kpis{display:grid;grid-template-columns:repeat(4,1fr);gap:6px;margin:8px 0}.kpi{border:1px solid ' + CZ + ';border-radius:4px;padding:6px 8px;break-inside:avoid}.kpi-lbl{margin:0;font-size:7pt;text-transform:uppercase;letter-spacing:.03em}.kpi-name{margin:2px 0 0;font-size:13pt;font-weight:800;color:' + AZ + '}.ana-sub{margin:1px 0 0;font-size:7.5pt}' +
    '.gr{break-inside:avoid;margin:6px 0}.gr img{width:100%;display:block}.fonte{font-size:7pt;margin:2px 0 8px}' +
    '.ana-tab{width:100%;border-collapse:collapse;font-size:8pt;table-layout:auto}.ana-tab th{background:' + AZ + ';color:#fff;text-align:left;padding:4px 5px;font-weight:700}.ana-tab td{padding:3px 5px;border-bottom:1px solid ' + CZ + '}.ana-tab tr{break-inside:avoid}' +
    '.ana-best td,td.ana-best{background:#E3EBF6}.ana-worst td,td.ana-worst{background:#EDEDED}.ana-off{color:#6b6b6b}.ana-tot td{font-weight:700;border-top:1.5px solid ' + AZ + '}.ana-dim,.ana-dim2{font-size:7pt;font-weight:400}' +
    '.bd{display:inline-block;padding:0 5px;border-radius:3px;font-size:7pt;font-weight:700;border:1px solid}.bd-m{color:' + AZ + ';border-color:' + AZ + '}.bd-p{color:' + TX + ';border-color:' + TX + '}' +
    '.ana-nota{font-size:7.5pt;margin:5px 0 10px}.ana-com li{break-inside:avoid}.ana-com{border-top:1.5px solid ' + CZ + ';padding-top:6px}.ana-com .sec{margin:0 0 4px;font-size:11pt;font-weight:800;color:' + AZ + '}.ana-com ul{margin:0;padding-left:16px}.ana-com li{margin:2px 0}' +
    '@media print{#bar{display:none}.pg{padding:0}}';
  const html = '<!DOCTYPE html><html lang="pt-BR"><head><meta charset="utf-8"><title>' + dataIso + '_Analise_Desempenho_' + slug + '_v1</title>' +
    '<link rel="stylesheet" href="https://cdn.jsdelivr.net/npm/@fontsource-variable/inter@5/index.css"><style>' + css + '</style></head><body>' +
    '<div id="bar"><span>Análise individual de ' + esc(jog) + '</span><div><span class="h">Escolha "Salvar como PDF" no destino</span><button onclick="window.print()">Imprimir / Salvar PDF</button></div></div>' +
    '<div class="pg"><div class="cab">' + (logo ? '<img src="' + logo + '" alt="Perebas Society Laguna">' : '') + '<div><h1>Análise individual de desempenho</h1><div class="jg">' + esc(jog) + '</div>' +
    '<div class="meta">' + esc(modoTxt) + ' · Indicador: ' + esc(R.M.nome) + ' · Filtro $: ' + esc(fpTxt) + ' · Gerado em ' + dataBr + '</div></div></div>' +
    limpa(kp) + '<div class="gr"><img src="' + grafico + '" alt="Gráfico de desempenho"><div class="fonte">Fonte: Perebas Society Laguna, dashboard de scouts (base ' + anosTxt() + ' e aba Jogos do ano). Data-base: ' + esc(base) + '.</div></div>' +
    (q('.ana-scroll') ? limpa(q('.ana-scroll')) : '') + (q('.ana-nota') ? limpa(q('.ana-nota')) : '') + (q('.ana-com') ? limpa(q('.ana-com')) : '') +
    '</div></body></html>';
  const url = URL.createObjectURL(new Blob([html], {type: 'text/html;charset=utf-8'}));
  const win = window.open(url, '_blank');
  if (!win) { const a = document.createElement('a'); a.href = url; a.download = dataIso + '_Analise_Desempenho_' + slug + '_v1.html'; document.body.appendChild(a); a.click(); a.remove();
    if (typeof showToast === 'function') showToast('O navegador bloqueou a nova aba: baixei o arquivo da análise para você abrir e imprimir.', '#1B4E8C'); }
  setTimeout(() => URL.revokeObjectURL(url), 120000);
};
window.renderAnalise = A.render;
})();

/* ══════════════════════════════════════════════════════════════
   SORTEIO DE TIMES e NÍVEL DOS JOGADORES (estrelas): só administradores
   ══════════════════════════════════════════════════════════════ */
(function(){
'use strict';
const JG = window.JOGOS, I = JG._int;
if (!I) return;
const {SC, ir, desenhar, voltar, cab, rod, toast, LET, exigeAdmin} = I;
const {$, esc, norm} = JG;
const LS = {idade: 'parebas_faixas', niv: 'parebas_niveis', cheg: 'parebas_chegada', hist: 'parebas_sorteios', cfg: 'parebas_sorteio_cfg'};
const lsLer = (k, d) => { try { return JSON.parse(localStorage.getItem(k) || 'null') || d; } catch (e) { return d; } };
const lsGravar = (k, v) => { try { localStorage.setItem(k, JSON.stringify(v)); } catch (e) {} };
const naNuvem = () => !!(JG.SB && JG.SB.ativo());
function redesenhar(){ const b = document.querySelector('#jgSheet .jg-sh-b'), y = b ? b.scrollTop : 0; desenhar(); const n = document.querySelector('#jgSheet .jg-sh-b'); if (n) n.scrollTop = y; }
JG.redesenhar = redesenhar;

/* ── estrelas ── */
JG.niveis = null;   // estrelas em uso (manual ou média dos votos, conforme o critério)
JG.nivInfo = null;  // {criterio, manual, ajustes, meus, votos, votantes, admins}
const emVotacao = () => !!(JG.nivInfo && JG.nivInfo.criterio === 'votacao');
JG.carregarNiveis = async function(){
  if (!naNuvem()) { JG.niveis = lsLer(LS.niv, {}); JG.nivInfo = {criterio: 'manual', faixas: lsLer(LS.idade, {})}; return true; }
  if (!(JG.eu && JG.eu.admin)) { JG.niveis = null; JG.nivInfo = null; return false; }
  try {
    const r = await JG.sbRpc('niveis_listar', {}) || {};
    JG.nivInfo = {criterio: r.criterio || 'manual', manual: r.manual || {}, ajustes: r.ajustes || {}, meus: r.meus || {}, votos: r.votos || {}, votantes: r.votantes || 0, admins: r.admins || 0, faixas: r.faixas || {}};
    JG.niveis = r.niveis || {}; return true;
  } catch (e) { return false; }
};
const nivelDe = n => (JG.niveis && +JG.niveis[n]) || 0;
JG.nivelDe = nivelDe;
/* o que o toque nas estrelas altera: o meu voto (votação) ou a nota do jogador (manual) */
const meuNivel = n => emVotacao() ? +JG.nivInfo.meus[n] || 0 : nivelDe(n);
JG.definirNivel = async function(n, v){
  if (!JG.niveis) JG.niveis = {};
  if (emVotacao()) {
    const meus = JG.nivInfo.meus, antes = +meus[n] || 0;
    if (v) meus[n] = v; else delete meus[n];
    try {
      const r = await JG.sbRpc('nivel_votar', {jogador: n, estrelas: v});
      if (r.n) JG.nivInfo.votos[n] = {n: r.n, media: r.media}; else delete JG.nivInfo.votos[n];
      if (r.nivel) JG.niveis[n] = r.nivel; else delete JG.niveis[n];
      return true;
    } catch (e) {
      if (antes) meus[n] = antes; else delete meus[n];
      toast('⚠️ Não consegui registrar o voto: ' + (e.message || e), '#e63c41'); return false;
    }
  }
  const antes = nivelDe(n);
  if (v) JG.niveis[n] = v; else delete JG.niveis[n];
  if (!naNuvem()) { lsGravar(LS.niv, JG.niveis); return true; }
  try { await JG.sbRpc('nivel_definir', {jogador: n, estrelas: v}); return true; }
  catch (e) {
    if (antes) JG.niveis[n] = antes; else delete JG.niveis[n];
    toast('⚠️ Não consegui salvar as estrelas de ' + n + ': ' + (e.message || e), '#e63c41'); return false;
  }
};
const fmtN = v => String(v).replace('.', ',');

/* ── idade: guardamos o ano de nascimento, e a idade avança sozinha na virada do ano ── */
/* ── idade: cada jogador fica em uma faixa, e o sorteio reparte cada faixa entre os times ── */
const FAIXAS = ['15 a 29', '30 a 42', '43 a 55', '56 ou mais'];
const faixaDe = n => +((JG.nivInfo && JG.nivInfo.faixas) || {})[n] || 0;   // 1 a 4; 0 = não informada
const rotFaixa = n => faixaDe(n) ? FAIXAS[faixaDe(n) - 1] + ' anos' : '';
const opFaixa = (v, vazio) => '<option value="">' + vazio + '</option>' + FAIXAS.map((r, i) => '<option value="' + (i + 1) + '"' + (v === i + 1 ? ' selected' : '') + '>' + r + ' anos</option>').join('');
JG.definirFaixa = async function(n, v){
  if (!JG.nivInfo) return false;
  const m = JG.nivInfo.faixas || (JG.nivInfo.faixas = {}), antes = +m[n] || 0;
  if (antes === v) return true;
  if (v) m[n] = v; else delete m[n];
  if (!naNuvem()) { lsGravar(LS.idade, m); return true; }
  try { await JG.sbRpc('idade_definir', {jogador: n, faixa: v}); return true; }
  catch (e) {
    if (antes) m[n] = antes; else delete m[n];
    toast('⚠️ Não consegui salvar a faixa de idade de ' + n + ': ' + (e.message || e), '#e63c41'); return false;
  }
};
JG.blocoIdadeFicha = () => {
  const rot = '<label class="jg-lb" for="cadIdade">Faixa de idade</label>';
  if (!JG.nivInfo) return rot + '<div class="jg-dica">Não consegui carregar a idade agora. Feche e abra a ficha de novo.</div>';
  return rot + '<select class="jg-in" id="cadIdade">' + opFaixa(JG.cad.novo ? 0 : faixaDe(JG.cad.nome), 'Não informada') + '</select>' +
    '<div class="jg-dica">O sorteio reparte cada faixa entre os times.</div>';
};
JG.CHG.idade = async (v, el) => {
  const n = el.dataset.n;
  if (!(await JG.definirFaixa(n, +v || 0))) el.value = faixaDe(n) || '';
};
/* o próprio jogador escolhe a faixa dele, em Minha conta */
JG.blocoMinhaFaixa = () => {
  setTimeout(carregaMinhaFaixa, 0);
  return '<label class="jg-lb" for="minhaFaixa">Minha faixa de idade</label><select class="jg-in" id="minhaFaixa" data-jgch="minhaFaixa" disabled><option value="">Carregando…</option></select>' +
    '<div class="jg-dica">Usada no sorteio dos times. Visível para você e para os administradores.</div><div class="jg-erro" id="jgErroFaixa"></div>';
};
async function carregaMinhaFaixa(){
  const el = $('minhaFaixa'); if (!el) return;
  try { const r = await JG.sbRpc('minha_faixa', {}), v = +r.faixa || 0; el.innerHTML = opFaixa(v, 'Escolha a sua faixa'); el.dataset.v = v || ''; el.disabled = false; }
  catch (e) { el.innerHTML = '<option value="">Indisponível</option>'; const er = $('jgErroFaixa'); if (er) er.textContent = e.message || 'Não consegui carregar a sua faixa de idade.'; }
}
JG.CHG.minhaFaixa = async (v, el) => {
  const er = $('jgErroFaixa'); if (er) er.textContent = ''; el.disabled = true;
  try { const r = await JG.sbRpc('minha_faixa', {faixa: +v || 0}); el.dataset.v = r.faixa || ''; toast('✅ Faixa de idade salva', '#5aa81a'); }
  catch (e) { el.value = el.dataset.v || ''; if (er) er.textContent = e.message || 'Não consegui salvar a faixa de idade.'; }
  el.disabled = false;
};
/* estrelas só para leitura, com meia estrela (média dos votos) */
const estrelasFixas = v => '<jg-nota role="img" aria-label="' + fmtN(v) + (v < 2 ? ' estrela' : ' estrelas') + '">' + [1, 2, 3, 4, 5].map(i => '<jg-e' + (v >= i ? ' class="c"' : v >= i - 0.5 ? ' class="m"' : '') + '>★</jg-e>').join('') + '</jg-nota>';
const ajusteDe = n => (emVotacao() && +((JG.nivInfo.ajustes || {})[n])) || 0;
function resumoVoto(n){
  const v = JG.nivInfo && JG.nivInfo.votos && JG.nivInfo.votos[n], e = nivelDe(n);
  if (ajusteDe(n)) return 'Nota ' + estrelasFixas(e) + ' · ajustada pelo master' + (v ? ' · média ' + Number(v.media).toFixed(1).replace('.', ',') + ' (' + v.n + (v.n === 1 ? ' voto' : ' votos') + ')' : '');
  if (v) return 'Nota ' + estrelasFixas(e) + ' · média ' + Number(v.media).toFixed(1).replace('.', ',') + ' (' + v.n + (v.n === 1 ? ' voto' : ' votos') + ')';
  return e ? 'Sem votos, vale a manual ' + estrelasFixas(e) : 'Sem votos';
}
const linhaVoto = n => '<span class="jg-dica jg-niv-media" data-n="' + esc(n) + '">' + resumoVoto(n) + '</span>';
function estrelas(n, v, acao){
  let h = '<span class="jg-stars" role="group" aria-label="Nível de ' + esc(n) + '">';
  for (let i = 1; i <= 5; i++) h += '<button type="button" class="jg-st' + (i <= v ? ' on' : '') + '" data-jg="' + acao + '" data-n="' + esc(n) + '" data-v="' + i + '" aria-pressed="' + (i === v) + '" aria-label="' + i + (i > 1 ? ' estrelas' : ' estrela') + '">★</button>';
  return h + '</span>';
}
const pinta = (s, v) => { if (s) s.querySelectorAll('.jg-st').forEach(b => { b.classList.toggle('on', +b.dataset.v <= v); b.setAttribute('aria-pressed', +b.dataset.v === v); }); };
function selAjuste(n){
  if (!(emVotacao() && JG.eu && JG.eu.master)) return '';
  const a = ajusteDe(n);
  return '<select class="jg-aj' + (a ? ' on' : '') + '" data-jgch="nivAjuste" data-n="' + esc(n) + '" aria-label="Ajustar a nota de ' + esc(n) + '"><option value="">' + (a ? '↩ Voltar à média dos votos' : '✏️ Ajustar nota') + '</option>' +
    [1, 1.5, 2, 2.5, 3, 3.5, 4, 4.5, 5].map(v => '<option value="' + v + '"' + (a === v ? ' selected' : '') + '>' + (a === v ? 'Ajuste: ' : '') + fmtN(v) + (v < 2 ? ' estrela' : ' estrelas') + '</option>').join('') + '</select>';
}
function atualizaNota(n){
  document.querySelectorAll('#jgSheet .jg-niv-media').forEach(e => { if (e.dataset.n === n) e.innerHTML = resumoVoto(n); });
  document.querySelectorAll('#jgSheet .jg-aj').forEach(e => { if (e.dataset.n === n) e.outerHTML = selAjuste(n); });
}
JG.CHG.nivAjuste = async (v, el) => {
  const n = el.dataset.n; el.disabled = true;
  try {
    const r = await JG.sbRpc('nivel_ajustar', {jogador: n, estrelas: +v || 0});
    if (r.ajuste) JG.nivInfo.ajustes[n] = r.ajuste; else delete JG.nivInfo.ajustes[n];
    if (!JG.niveis) JG.niveis = {};
    if (r.nivel) JG.niveis[n] = r.nivel; else delete JG.niveis[n];
    toast(r.ajuste ? '✅ Nota de ' + n + ' ajustada' : '✅ ' + n + ' voltou à média dos votos');
  } catch (e) { toast('⚠️ Não consegui ajustar a nota: ' + (e.message || e), '#e63c41'); await JG.carregarNiveis(); }
  atualizaNota(n);
};
JG.ACTS.estrela = async (d, b) => {
  const n = d.n, v = meuNivel(n) === +d.v ? 0 : +d.v, s = b.closest('.jg-stars');
  pinta(s, v);
  const gravou = JG.definirNivel(n, v);
  if (JG.ui.tela === 'sorteio' && JG.sort.res) { JG.sort.res = null; redesenhar(); }
  const c = $('nivCont'); if (c) c.textContent = contagem();
  const ok = await gravou;
  document.querySelectorAll('#jgSheet .jg-niv-media').forEach(e => { if (e.dataset.n === n) e.innerHTML = resumoVoto(n); });
  if (c && c.isConnected) c.textContent = contagem();
  if (!ok) { await JG.carregarNiveis(); redesenhar(); }
};

/* ── na ficha do jogador ── */
const nivelFicha = () => JG.cad.estrelas !== undefined ? JG.cad.estrelas : nivelDe(JG.cad.nome);
JG.blocoNivelFicha = () => {
  const rot = '<label class="jg-lb">Nível do jogador (estrelas)</label>';
  if (!JG.niveis) return rot + '<div class="jg-dica">Não consegui carregar as estrelas agora. Feche e abra a ficha de novo.</div>';
  if (!emVotacao()) return rot + estrelas(JG.cad.nome || '', nivelFicha(), 'fichaEstrela') + '<div class="jg-dica">Usado no sorteio dos times e visível só para administradores. Toque de novo na mesma estrela para limpar.</div>';
  const n = JG.cad.nome;
  if (!n || !JG.roster().includes(n)) return rot + '<div class="jg-dica">Critério: votação dos administradores. Salve o cadastro para poder votar.</div>';
  return rot + '<div class="jg-dica">Critério: votação dos administradores. O seu voto (salva na hora):</div>' + estrelas(n, meuNivel(n), 'estrela') + '<div>' + linhaVoto(n) + '</div>' + selAjuste(n);
};
JG.ACTS.fichaEstrela = (d, b) => { const v = nivelFicha() === +d.v ? 0 : +d.v; JG.cad.estrelas = v; pinta(b.closest('.jg-stars'), v); };
JG.salvarNivelFicha = nome => { const v = JG.cad.estrelas; if (!emVotacao() && v !== undefined && v !== nivelDe(nome)) JG.definirNivel(nome, v); };

/* ── IEG: o mesmo índice do dashboard, com todos os anos ── */
function mapaIEG(){
  const m = {};
  try { const a = aggData(rawData); a.forEach(p => { m[p.nome] = calcIEG(p, a); }); } catch (e) { console.warn('IEG', e); }
  return m;
}

/* ── tela com todos os níveis ── */
const contagem = () => {
  const t = JG.roster();
  return emVotacao() ? 'você votou em ' + t.filter(meuNivel).length + ' de ' + t.length : t.filter(nivelDe).length + ' de ' + t.length + ' com estrelas';
};
/* jogos por atleta e último ano com um grupo completo, para filtrar quem está ativo */
function jogosPorAtleta(){
  const tot = {}, porAno = {};
  try { rawData.forEach(r => { if (!(r.pj > 0)) return; tot[r.nome] = (tot[r.nome] || 0) + r.pj; (porAno[r.ano] = porAno[r.ano] || new Set()).add(r.nome); }); } catch (e) {}
  const ano = Object.keys(porAno).map(Number).sort((a, b) => b - a).find(a => porAno[a].size >= 14);
  return {tot, ano, ativos: ano ? porAno[ano] : new Set()};
}
JG.ACTS.niveis = exigeAdmin(async () => {
  if (!(await JG.carregarNiveis())) { toast('Não consegui carregar as estrelas. Verifique a conexão.', '#e63c41'); return; }
  JG.nivFiltro = 'todos'; ir('niveis');
});
JG.ACTS.nivFiltro = d => { JG.nivFiltro = d.f; desenhar(); };
JG.CHG.nivCrit = async v => {
  if (!confirm(v === 'votacao' ? 'Passar para a votação dos administradores? As estrelas passam a ser a média dos votos. Quem não tiver voto mantém a nota manual.' : 'Voltar ao critério manual? As estrelas passam a ser as notas manuais. Os votos ficam guardados.')) { redesenhar(); return; }
  try { await JG.sbRpc('nivel_criterio_definir', {criterio: v}); toast('✅ Critério salvo: ' + (v === 'votacao' ? 'votação dos administradores' : 'manual')); }
  catch (e) { toast('⚠️ Não consegui mudar o critério: ' + (e.message || e), '#e63c41'); }
  await JG.carregarNiveis(); JG.nivFiltro = 'todos'; redesenhar();
};
SC.niveis = () => {
  const vot = emVotacao(), todos = JG.roster(), J = jogosPorAtleta(), sem = todos.filter(n => !meuNivel(n)), ativos = todos.filter(n => J.ativos.has(n));
  const semId = todos.filter(n => !faixaDe(n)), lista = JG.nivFiltro === 'sem' ? sem : JG.nivFiltro === 'semid' ? semId : JG.nivFiltro === 'ativos' ? ativos : todos, ieg = mapaIEG();
  const chip = (k, t) => '<button class="jg-fl' + (JG.nivFiltro === k ? ' on' : '') + '" data-jg="nivFiltro" data-f="' + k + '">' + t + '</button>';
  let h = cab('Níveis dos jogadores', '<span class="jg-dica" id="nivCont">' + contagem() + '</span>') + '<div class="jg-sh-b">';
  if (naNuvem()) {
    h += '<label class="jg-lb">Critério das estrelas</label>';
    if (JG.eu && JG.eu.master) h += '<div class="jg-seg">' + [['manual', '✍️ Manual'], ['votacao', '🗳️ Votação dos administradores']].map(o => '<label><input type="radio" name="nivCrit" value="' + o[0] + '" data-jgch="nivCrit"' + ((o[0] === 'votacao') === vot ? ' checked' : '') + '><span>' + o[1] + '</span></label>').join('') + '</div>';
    else h += '<div class="jg-dica"><b>' + (vot ? 'Votação dos administradores' : 'Manual') + '</b>, definido pelo administrador master.</div>';
  }
  h += '<div class="jg-dica" style="margin:.4rem 0">' + (vot
    ? JG.nivInfo.votantes + ' de ' + JG.nivInfo.admins + ' administradores já votaram. Toque nas estrelas para dar o seu voto e toque de novo para retirar. A nota do jogador é a média dos votos, de meia em meia estrela. Se ela ficar inadequada, o administrador master pode ajustar, e o ajuste vale até ele voltar à média. O voto de cada um é secreto.'
    : 'Toque nas estrelas: salva na hora. Visível só para administradores.') + '</div>';
  h += '<input type="search" class="jg-in" placeholder="Buscar jogador…" data-jgin="buscaJ" autocomplete="off">';
  h += '<div class="jg-fls">' + chip('todos', 'Todos') + chip('sem', (vot ? 'Sem meu voto' : 'Sem estrelas') + ' <b>' + sem.length + '</b>') + chip('semid', 'Sem idade <b>' + semId.length + '</b>') + (J.ano ? chip('ativos', 'Jogaram em ' + J.ano + ' <b>' + ativos.length + '</b>') : '') + '</div>';
  h += lista.map(n => '<div class="jg-lj jg-niv" data-nome="' + esc(norm(n)) + '"><span class="jg-niv-n"><b>' + esc(n) + '</b><span class="jg-dica">' + esc(JG.posDe(n)) + ' · IEG ' + (ieg[n] != null ? ieg[n] : 'sem histórico') + (J.tot[n] ? ' · ' + J.tot[n] + (J.tot[n] === 1 ? ' jogo' : ' jogos') : '') + '</span><label class="jg-idade">Idade <select data-jgch="idade" data-n="' + esc(n) + '" aria-label="Faixa de idade de ' + esc(n) + '">' + opFaixa(faixaDe(n), 'Não informada') + '</select></label>' + (vot ? linhaVoto(n) + selAjuste(n) : '') + '</span>' + (vot ? '<span class="jg-voto"><small>seu voto</small>' + estrelas(n, meuNivel(n), 'estrela') + '</span>' : estrelas(n, meuNivel(n), 'estrela')) + '</div>').join('') || '<div class="jg-dica">Nenhum jogador neste filtro.</div>';
  return h + '</div>' + rod('<button class="jg-btn" data-jg="voltar">Fechar</button>');
};

/* ══ sorteio ══ */
const ORDEM = ['GOL', 'ZAG', 'ALA', 'MEI', 'ATA', '—'];
const posSorteio = n => { const p = String(JG.posDe(n)).toUpperCase(); return ORDEM.includes(p) ? p : '—'; };
const embaralha = a => { for (let i = a.length - 1; i > 0; i--) { const j = Math.floor(Math.random() * (i + 1)); [a[i], a[j]] = [a[j], a[i]]; } return a; };
const chave = times => times.map(t => t.slice().sort().join(',')).sort().join('|');
const perms = n => n < 2 ? [[0]] : perms(n - 1).flatMap(p => Array.from({length: n}, (_, i) => p.slice(0, i).concat(n - 1, p.slice(i))));

/* equilíbrio: 1) posições repartidas, 2) defesa e ataque repartidos, 3) soma dos níveis, 4) faixas de idade da linha */
function medir(T, unid){
  const cont = T.map(t => { const c = {}; t.forEach(j => { c[j.pos] = (c[j.pos] || 0) + 1; }); return c; });
  const faixa = v => Math.max(...v) - Math.min(...v);
  let p1 = 0; ['GOL', 'ZAG', 'ALA', 'MEI', 'ATA'].forEach(p => { p1 += Math.max(0, faixa(cont.map(c => c[p] || 0)) - 1); });
  const p2 = Math.max(0, faixa(cont.map(c => (c.ZAG || 0) + (c.ALA || 0))) - 1) + Math.max(0, faixa(cont.map(c => (c.MEI || 0) + (c.ATA || 0))) - 1);
  const conta = T.map(t => t.filter(j => !j.semSoma));
  const soma = conta.map(t => t.reduce((s, j) => s + j.niv, 0));
  const iguais = conta.every(t => t.length === conta[0].length);
  const total = conta.reduce((s, t) => s + t.length, 0);
  const dif = iguais ? faixa(soma) : faixa(soma.map((s, i) => s / (conta[i].length || 1))) * total / T.length;
  // quem não tem idade informada fica fora da conta de idade (vale zero no desempate)
  const comId = T.map(t => t.filter(j => j.id != null)), todosId = comId.flat();
  let exc = 0, pts = 0;
  if (todosId.length) {
    FAIXAS.forEach((_, k) => { exc += Math.max(0, faixa(comId.map(t => t.filter(j => j.id === k).length)) - 1); });
    const meio = todosId.reduce((s, j) => s + j.id, 0) / todosId.length;
    pts = faixa(comId.map(t => t.reduce((s, j) => s + j.id - meio, 0)));   // desempate: peso das faixas parecido
  }
  return {p1, p2, dif, exc, pts, c: p1 * 1e8 + p2 * 1e5 + dif / unid * 10 + exc * 3 + pts};
}
/* formas de repartir os goleiros (um por time); com linha desigual, o goleiro vai para o time menor */
function postos(gols, tam){
  const vistos = new Set(), out = [];
  perms(tam.length).forEach(p => {
    const a = new Array(tam.length).fill(null);
    gols.forEach((g, i) => { a[p[i]] = g; });
    const k = a.map(g => g ? g.n : '').join('|');
    if (!vistos.has(k)) { vistos.add(k); out.push(a); }
  });
  const bons = out.filter(a => a.every((g, i) => !g || a.every((h, j) => h || tam[i] <= tam[j])));
  return bons.length ? bons : out;
}
/* jogs = linha; gols = goleiros (no máximo um por time). times/k guardam só a linha, para comparar com o histórico */
function candidatos(jogs, gols, nt, unid){
  const achados = new Map(), n = jogs.length;
  const guarda = (L, a) => {
    const times = L.map(t => t.map(j => j.n)), k = chave(times), m = medir(L.map((t, i) => a[i] ? [a[i], ...t] : t), unid), ja = achados.get(k);
    if (!ja || m.c < ja.m.c - 1e-9 || (m.c <= ja.m.c + 1e-9 && Math.random() < 0.5)) achados.set(k, {k, times, gk: a.map(g => g ? g.n : ''), m});
  };
  if (nt === 2 && n <= 18) {                       // dois times: confere todas as divisões possíveis
    const meta = Math.floor(n / 2), A = [], B = [], opc = postos(gols, [meta, n - meta]);
    const anda = i => {
      if (i === n) { opc.forEach(a => guarda([A, B], a)); return; }
      if (A.length < meta) { A.push(jogs[i]); anda(i + 1); A.pop(); }
      if (B.length < n - meta && !(n % 2 === 0 && i === 0)) { B.push(jogs[i]); anda(i + 1); B.pop(); }
    };
    anda(0);
  } else {                                          // três ou quatro times: muitas tentativas melhoradas por trocas
    const base = Math.floor(n / nt), resto = n % nt;
    for (let r = 0; r < 600; r++) {
      const ordem = embaralha(ORDEM.slice());
      const fila = embaralha(jogs.slice()).sort((a, b) => ordem.indexOf(a.pos) - ordem.indexOf(b.pos));
      const tam = embaralha(Array.from({length: nt}, (_, i) => base + (i < resto ? 1 : 0))), T = tam.map(() => []);
      let i = 0;
      fila.forEach(j => { while (T[i].length >= tam[i]) i = (i + 1) % nt; T[i].push(j); i = (i + 1) % nt; });
      const a = embaralha(postos(gols, tam))[0];
      const F = T.map((t, x) => a[x] ? [a[x], ...t] : t), ini = a.map(g => g ? 1 : 0);
      let m = medir(F, unid), mudou = true;
      while (mudou) {
        mudou = false;
        for (let p = 0; p < nt; p++) for (let q = p + 1; q < nt; q++) for (let x = ini[p]; x < F[p].length; x++) for (let y = ini[q]; y < F[q].length; y++) {
          const u = F[p][x], v = F[q][y]; F[p][x] = v; F[q][y] = u;
          const m2 = medir(F, unid);
          if (m2.c < m.c - 1e-9) { m = m2; mudou = true; } else { F[p][x] = u; F[q][y] = v; }
        }
      }
      guarda(F.map((t, x) => t.slice(ini[x])), a);
    }
  }
  return [...achados.values()];
}
/* quantos jogadores (presentes nas duas divisões) mudaram de time */
function mudancas(novo, velho){
  const nt = Math.max(novo.length, velho.length), onde = new Map();
  velho.forEach((t, i) => (t || []).forEach(n => onde.set(n, i)));
  let comuns = 0;
  const M = Array.from({length: nt}, (_, i) => { const l = new Array(nt).fill(0); (novo[i] || []).forEach(n => { if (onde.has(n)) { l[onde.get(n)]++; comuns++; } }); return l; });
  const melhor = Math.max(...perms(nt).map(p => p.reduce((s, j, i) => s + M[i][j], 0)));
  return {comuns, movidos: comuns - melhor};
}
/* hist: divisões já usadas, da mais recente para a mais antiga: [{times, peso}] */
function sortear(jogs, gols, nt, crit, hist, anterior, vistos){
  const todos = candidatos(jogs, gols, nt, crit === 'ieg' ? 8 : 0.5), n = jogs.length;
  const pos = todos.reduce((a, b) => (b.m.p1 - a.m.p1 || b.m.p2 - a.m.p2) < 0 ? b : a).m;
  const base = todos.filter(x => x.m.p1 === pos.p1 && x.m.p2 === pos.p2), minDif = Math.min(...base.map(x => x.m.dif));
  const media = jogs.concat(gols).reduce((s, j) => s + (j.semSoma ? 0 : j.niv), 0) / nt;
  // com meia estrela em jogo, a folga cai para meia: não aceita 1,5 quando dá para ficar em 0,5
  const folga = crit === 'ieg' ? Math.max(8, media * 0.02) : jogs.concat(gols).some(j => !j.semSoma && j.niv % 1) ? 0.5 : 1;
  // entre os times equivalentes no nível, decide a idade: cada faixa repartida e peso das faixas parecido.
  // pts = folga no peso das faixas; extra = quantas unidades a mais de desequilíbrio por faixa se aceita
  const porIdade = (L, pts, extra) => {
    if (!L.length) return L;
    const v = Math.min(...L.map(x => x.m.exc)), i = Math.min(...L.filter(x => x.m.exc === v).map(x => x.m.pts));
    return L.filter(x => x.m.exc <= v + extra && x.m.pts <= i + pts + 1e-9);
  };
  const nivel = f => base.filter(x => x.m.dif <= minDif + folga * f + 1e-9);
  const minMov = n >= 8 ? 4 : 2;
  const difereDoUltimo = x => !anterior || (() => { const d = mudancas(x.times, anterior); return d.comuns < n * 0.6 || d.movidos >= minMov; })();
  const inedito = x => !vistos.has(x.k) && difereDoUltimo(x) && !hist.some(h => { const d = mudancas(x.times, h.times); return d.comuns >= n * 0.8 && d.movidos < 2; });
  // o nível só se alarga quando não há divisão inédita nele, com ou sem idade
  const f = nivel(1).some(inedito) ? 1 : nivel(3).some(inedito) ? 3 : 0;
  let pool = [], repetiu = false;
  for (const [pts, extra] of [[0, 0], [1, 0], [Infinity, 0], [Infinity, 1]]) { if (!f) break; pool = porIdade(nivel(f), pts, extra).filter(inedito); if (pool.length) break; }
  // esgotadas as inéditas com idade equilibrada, repete uma divisão antiga (diferente da última)
  if (!pool.length) { pool = porIdade(nivel(f || 1), Infinity, 0).filter(difereDoUltimo); repetiu = true; }
  if (!pool.length) { pool = porIdade(nivel(f || 1), Infinity, 1).filter(difereDoUltimo); repetiu = true; }
  if (!pool.length) { pool = porIdade(nivel(f || 1), Infinity, 0); repetiu = true; }
  const par = {};
  hist.forEach(h => h.times.forEach(t => { for (let i = 0; i < t.length; i++) for (let j = i + 1; j < t.length; j++) { const k = [t[i], t[j]].sort().join('\u0001'); par[k] = (par[k] || 0) + h.peso; } }));
  const rep = x => x.times.reduce((s, t) => { for (let i = 0; i < t.length; i++) for (let j = i + 1; j < t.length; j++) s += par[[t[i], t[j]].sort().join('\u0001')] || 0; return s; }, 0);
  const rank = pool.map(x => ({x, r: rep(x) + Math.random() * 0.5})).sort((a, b) => a.r - b.r);
  const escolha = rank[Math.floor(Math.random() * Math.min(rank.length, Math.max(6, Math.ceil(rank.length * 0.1))))].x;
  const ordem = embaralha(escolha.times.map((_, i) => i));
  return {k: escolha.k, times: ordem.map(i => (escolha.gk[i] ? [escolha.gk[i]] : []).concat(escolha.times[i])), gk: ordem.map(i => escolha.gk[i]), repetiu};
}
JG.sorteioTimes = sortear;

/* divisões que já foram usadas: partidas lançadas e sorteios aplicados neste aparelho */
function historico(){
  const out = [], f = JG.form;
  const junta = (lista, peso, vistas) => { const t = lista.filter(x => x && x.length); if (t.length < 2) return; const k = chave(t); if (vistas.has(k)) return; vistas.add(k); out.push({times: t, peso}); };
  if (f) junta(LET.map(l => f.times[l]), 1.5, new Set());
  lsLer(LS.hist, []).slice(0, 8).forEach((h, i) => junta(h.times, 1 / (1 + i * 0.4), new Set()));
  JG.dados.dias.slice().sort((a, b) => a.data < b.data ? 1 : -1).slice(0, 12).forEach((d, i) => {
    const vistas = new Set(), peso = 1 / (1 + i * 0.35);
    if (d.times) junta(Object.values(d.times), peso, vistas);
    (d.partidas || []).forEach(p => junta([p.A, p.B], peso, vistas));
  });
  return out;
}
const nivelDoJogo = (linha, crit, gols) => {
  const comIdade = (n, o) => { o.id = !JG.sort.idade || o.gol || !faixaDe(n) ? null : faixaDe(n) - 1; return o; };
  const ieg = crit === 'ieg' ? mapaIEG() : {};
  const valor = n => JG.ehConvidado(n) ? null : crit === 'ieg' ? (ieg[n] != null ? ieg[n] : null) : (nivelDe(n) || null);
  const com = linha.map(valor).filter(v => v != null).sort((a, b) => a - b);
  const neutro = crit === 'ieg' ? (com.length ? com[Math.floor(com.length / 2)] : 30) : 3;
  return n => {
    const gol = gols.includes(n);
    if (gol && crit === 'ieg') return comIdade(n, {n, gol, pos: 'GOL', niv: 0, semSoma: true});   // IEG pesa gols e assistências: não mede goleiro
    const v = valor(n); return comIdade(n, {n, gol, pos: gol ? 'GOL' : posSorteio(n), niv: v != null ? v : neutro, sem: v == null});
  };
};
/* goleiros do sorteio: um campo por time. Quem é GOL no cadastro e chegou entra sozinho; a escolha manual prevalece */
function goleiros(){
  const s = JG.sort, reg = s.lista.filter(n => s.golLista ? s.golLista.has(n) : JG.posDe(n) === 'GOL');
  const usados = new Set(s.gol.slice(0, s.nt).filter((n, i) => n && s.golMan[i]));
  for (let i = 0; i < s.nt; i++) {
    if (s.golMan[i]) continue;
    s.gol[i] = reg.find(n => !usados.has(n)) || '';
    if (s.gol[i]) usados.add(s.gol[i]);
  }
  return s.gol.slice(0, s.nt);
}
const assina = (linha, gols) => linha.slice().sort().join('|') + '#' + gols.join('|');

JG.ACTS.sortear = exigeAdmin(async () => {
  const f = JG.form;
  await JG.carregarNiveis();
  const salvo = lsLer(LS.cheg, null), cfg = lsLer(LS.cfg, {});
  const lista = salvo && salvo.data === f.data && salvo.lista.length ? salvo.lista.slice() : (f.chegaram || []).slice();
  const mesmo = salvo && salvo.data === f.data;
  JG.sort = {lista, gol: mesmo && salvo.gol ? salvo.gol.slice() : [], golMan: mesmo && salvo.golMan ? salvo.golMan.slice() : [], crit: cfg.crit === 'ieg' ? 'ieg' : 'estrelas', por: +cfg.por || 7, idade: cfg.idade !== false, nt: f.nt, res: null, sel: null, vistos: new Set(), dia: !f.torneio, excl: new Set()};
  if (JG.sort.dia) JG.chegada.iniciar(f);
  ir('sorteio');
});
const guardaCfg = () => lsGravar(LS.cfg, {crit: JG.sort.crit, por: JG.sort.por, idade: JG.sort.idade});
JG.CHG.srtIdade = (v, el) => { JG.sort.idade = el.checked; JG.sort.res = null; guardaCfg(); redesenhar(); };
JG.CHG.srtCrit = v => { JG.sort.crit = v; JG.sort.res = null; guardaCfg(); redesenhar(); };
JG.CHG.srtNt = v => { JG.sort.nt = +v; JG.sort.res = null; redesenhar(); };
JG.CHG.srtPor = v => { JG.sort.por = +v; JG.sort.res = null; guardaCfg(); redesenhar(); };
JG.CHG.srtGol = (v, el) => { const s = JG.sort, i = +el.dataset.i; s.gol[i] = v; s.golMan[i] = true; s.res = null; s.sel = null; redesenhar(); };
JG.ACTS.srtMarcar = () => JG.sort.dia ? JG.ACTS.chegAbrir() : ir('pick', {alvo: 'chegada', tit: 'Quem chegou (toque na ordem)'});
/* no dia normal a ordem é a da lista de chegada: subir muda a lista; tirar vale só para o sorteio */
JG.ACTS.srtSobe = d => {
  const s = JG.sort;
  if (s.dia) return JG.ACTS.chegSobe(d);
  const L = s.lista, i = L.indexOf(d.n); if (i > 0) [L[i - 1], L[i]] = [L[i], L[i - 1]]; redesenhar();
};
JG.ACTS.srtTira = d => { const s = JG.sort, L = s.lista, i = L.indexOf(d.n); if (s.dia) s.excl.add(d.n); else if (i >= 0) L.splice(i, 1); redesenhar(); };
JG.ACTS.srtVolta = d => { JG.sort.excl.delete(d.n); redesenhar(); };
const sincroniza = () => {
  const s = JG.sort; if (!s.dia) return;
  const L = JG.form.chegada;
  s.lista = L.map(e => e.n).filter(n => !s.excl.has(n)); s.golLista = new Set(L.filter(e => e.g).map(e => e.n));
};
const deLinha = gk => { const s = JG.sort; return s.lista.filter(n => !gk.includes(n) && !(s.golLista && s.golLista.has(n))); };

/* no dia normal, a 1ª partida dá prioridade aos adimplentes; o 3º e o 4º times entram na ordem de chegada, sem sorteio */
const anoJogo = () => +String(JG.form.data).slice(0, 4);
const ordemSorteio = gk => { const s = JG.sort, l = deLinha(gk); return s.dia ? JG.chegada.prioridade(l, anoJogo(), 2 * s.por) : l; };
const soPrimeira = () => JG.sort.dia && JG.sort.nt > 2;
const marca = (nomes, gols) => assina(nomes, gols) + (soPrimeira() ? '/' + nomes.slice(2 * JG.sort.por).join('|') : '');
const rotIdade = n => faixaDe(n) ? ' · ' + rotFaixa(n) : '';
const rotNivel = (j, crit) => j.semSoma ? 'fora da soma' : j.sem ? 'sem ' + (crit === 'ieg' ? 'histórico' : 'estrelas') : crit === 'ieg' ? 'IEG ' + j.niv : estrelasFixas(j.niv);
const estrelasSorteio = n => emVotacao() ? '<span class="jg-nv">' + (nivelDe(n) ? estrelasFixas(nivelDe(n)) : 'sem estrelas') + '</span>' : estrelas(n, nivelDe(n), 'estrela');
function blocoResultado(){
  const s = JG.sort, f = JG.form, R = s.res, gk = R.gk.filter(Boolean), nivel = nivelDoJogo(R.times.flat().filter(n => !gk.includes(n)), s.crit, gk);
  const T = R.times.map(t => t.map(nivel).sort((a, b) => ORDEM.indexOf(a.pos) - ORDEM.indexOf(b.pos) || b.niv - a.niv));
  const conta = T.map(t => t.filter(j => !j.semSoma));
  const soma = conta.map(t => t.reduce((a, j) => a + j.niv, 0)), media = conta.map((t, i) => t.length ? soma[i] / t.length : 0);
  const extra = s.dia && T.length > 2, so = l => extra ? l.slice(0, 2) : l;
  const num = v => v.toFixed(1).replace('.', ',');
  const iguais = so(conta).every(t => t.length === conta[0].length);
  const dif = iguais ? Math.max(...so(soma)) - Math.min(...so(soma)) : Math.max(...so(media)) - Math.min(...so(media));
  const unid = s.crit === 'ieg' ? (dif === 1 ? ' ponto de IEG' : ' pontos de IEG') : (dif > 0 && dif < 2 ? ' estrela' : ' estrelas');
  const semGol = R.gk.some(g => !g);
  const linhaT = T.map(t => t.filter(j => !j.gol)), idades = linhaT.map(t => t.filter(j => j.id != null));
  const usaId = s.idade && idades.some(t => t.length);
  const porFaixa = FAIXAS.map((x, k) => idades.map(t => t.filter(j => j.id === k).length));
  const txtId = !usaId ? '' : porFaixa.every(l => Math.max(...so(l)) - Math.min(...so(l)) <= 1) ? ' Faixas de idade repartidas.' : ' Não deu para repartir todas as faixas de idade por igual.';
  let h = '<div id="srtRes"><div class="jg-aviso ' + (R.repetiu || semGol ? 'warn' : 'ok') + '"><span>Diferença entre os times' + (extra ? ' da 1ª partida' : '') + ': <b>' + (iguais ? fmtN(dif) : num(dif)) + unid + (iguais ? '' : ' na média') + '</b>.' + txtId + (semGol ? ' Há time sem goleiro.' : '') + (R.repetiu ? ' Não há outra divisão equilibrada ainda não usada.' : '') + '</span></div><div class="jg-srt-times">';
  T.forEach((t, i) => {
    const l = LET[i], doTime = t.some(j => j.n === s.sel);
    h += '<div class="jg-srt-time"><div class="jg-bl-h"><b>' + esc(f.torneio ? JG.T.nomeT(f, l) : 'Time ' + l) + '</b></div><div class="jg-dica">' + (t.length - (R.gk[i] ? 1 : 0)) + ' na linha' + (R.gk[i] ? ' + goleiro' : ', sem goleiro') + ' · ' + (s.crit === 'ieg' ? 'IEG médio ' + num(media[i]) : fmtN(soma[i]) + ' estrelas') + '</div>' +
      t.map(j => '<button type="button" class="jg-srt-j' + (s.sel === j.n ? ' sel' : '') + '" data-jg="srtToca" data-n="' + esc(j.n) + '"><em>' + j.pos + '</em><span><b>' + esc(j.n) + '</b><i>' + rotNivel(j, s.crit) + '</i>' + (faixaDe(j.n) ? '<small>' + rotFaixa(j.n) + '</small>' : '') + '</span></button>').join('') +
      (s.sel && !doTime ? '<button type="button" class="jg-mini jg-srt-mv" data-jg="srtMover" data-t="' + i + '">Mover ' + esc(s.sel) + ' para cá</button>' : '') + '</div>';
  });
  h += '</div>';
  if (usaId) {
    const semId = linhaT.map((t, i) => t.length - idades[i].length);
    const tr = (rot, l) => '<tr><td>' + rot + '</td>' + l.map(v => '<td>' + v + '</td>').join('') + '</tr>';
    h += '<table class="jg-cls jg-fxt" style="margin-top:.5rem!important;font-size:.76rem;border-collapse:collapse"><tr><th>Idade (linha)</th>' + T.map((t, i) => '<th>' + esc(f.torneio ? JG.T.nomeT(f, LET[i]) : 'Time ' + LET[i]) + '</th>').join('') + '</tr>' +
      FAIXAS.map((x, k) => tr(x, porFaixa[k])).join('') + (semId.some(Boolean) ? tr('Sem idade', semId) : '') + '</table>';
  }
  return h + (extra ? '<div class="jg-dica" style="margin-top:.4rem">Só a 1ª partida (times A e B) é sorteada. Os demais times entram por ordem de chegada.</div>' : '') + '<div class="jg-dica" style="margin-top:.4rem">Ajuste: toque em um jogador e depois em outro de outro time para trocar os dois. No mesmo time, toque no goleiro e em um jogador de linha para trocar quem vai para o gol.</div></div>';
}
SC.sorteio = () => {
  const s = JG.sort, f = JG.form; sincroniza();
  const gols = goleiros(), gk = gols.filter(Boolean), linha = ordemSorteio(gk);
  const cap = s.nt * s.por, dentro = linha.slice(0, cap), fora = linha.slice(cap), jogo1 = soPrimeira() ? dentro.slice(0, 2 * s.por) : dentro;
  const ano = anoJogo(), chegada = s.dia ? JG.chegada.linha(f.chegada).map(e => e.n) : [], posCheg = n => chegada.indexOf(n) + 1;
  lsGravar(LS.cheg, {data: f.data, lista: s.lista, gol: s.gol, golMan: s.golMan});
  if (s.res && s.res.base !== marca(dentro, gols)) { s.res = null; s.sel = null; }
  const ieg = s.crit === 'ieg' ? mapaIEG() : {};
  const porque = (n, i) => { const m = s.dia ? JG.chegada.motivo(n, ano) : ''; if (!m) return ''; return '<span class="jg-chg-s ' + (m === 'convidado' ? 'conv' : 'pend') + '">' + m + (i < 2 * s.por ? ': completa a 1ª partida' : posCheg(n) <= 2 * s.por ? ': cede a vez a adimplente' : '') + '</span>'; };
  const lin = (n, i) => '<div class="jg-srt-l' + (i >= cap ? ' fora' : '') + '"><span class="jg-ord">' + (s.dia ? posCheg(n) : i + 1) + '</span><span class="jg-niv-n"><b>' + esc(n) + '</b>' + porque(n, i) + '<span class="jg-dica">' + esc(posSorteio(n)) + rotIdade(n) + (s.crit === 'ieg' ? ' · IEG ' + (ieg[n] != null ? ieg[n] : 'sem histórico') : '') + '</span>' +
    (s.crit === 'estrelas' && JG.niveis && !JG.ehConvidado(n) ? estrelasSorteio(n) : '') + '</span>' +
    '<button type="button" class="jg-ic" data-jg="srtSobe" data-n="' + esc(n) + '" aria-label="Subir na ordem de chegada"' + ((s.dia ? posCheg(n) > 1 : i) ? '' : ' disabled') + '>▲</button><button type="button" class="jg-ic" data-jg="srtTira" data-n="' + esc(n) + '" aria-label="Tirar da lista">✕</button></div>';
  const opc = (de, ate, at) => Array.from({length: ate - de + 1}, (_, i) => '<option' + (de + i === at ? ' selected' : '') + '>' + (de + i) + '</option>').join('');
  const campoGol = (atual, i) => {
    const outros = gols.filter((n, k) => n && k !== i), livres = l => l.filter(n => !outros.includes(n));
    const roster = JG.roster(), cad = livres(roster.filter(n => JG.posDe(n) === 'GOL')), veio = livres(s.lista.filter(n => JG.posDe(n) !== 'GOL')), resto = livres(roster.filter(n => JG.posDe(n) !== 'GOL' && !s.lista.includes(n)));
    if (atual && !cad.includes(atual) && !veio.includes(atual) && !resto.includes(atual)) veio.unshift(atual);
    const grupo = (rot, l) => l.length ? '<optgroup label="' + rot + '">' + l.map(n => '<option value="' + esc(n) + '"' + (n === atual ? ' selected' : '') + '>' + esc(n) + '</option>').join('') + '</optgroup>' : '';
    return '<div class="jg-srt-g"><label class="jg-lb">Goleiro ' + (i + 1) + '<select class="jg-in" data-jgch="srtGol" data-i="' + i + '"><option value="">Sem goleiro</option>' + grupo('Goleiros cadastrados', cad) + grupo('Quem chegou', veio) + grupo('Outros jogadores', resto) + '</select></label>' +
      (atual && s.crit === 'estrelas' && JG.niveis && !JG.ehConvidado(atual) ? estrelasSorteio(atual) : '') + '</div>';
  };
  let h = cab('Sortear times', '<span class="jg-dica">' + linha.length + ' de linha, ' + gk.length + (gk.length === 1 ? ' goleiro' : ' goleiros') + '</span>') + '<div class="jg-sh-b">';
  h += '<label class="jg-lb">Nivelar por</label><div class="jg-seg">' + [['estrelas', '⭐ Estrelas'], ['ieg', '📊 IEG']].map(o => '<label><input type="radio" name="srtCrit" value="' + o[0] + '" data-jgch="srtCrit"' + (s.crit === o[0] ? ' checked' : '') + '><span>' + o[1] + '</span></label>').join('') + '</div>';
  if (s.crit === 'estrelas' && emVotacao()) h += '<div class="jg-dica" style="margin:.35rem 0">Estrelas pela votação dos administradores (média ou ajuste do master).</div>';
  const semIdade = jogo1.filter(n => !faixaDe(n)).length;
  h += '<label class="jg-chk"><input type="checkbox" data-jgch="srtIdade"' + (s.idade ? ' checked' : '') + '> Equilibrar a idade dos times</label>';
  if (s.idade && jogo1.length && semIdade) h += '<div class="jg-dica">' + (semIdade === jogo1.length ? 'Nenhum jogador de linha com idade informada: a idade não entra neste sorteio. Preencha em Níveis dos jogadores ou na ficha.' : semIdade + ' de ' + jogo1.length + ' de linha sem idade informada: ficam fora da conta de idade.') + '</div>';
  h += '<div class="jg-srt-cfg"><label class="jg-lb">Times<select class="jg-in" data-jgch="srtNt">' + opc(2, 4, s.nt) + '</select></label><label class="jg-lb">Na linha, por time<select class="jg-in" data-jgch="srtPor">' + opc(4, 11, s.por) + '</select></label></div>';
  h += '<div class="jg-bl"><div class="jg-bl-h"><b>🧤 Goleiros</b><span class="jg-dica">1 por time, fora dos ' + cap + '</span></div>' + gols.map(campoGol).join('') + '<div class="jg-dica">' + (s.crit === 'ieg' ? 'No IEG, o goleiro fica fora da soma.' : 'As estrelas do goleiro contam na soma do time.') + ' Quem é GOL no cadastro entra sozinho; se faltar, escolha quem vai para o gol.</div></div>';
  h += '<div class="jg-bl"><div class="jg-bl-h"><b>' + (s.dia ? 'Linha para o sorteio' : 'Linha, na ordem de chegada') + '</b><span class="jg-dica">' + (s.dia ? 'adimplentes primeiro' : 'entram os ' + cap + ' primeiros') + '</span></div>' + (s.dia ? '<div class="jg-dica" style="margin-bottom:.4rem">1ª partida: adimplentes, por ordem de chegada. Se faltar gente, completam inadimplentes e convidados que chegaram antes. O número é a posição na chegada.</div>' : '') + '<button type="button" class="jg-btn jg-grande" data-jg="srtMarcar">' + (s.dia ? '📋 Abrir a lista de chegada' : '＋ Marcar quem chegou (na ordem)') + '</button>';
  const trecho = (rot, de, ate) => dentro.length > de ? '<div class="jg-gr">' + rot + '</div>' + dentro.slice(de, ate).map((n, i) => lin(n, i + de)).join('') : '';
  h += (s.dia ? trecho('1ª partida', 0, 2 * s.por) + trecho('3º time, por ordem de chegada', 2 * s.por, 3 * s.por) + trecho('4º time, por ordem de chegada', 3 * s.por, 4 * s.por) : dentro.map(lin).join('')) + (fora.length ? '<div class="jg-gr">Ficam de fora deste sorteio</div>' + fora.map((n, i) => lin(n, i + cap)).join('') : '');
  if (s.dia && s.excl.size) h += '<div class="jg-gr">Tirados deste sorteio (toque para voltar)</div><div class="jg-acoes">' + [...s.excl].map(n => '<button type="button" class="jg-mini" data-jg="srtVolta" data-n="' + esc(n) + '">' + esc(n) + '</button>').join('') + '</div>';
  h += '</div>';
  h += '<button type="button" class="jg-btn jg-pri jg-grande" data-jg="srtRodar">🎲 ' + (s.res ? 'Sortear de novo' : 'Sortear times') + '</button><div class="jg-erro" id="jgErro"></div>';
  if (s.res) h += blocoResultado();
  return h + '</div>' + rod('<button class="jg-btn" data-jg="voltar">Fechar</button>' + (s.res ? '<button class="jg-btn jg-pri" data-jg="srtUsar">✅ Usar estes times</button>' : ''));
};
JG.ACTS.srtRodar = () => {
  const s = JG.sort, cap = s.nt * s.por, gols = goleiros(), gk = gols.filter(Boolean), nomes = ordemSorteio(gk).slice(0, cap), er = $('jgErro');
  er.textContent = '';
  if (nomes.length < s.nt * 2) { er.textContent = 'Marque pelo menos ' + s.nt * 2 + ' jogadores de linha que chegaram.'; return; }
  if (s.crit === 'estrelas' && !JG.niveis) { er.textContent = 'Não consegui carregar as estrelas. Feche e abra o sorteio, ou use o IEG.'; return; }
  const extra = soPrimeira();
  if (extra && nomes.length < 2 * s.por + s.nt - 2) { er.textContent = 'Para ' + s.nt + ' times, a lista precisa de mais de ' + 2 * s.por + ' jogadores de linha. Sorteie 2 times.'; return; }
  const falta = [];
  if (nomes.length < cap) falta.push('Chegaram ' + nomes.length + ' de linha, menos que ' + cap + '.');
  if (gk.length < s.nt) falta.push('Há menos goleiros (' + gk.length + ') que times (' + s.nt + ').');
  if (falta.length && !s.res && !confirm(falta.join(' ') + ' Sortear assim mesmo?')) return;
  const nivel = nivelDoJogo(nomes, s.crit, gk), ult = lsLer(LS.hist, [])[0];
  const antes = s.res ? s.res.times : (ult && ult.times);
  const r = extra ? sortear(nomes.slice(0, 2 * s.por).map(nivel), gk.slice(0, 2).map(nivel), 2, s.crit, historico(), antes && antes.slice(0, 2), s.vistos)
    : sortear(nomes.map(nivel), gk.map(nivel), s.nt, s.crit, historico(), antes, s.vistos);
  if (extra) for (let i = 2; i < s.nt; i++) { const g = gk[i] || ''; r.times[i] = (g ? [g] : []).concat(nomes.slice(i * s.por, (i + 1) * s.por)); r.gk[i] = g; }
  s.vistos.add(r.k);
  s.res = {times: r.times, gk: r.gk, repetiu: r.repetiu, base: marca(nomes, gols)}; s.sel = null;
  redesenhar();
  const el = $('srtRes'); if (el) el.scrollIntoView({block: 'start', behavior: 'smooth'});
};
const moveu = () => { JG.sort.res.repetiu = false; JG.sort.sel = null; redesenhar(); };
JG.ACTS.srtToca = d => {
  const s = JG.sort, T = s.res.times, G = s.res.gk, de = n => T.findIndex(t => t.includes(n)), n = d.n, x = s.sel;
  if (!x || x === n) { s.sel = x === n ? null : n; redesenhar(); return; }
  const a = de(x), b = de(n);
  if (a === b) {
    if (G[a] === x || G[a] === n) { G[a] = G[a] === x ? n : x; moveu(); } else { s.sel = n; redesenhar(); }
    return;
  }
  const eraA = G[a] === x, eraB = G[b] === n;
  T[a][T[a].indexOf(x)] = n; T[b][T[b].indexOf(n)] = x;
  if (eraA) G[a] = n;
  if (eraB) G[b] = x;
  moveu();
};
JG.ACTS.srtMover = d => {
  const s = JG.sort, T = s.res.times, G = s.res.gk, a = T.findIndex(t => t.includes(s.sel)), b = +d.t;
  T[a].splice(T[a].indexOf(s.sel), 1); T[b].push(s.sel);
  if (G[a] === s.sel) { G[a] = ''; if (!G[b]) G[b] = s.sel; }
  moveu();
};
JG.ACTS.srtUsar = () => {
  const s = JG.sort, f = JG.form, T = s.res.times;
  if (LET.some(l => (f.times[l] || []).length) && !confirm('Substituir os times já escolhidos por estes?')) return;
  const G = s.res.gk;
  LET.forEach((l, i) => { f.times[l] = T[i] ? (G[i] ? [G[i]] : []).concat(T[i].filter(n => n !== G[i])) : []; });
  f.nt = Math.max(T.length, ...f.partidas.map(p => Math.max(LET.indexOf(p.tA || 'A'), LET.indexOf(p.tB || 'B')) + 1));
  if (f.torneio) {
    const g = f.torneio.gols = Object.assign({}, f.torneio.gols || {});
    LET.forEach((l, i) => { const gol = G[i]; if (gol) g[l] = gol; else if (g[l] && LET.some(o => o !== l && f.times[o].includes(g[l]))) delete g[l]; });
  }
  const h = lsLer(LS.hist, []).filter(x => x.data !== f.data); h.unshift({data: f.data, times: LET.slice(0, T.length).map(l => f.times[l].slice())}); lsGravar(LS.hist, h.slice(0, 15));
  voltar();
  toast('✅ Times aplicados. Para ajustar, toque em “' + (f.torneio ? 'Jogadores' : 'Selecionar') + '”.' + (f.partidas.length ? ' As partidas já lançadas não mudam.' : ''));
};
})();
</script>
</body></html>