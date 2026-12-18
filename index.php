<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>EduTech Creator Studio</title>
<link rel="icon" href="data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 24 24'%3E%3Crect width='24' height='24' rx='6' fill='%237dd3fc'/%3E%3Cpath d='M9 7l8 5-8 5z' fill='%230a0c11'/%3E%3C/svg%3E">
<link href="https://fonts.googleapis.com/css2?family=Inter:wght@400;600;800&family=JetBrains+Mono:wght@400;600&family=Montserrat:wght@400;700;800&family=Playfair+Display:wght@400;700&family=Merriweather:wght@400;700&family=Oswald:wght@400;600&family=Roboto+Mono:wght@400;600&display=swap" rel="stylesheet">
<script src="https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.min.js"></script>
<script src="https://cdn.jsdelivr.net/npm/pptxgenjs@3.12.0/dist/pptxgen.bundle.js"></script>
<script src="https://cdnjs.cloudflare.com/ajax/libs/jszip/3.10.1/jszip.min.js"></script>
<style>
*{box-sizing:border-box}
:root{--bg:#0a0c11;--panel:#11141c;--card:#161a24;--line:#252b3a;--text:#e5e9f3;--mute:#8790a6;--acc:#7dd3fc;--acc2:#a78bfa;--warn:rgba(250,204,21,.28)}
html,body{height:100%;margin:0}
body{background:var(--bg);color:var(--text);font:14px/1.5 Inter,system-ui,sans-serif;display:flex;flex-direction:column;overflow:hidden}
header{display:flex;align-items:center;gap:10px;padding:10px 16px;background:var(--panel);border-bottom:1px solid var(--line);flex-wrap:wrap}
.logo{font-weight:800;display:flex;align-items:center;gap:8px;white-space:nowrap}
.mark{display:inline-grid;place-items:center;width:28px;height:28px;border-radius:8px;background:linear-gradient(135deg,var(--acc),var(--acc2));color:#0a0c11;font-size:12px}
.ptitle{background:transparent;border:1px solid transparent;color:var(--text);font:600 15px Inter,sans-serif;padding:6px 10px;border-radius:8px;min-width:240px;flex:0 1 320px}
.ptitle:hover,.ptitle:focus{border-color:var(--line);outline:none;background:var(--card)}
.badge{font-size:12px;padding:4px 10px;border-radius:999px;background:#0c2a3a;color:var(--acc);border:1px solid #17506b;white-space:nowrap}
.sync{font-size:12px;color:var(--mute)}
.grow{flex:1}
button,.btn{font:600 13px Inter,sans-serif;border-radius:8px;padding:8px 12px;cursor:pointer;transition:.2s;border:1px solid var(--line);background:var(--card);color:var(--text);display:inline-flex;align-items:center;gap:6px}
button:hover:not(:disabled),.btn:hover{border-color:var(--acc)}
button:disabled{opacity:.4;cursor:default}
.primary{background:linear-gradient(135deg,var(--acc),var(--acc2));color:#0a0c11;border:0}
.ghost{background:transparent}
.sm{padding:5px 9px;font-size:12px}
select,input,textarea{background:#0d1017;color:var(--text);border:1px solid var(--line);border-radius:8px;font:inherit;padding:7px 9px}
select:focus,input:focus,textarea:focus{outline:none;border-color:var(--acc)}
.tog{display:flex;gap:6px;align-items:center;color:var(--mute);font-size:13px;white-space:nowrap}
main{flex:1;display:grid;grid-template-columns:minmax(360px,1fr) minmax(420px,1.1fr);min-height:0}
.panel{overflow:auto;padding:16px;min-height:0}
.left{border-right:1px solid var(--line)}
.ph{display:flex;justify-content:space-between;align-items:center;gap:10px;margin-bottom:12px;flex-wrap:wrap}
.ph h2{font-size:14px;margin:0;color:var(--mute);text-transform:uppercase;letter-spacing:.08em}
.row{display:flex;gap:8px;align-items:center;flex-wrap:wrap}
.sec{background:var(--card);border:1px solid var(--line);border-radius:12px;padding:12px;margin-bottom:12px}
.sec:focus-within{border-color:#34405a}
.sh{display:flex;gap:8px;align-items:center;margin-bottom:8px}
.sh input{flex:1;font-weight:600}
.num{width:24px;height:24px;border-radius:50%;background:#1e2433;display:grid;place-items:center;font-size:12px;color:var(--mute);flex:none}
.wc{font-size:12px;color:var(--mute);white-space:nowrap}
.del{padding:6px 9px;color:var(--mute)}
.ar{display:flex;gap:8px;align-items:center;margin-bottom:10px;flex-wrap:wrap}
.fn{font-size:12px;color:var(--mute)}
.cols{display:grid;grid-template-columns:1fr 1fr;gap:10px}
.ed label,.lab{display:block;font-size:11px;text-transform:uppercase;letter-spacing:.06em;color:var(--mute);margin:0 0 5px}
.hlwrap{position:relative}
.hlwrap textarea,.mirror,.ed textarea{display:block;width:100%;padding:9px 11px;border:1px solid transparent;font:14px/1.6 Inter,system-ui,sans-serif;white-space:pre-wrap;overflow-wrap:break-word;border-radius:8px;margin:0}
.hlwrap textarea,.ed textarea{height:130px;resize:vertical;border-color:var(--line)}
.hlwrap textarea{position:relative;z-index:1}
.mirror{position:absolute;inset:0;overflow:hidden;pointer-events:none;color:var(--text);display:none;background:#0d1017;scrollbar-width:none}
.hl .mirror{display:block}
.hl textarea{background:transparent;color:transparent;caret-color:var(--text)}
mark{background:var(--warn);color:inherit;border-radius:3px}
.empty{color:var(--mute);border:1px dashed var(--line);padding:24px;border-radius:12px;text-align:center}
.toolbar{display:flex;gap:8px;align-items:center;flex-wrap:wrap;margin-bottom:10px}
.handle{width:150px}
#vstat{font-size:13px;color:var(--acc);min-height:20px;margin-bottom:8px}
.strip{display:flex;gap:6px;overflow-x:auto;padding-bottom:8px;margin-bottom:10px}
.thumb{white-space:nowrap;font-size:12px;padding:6px 10px;background:var(--card)}
.thumb.on{border-color:var(--acc);color:var(--acc)}
.stage{margin-bottom:12px}
.sw{width:100%;max-width:860px;margin:0 auto}
.slide{position:relative;width:100%;aspect-ratio:16/9;container-type:inline-size;overflow:hidden;border-radius:12px;box-shadow:0 10px 40px #0008;font-family:Inter,sans-serif}
.slide .content{position:absolute;inset:9cqw 9cqw 13cqw}
.slide h1{font-size:7cqw;line-height:1.1;margin:0 0 4cqw;font-weight:800;letter-spacing:-.02em;color:var(--hc)}
.slide ul{margin:0;padding:0;list-style:none}
.slide li{font-size:4cqw;margin:0 0 2.2cqw;padding-left:4cqw;position:relative;line-height:1.3}
.slide li:before{content:'';position:absolute;left:0;top:1.6cqw;width:1.6cqw;height:1.6cqw;border-radius:50%;background:var(--sa)}
.cmp{display:grid;grid-template-columns:1fr 1fr;gap:3cqw}
.card{background:var(--cd,rgba(255,255,255,.06));border:1px solid rgba(255,255,255,.14);border-radius:2cqw;padding:3cqw}
.card h3{margin:0 0 2cqw;font-size:4.2cqw;color:var(--sa)}
.card p{margin:0 0 1.6cqw;font-size:3.2cqw;line-height:1.35}
.win{background:#0d1117;border-radius:2cqw;overflow:hidden;border:1px solid #30363d}
.bar{display:flex;align-items:center;gap:1.2cqw;padding:1.6cqw 2.2cqw;background:#161b22;font-size:2.4cqw;color:#8b949e}
.bar i{width:1.8cqw;height:1.8cqw;border-radius:50%;background:#f85149}
.bar i:nth-child(2){background:#d29922}.bar i:nth-child(3){background:#3fb950}
.bar span{margin-left:auto}
.code{margin:0;padding:3cqw;font:3.4cqw/1.5 'JetBrains Mono',monospace;color:#e6edf3;white-space:pre-wrap;word-break:break-word}
.code code::after{content:'▍';color:var(--sa)}
.wm{position:absolute;right:4cqw;bottom:3.5cqw;font-size:2.4cqw;opacity:.75;font-weight:600}
.t-midnight{--sa:#a5b4fc;background:radial-gradient(120% 90% at 0% 0%,#4338ca66,transparent 60%),linear-gradient(135deg,#0b1020,#1e1b4b);color:#f8fafc}
.t-midnight h1{background:linear-gradient(90deg,#c4b5fd,#67e8f9);-webkit-background-clip:text;background-clip:text;color:transparent}
.t-light{--sa:#4338ca;background:#fff;color:#0f172a}
.t-light .card{background:#f1f5f9;border-color:#e2e8f0}
.t-light .win{background:#0f172a}
.t-terminal{--sa:#4ade80;background:#020a04;color:#86efac;font-family:'JetBrains Mono',monospace}
.t-terminal h1{color:#4ade80;text-shadow:0 0 14px #4ade8066;font-family:'JetBrains Mono',monospace}
.t-terminal .win{border-color:#14532d}
.t-terminal .bar{background:#052e16}
.ed-slide{background:var(--card);border:1px solid var(--line);border-radius:12px;padding:12px;display:grid;gap:8px}
.ed-slide #stitle{font-weight:600}
.ed-slide textarea{width:100%;font:13px/1.5 Inter,sans-serif}
#codeRow{display:none}
.modal{position:fixed;inset:0;background:#000a;display:none;place-items:center;z-index:40}
.modal.on{display:grid}
.mcard{background:var(--panel);border:1px solid var(--line);border-radius:14px;padding:18px;width:min(640px,92vw);display:grid;gap:8px}
.mcard textarea{width:100%;font:13px/1.5 'JetBrains Mono',monospace}
#pres{position:fixed;inset:0;background:#000;display:none;align-items:center;justify-content:center;z-index:50}
#pres.on{display:flex}
#pStage{width:min(100vw,calc(100vh*16/9))}
#pStage .slide{border-radius:0;box-shadow:none}
#tp{display:none;position:absolute;top:0;left:0;right:0;max-height:24vh;overflow:auto;padding:16px 28px;background:rgba(0,0,0,.84);color:#f1f5f9;font-size:19px;line-height:1.5;border-bottom:1px solid #334155;white-space:pre-wrap}
#pres.tp #tp{display:block}
.pbar{position:absolute;bottom:0;left:0;right:0;display:flex;gap:8px;align-items:center;justify-content:center;padding:14px 10px 10px;background:linear-gradient(transparent,#000c);opacity:.3;transition:.2s}
.pbar:hover{opacity:1}
#pCount{margin-right:auto;margin-left:12px;color:#cbd5e1;font-size:13px}
.drow{display:flex;gap:4px;align-items:center;margin-bottom:6px;flex-wrap:wrap}
.drow input[type=number]{width:60px}
.drow input[data-f=t]{flex:1;min-width:90px}
.drow input[type=color]{width:34px;height:30px;padding:2px}
.anim li{animation:fin .6s both}
@keyframes fin{from{opacity:0;transform:translateY(1cqw)}to{opacity:1;transform:none}}
.lcard{background:var(--panel);border:1px solid var(--line);border-radius:14px;padding:18px;width:min(1100px,94vw);max-height:90vh;overflow:auto;display:grid;gap:12px;align-content:start}
.lgrid{display:grid;grid-template-columns:repeat(auto-fill,minmax(250px,1fr));gap:14px}
.lc{background:var(--card);border:1px solid var(--line);border-radius:12px;overflow:hidden;display:flex;flex-direction:column}
.lc.cur{border-color:var(--acc)}
.lc .lt{cursor:pointer;display:block;pointer-events:auto}
.lc .lt .slide{pointer-events:none;border-radius:0;box-shadow:none}
.lc .lb{padding:10px 12px;display:grid;gap:3px}
.lc .ln{font-weight:600;font-size:14px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;cursor:pointer}
.lc .lm{font-size:12px;color:var(--mute)}
.lc .la{display:flex;gap:6px;padding:0 12px 12px;flex-wrap:wrap}
.lc .cbadge{font-size:11px;color:var(--acc);margin-left:6px;font-weight:600}
.dng:hover:not(:disabled){border-color:#f85149;color:#f85149}
@media(max-width:900px){body{overflow:auto}main{grid-template-columns:1fr}.left{border-right:0}}
svg.i{width:1.1em;height:1.1em;fill:none;stroke:currentColor;stroke-width:2;stroke-linecap:round;stroke-linejoin:round;flex:none;vertical-align:-.15em}
.mark svg.i{width:15px;height:15px;fill:currentColor;stroke:none}
.slide h1,.slide li,.slide p,.slide h3{overflow-wrap:anywhere}
#studio{display:flex;flex-direction:column}
#strip{order:1}#stage{order:2}#tpane{order:3}#rib{order:4}
.rib{background:var(--card);border:1px solid var(--line);border-radius:12px;margin-bottom:12px;overflow:hidden}
.rtabs{display:flex;align-items:center;gap:2px;padding:6px 8px 0;border-bottom:1px solid var(--line);flex-wrap:wrap}
.rt{border:0;border-radius:8px 8px 0 0;background:transparent;color:var(--mute);padding:7px 14px}
.rt.on{background:var(--panel);color:var(--text);box-shadow:inset 0 -2px var(--acc)}
.rpanes{background:var(--panel)}
.rpane{display:none;padding:10px 6px;flex-wrap:wrap;align-items:stretch}
.rpane.on{display:flex}
.grp{display:flex;flex-direction:column;padding:0 12px;border-right:1px solid var(--line);margin-bottom:6px;min-width:0}
.grp:last-child{border-right:0}
.gb{display:flex;gap:6px;flex-wrap:wrap;align-items:center;flex:1;padding-bottom:6px}
.gb.col{flex-direction:column;align-items:stretch}
.gl{font-size:10px;text-transform:uppercase;letter-spacing:.08em;color:var(--mute);text-align:center;padding-top:4px;border-top:1px solid #1d2230}
.ib{flex-direction:column;gap:3px;padding:6px 8px;min-width:58px;font-size:11px;font-weight:600;justify-content:center}
.ib svg.i{width:20px;height:20px}
.rib .fn{display:flex;gap:6px;align-items:center}
.rib input[type=number]{width:64px}
.rib input[type=color]{width:34px;height:30px;padding:2px}
.dis{opacity:.4;pointer-events:none}
.xo{display:none}
.chip{display:inline-flex;gap:6px;align-items:center;padding:4px 8px;border:1px solid var(--line);border-radius:999px;font-size:12px;cursor:pointer;background:var(--card)}
.chip.on{border-color:var(--acc);color:var(--acc)}
.chip b{display:inline-grid;cursor:pointer;opacity:.7}
.chip b:hover{opacity:1;color:#f85149}
.ovf{display:flex;gap:8px;align-items:center;flex-wrap:wrap;padding:8px 10px;border-radius:8px;background:#3a2a0a;border:1px solid #6b4e12;color:#fcd34d;font-size:13px}
.deco{position:absolute;box-sizing:border-box;display:flex;align-items:center;justify-content:center;touch-action:none}
.deco .shp{position:absolute;inset:0;width:100%;height:100%;overflow:visible}
.deco .dt{position:relative;font-weight:600;text-align:center;padding:1cqw;line-height:1.2;white-space:pre-wrap;max-width:100%}
.imgbox{position:absolute;touch-action:none}
.slide.edit [contenteditable]{caret-color:#7dd3fc;cursor:text}
.slide.edit h1[contenteditable]:hover,.slide.edit ul[contenteditable]:hover,.slide.edit .card [contenteditable]:hover,.slide.edit code[contenteditable]:hover{outline:1px dashed #7dd3fc88;outline-offset:.6cqw}
.slide.edit [contenteditable]:focus{outline:1px solid #7dd3fc;outline-offset:.6cqw}
.slide.edit .deco,.slide.edit .imgbox{cursor:move}
.slide.edit .deco.k-text{outline:1px dashed #7dd3fc55}
.slide.edit .wm{pointer-events:none}
.slide.edit .deco.editing .dt{cursor:text;outline:1px solid #7dd3fc}
.deco.sel,.imgbox.sel{outline:2px solid #38bdf8}
.hd{position:absolute;width:11px;height:11px;background:#fff;border:2px solid #38bdf8;border-radius:2px;transform:translate(-50%,-50%);z-index:5;touch-action:none}
.hd[data-h=n],.hd[data-h=s]{cursor:ns-resize}.hd[data-h=e],.hd[data-h=w]{cursor:ew-resize}
.hd[data-h=nw],.hd[data-h=se]{cursor:nwse-resize}.hd[data-h=ne],.hd[data-h=sw]{cursor:nesw-resize}
.hd.rot{border-radius:50%;background:#38bdf8;cursor:grab}
.gd{position:absolute;background:#f472b6;z-index:6;pointer-events:none}
.gd.gv{top:0;bottom:0;width:1px}.gd.gh{left:0;right:0;height:1px}
body.xmax #studio{position:fixed;inset:0;z-index:30;background:var(--bg);display:grid;grid-template-columns:minmax(0,1fr) 340px;grid-template-rows:auto auto minmax(0,1fr);grid-template-areas:"rib rib" "strip tp" "stage tp"}
body.xmax #rib{grid-area:rib;order:0;border-radius:0;border-width:0 0 1px 0;margin:0}
body.xmax #strip{grid-area:strip;order:0;margin:0;padding:8px 12px}
body.xmax #stage{grid-area:stage;order:0;margin:0;overflow:hidden;display:grid;place-items:center;container-type:size}
body.xmax #tpane{grid-area:tp;order:0;margin:0;border-radius:0;border-width:0 0 0 1px;overflow:auto;align-content:start;background:var(--panel)}
body.xmax .sw{max-width:none;width:min(calc(100cqw - 28px),calc((100cqh - 28px)*16/9))}
body.xmax .xo{display:inline-flex}
body.xmax #sbody{height:38vh}
@media(max-width:900px){body.xmax #studio{grid-template-columns:1fr;grid-template-rows:auto auto minmax(0,1fr) auto;grid-template-areas:"rib" "strip" "stage" "tp";overflow:auto}}
</style>
</head>
<body>
<svg width="0" height="0" style="position:absolute" aria-hidden="true" focusable="false">
<symbol id="i-check" viewBox="0 0 24 24"><path d="M20 6 9 17l-5-5"/></symbol>
<symbol id="i-play" viewBox="0 0 24 24"><polygon points="6 3 20 12 6 21 6 3"/></symbol>
<symbol id="i-library" viewBox="0 0 24 24"><path d="m16 6 4 14"/><path d="M12 6v14"/><path d="M8 8v12"/><path d="M4 4v16"/></symbol>
<symbol id="i-plus" viewBox="0 0 24 24"><path d="M5 12h14M12 5v14"/></symbol>
<symbol id="i-x" viewBox="0 0 24 24"><path d="M18 6 6 18M6 6l12 12"/></symbol>
<symbol id="i-undo" viewBox="0 0 24 24"><path d="M3 7v6h6"/><path d="M21 17a9 9 0 0 0-9-9 9 9 0 0 0-6 2.3L3 13"/></symbol>
<symbol id="i-file" viewBox="0 0 24 24"><path d="M15 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V7z"/><path d="M14 2v4a2 2 0 0 0 2 2h4"/><path d="M10 9H8M16 13H8M16 17H8"/></symbol>
<symbol id="i-presentation" viewBox="0 0 24 24"><path d="M2 3h20"/><path d="M21 3v11a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V3"/><path d="m7 21 5-5 5 5"/></symbol>
<symbol id="i-video" viewBox="0 0 24 24"><path d="m22 8-6 4 6 4V8z"/><rect x="2" y="6" width="14" height="12" rx="2"/></symbol>
<symbol id="i-record" viewBox="0 0 24 24"><circle cx="12" cy="12" r="10"/><circle cx="12" cy="12" r="3" fill="currentColor"/></symbol>
<symbol id="i-music" viewBox="0 0 24 24"><path d="M9 18V5l12-2v13"/><circle cx="6" cy="18" r="3"/><circle cx="18" cy="16" r="3"/></symbol>
<symbol id="i-image" viewBox="0 0 24 24"><rect x="3" y="3" width="18" height="18" rx="2"/><circle cx="9" cy="9" r="2"/><path d="m21 15-3.1-3.1a2 2 0 0 0-2.8 0L6 21"/></symbol>
<symbol id="i-captions" viewBox="0 0 24 24"><rect x="3" y="5" width="18" height="14" rx="2"/><path d="M7 15h4M15 15h2M7 11h2M13 11h4"/></symbol>
<symbol id="i-save" viewBox="0 0 24 24"><path d="M15.2 3a2 2 0 0 1 1.4.6l3.8 3.8a2 2 0 0 1 .6 1.4V19a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2z"/><path d="M17 21v-7a1 1 0 0 0-1-1H8a1 1 0 0 0-1 1v7"/><path d="M7 3v4a1 1 0 0 0 1 1h7"/></symbol>
<symbol id="i-palette" viewBox="0 0 24 24"><path d="M12 22a10 10 0 1 1 10-10c0 3-2 4-4 4h-2a2 2 0 0 0-1.5 3.3c.5.6.5 1.4 0 1.9-.5.5-1.5.8-2.5.8z"/><circle cx="7.5" cy="11.5" r="1"/><circle cx="12" cy="7.5" r="1"/><circle cx="16.5" cy="11.5" r="1"/></symbol>
<symbol id="i-download" viewBox="0 0 24 24"><path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/><path d="m7 10 5 5 5-5"/><path d="M12 15V3"/></symbol>
<symbol id="i-copy" viewBox="0 0 24 24"><rect x="8" y="8" width="14" height="14" rx="2"/><path d="M4 16a2 2 0 0 1-2-2V4a2 2 0 0 1 2-2h10a2 2 0 0 1 2 2"/></symbol>
<symbol id="i-maximize" viewBox="0 0 24 24"><path d="M8 3H5a2 2 0 0 0-2 2v3M21 8V5a2 2 0 0 0-2-2h-3M3 16v3a2 2 0 0 0 2 2h3M16 21h3a2 2 0 0 0 2-2v-3"/></symbol>
<symbol id="i-minimize" viewBox="0 0 24 24"><path d="M8 3v3a2 2 0 0 1-2 2H3M21 8h-3a2 2 0 0 1-2-2V3M3 16h3a2 2 0 0 1 2 2v3M16 21v-3a2 2 0 0 1 2-2h3"/></symbol>
<symbol id="i-type" viewBox="0 0 24 24"><path d="M4 7V4h16v3M9 20h6M12 4v16"/></symbol>
<symbol id="i-square" viewBox="0 0 24 24"><rect x="3" y="3" width="18" height="18" rx="2"/></symbol>
<symbol id="i-circle" viewBox="0 0 24 24"><circle cx="12" cy="12" r="10"/></symbol>
<symbol id="i-triangle" viewBox="0 0 24 24"><path d="M13.73 4a2 2 0 0 0-3.46 0l-8 14A2 2 0 0 0 4 21h16a2 2 0 0 0 1.73-3z"/></symbol>
<symbol id="i-star" viewBox="0 0 24 24"><polygon points="12 2 15.09 8.26 22 9.27 17 14.14 18.18 21.02 12 17.77 5.82 21.02 7 14.14 2 9.27 8.91 8.26 12 2"/></symbol>
<symbol id="i-arrow" viewBox="0 0 24 24"><path d="M5 12h14M12 5l7 7-7 7"/></symbol>
<symbol id="i-minus" viewBox="0 0 24 24"><path d="M5 12h14"/></symbol>
<symbol id="i-highlighter" viewBox="0 0 24 24"><path d="m9 11-6 6v3h9l3-3"/><path d="m22 12-4.6 4.6a2 2 0 0 1-2.8 0l-5.2-5.2a2 2 0 0 1 0-2.8L14 4"/></symbol>
<symbol id="i-trash" viewBox="0 0 24 24"><path d="M3 6h18M19 6v14a2 2 0 0 1-2 2H7a2 2 0 0 1-2-2V6M8 6V4a2 2 0 0 1 2-2h4a2 2 0 0 1 2 2v2"/></symbol>
<symbol id="i-layers" viewBox="0 0 24 24"><path d="M12.83 2.18a2 2 0 0 0-1.66 0L2.6 6.08a1 1 0 0 0 0 1.83l8.58 3.91a2 2 0 0 0 1.66 0l8.58-3.9a1 1 0 0 0 0-1.83z"/><path d="m22 17.65-9.17 4.16a2 2 0 0 1-1.66 0L2 17.65"/><path d="m22 12.65-9.17 4.16a2 2 0 0 1-1.66 0L2 12.65"/></symbol>
<symbol id="i-chevl" viewBox="0 0 24 24"><path d="m15 18-6-6 6-6"/></symbol>
<symbol id="i-chevr" viewBox="0 0 24 24"><path d="m9 18 6-6-6-6"/></symbol>
<symbol id="i-wand" viewBox="0 0 24 24"><path d="m21.64 3.64-1.28-1.28a1.21 1.21 0 0 0-1.72 0L2.36 18.64a1.21 1.21 0 0 0 0 1.72l1.28 1.28a1.2 1.2 0 0 0 1.72 0L21.64 5.36a1.2 1.2 0 0 0 0-1.72"/><path d="m14 7 3 3M5 6v4M19 14v4M10 2v2M7 8H3M21 16h-4M11 3H9"/></symbol>
<symbol id="i-layout" viewBox="0 0 24 24"><rect x="3" y="3" width="18" height="18" rx="2"/><path d="M3 9h18M9 21V9"/></symbol>
<symbol id="i-youtube" viewBox="0 0 24 24"><path d="M2.5 17a24.12 24.12 0 0 1 0-10 2 2 0 0 1 1.4-1.4 49.56 49.56 0 0 1 16.2 0A2 2 0 0 1 21.5 7a24.12 24.12 0 0 1 0 10 2 2 0 0 1-1.4 1.4 49.55 49.55 0 0 1-16.2 0A2 2 0 0 1 2.5 17"/><path d="m10 15 5-3-5-3z"/></symbol>
<symbol id="i-monitor" viewBox="0 0 24 24"><path d="m10 7 5 3-5 3z"/><rect x="2" y="3" width="20" height="14" rx="2"/><path d="M12 17v4M8 21h8"/></symbol>
<symbol id="i-scissors" viewBox="0 0 24 24"><circle cx="6" cy="6" r="3"/><path d="M8.12 8.12 12 12"/><path d="M20 4 8.12 15.88"/><circle cx="6" cy="18" r="3"/><path d="M14.8 14.8 20 20"/></symbol>
<symbol id="i-warn" viewBox="0 0 24 24"><path d="m21.73 18-8-14a2 2 0 0 0-3.48 0l-8 14A2 2 0 0 0 4 21h16a2 2 0 0 0 1.73-3"/><path d="M12 9v4M12 17h.01"/></symbol>
</svg>
<header>
  <div class="logo"><span class="mark"><svg class="i"><use href="#i-play"/></svg></span> EduTech Creator Studio</div>
  <button id="libBtn" class="ghost" title="All projects"><svg class="i"><use href="#i-library"/></svg> Library</button>
  <button id="newBtn" class="ghost" title="Start a new blank project"><svg class="i"><use href="#i-plus"/></svg> New</button>
  <input id="ptitle" class="ptitle" placeholder="Project title">
  <span id="badge" class="badge">Est. length 00:00</span>
  <span id="sync" class="sync"></span>
  <div class="grow"></div>
  <label class="tog"><input type="checkbox" id="hlTog"> Pacing highlighter</label>
  <button id="undoBtn" class="ghost"><svg class="i"><use href="#i-undo"/></svg> Undo</button>
  <button id="tplBtn" class="ghost"><svg class="i"><use href="#i-layout"/></svg> Quick Template</button>
  <button id="pdfTrigger" class="ghost"><svg class="i"><use href="#i-file"/></svg> Import PDF</button>
  <input type="file" id="pdf" accept="application/pdf" hidden>
  <button id="pptxTrigger" class="ghost"><svg class="i"><use href="#i-presentation"/></svg> Import PPTX</button>
  <input type="file" id="pptx" accept=".pptx" hidden>
  <button id="ytBtn" class="ghost"><svg class="i"><use href="#i-youtube"/></svg> YouTube Pack</button>
  <button id="expBtn" class="ghost"><svg class="i"><use href="#i-download"/></svg> Export .md</button>
  <button id="pptBtn" class="ghost"><svg class="i"><use href="#i-presentation"/></svg> Export PPTX</button>
  <button id="vid" class="primary"><svg class="i"><use href="#i-video"/></svg> Export Video (MP4)</button>
  <button id="recBtn" class="ghost"><svg class="i"><use href="#i-record"/></svg> Record narration</button>
  <button id="presBtn" class="ghost"><svg class="i"><use href="#i-monitor"/></svg> Presentation</button>
</header>

<main>
  <section class="panel left">
    <div class="ph">
      <h2>Script &amp; Lesson Planner</h2>
      <div class="row"><select id="newType"></select><button id="addBtn" class="ghost"><svg class="i"><use href="#i-plus"/></svg> Add Section</button></div>
    </div>
    <div id="secBox"></div>
  </section>

  <section class="panel right">
    <div class="toolbar">
      <button id="gen" class="primary"><svg class="i"><use href="#i-wand"/></svg> Generate Slides from Script</button>
      <select id="theme">
        <option value="midnight">Midnight Dark</option>
        <option value="light">Clean Light</option>
        <option value="terminal">Terminal Green</option>
        <option value="corporate">Corporate Blue</option>
        <option value="warm">Warm Paper</option>
        <option value="sunset">Sunset</option>
      </select>
      <select id="fnt" title="Font for the whole deck"><option value="">Theme font</option><option>Inter</option><option>Montserrat</option><option>Playfair Display</option><option>Merriweather</option><option>Oswald</option><option>Roboto Mono</option></select>
      <label class="tog"><input type="checkbox" id="wmTog"> Watermark</label>
      <input id="handle" class="handle" placeholder="@yourhandle">
    </div>
    <div class="toolbar">
      <label class="btn sm"><svg class="i"><use href="#i-music"/></svg> Background music<input type="file" id="music" accept="audio/*" hidden></label>
      <span id="mname" class="fn"></span>
      <button id="mclr" class="btn sm ghost">Remove music</button>
      <button id="recClr" class="btn sm ghost">Clear narration</button>
      <button id="mdTrigger" class="btn sm ghost"><svg class="i"><use href="#i-download"/></svg> Import .md</button><input type="file" id="mdin" accept=".md,text/markdown" hidden>
      <button id="srtBtn" class="btn sm ghost"><svg class="i"><use href="#i-captions"/></svg> Captions (.srt)</button>
      <button id="thumbBtn" class="btn sm ghost"><svg class="i"><use href="#i-image"/></svg> Thumbnail (PNG)</button>
      <button id="brandSave" class="btn sm ghost"><svg class="i"><use href="#i-save"/></svg> Save brand kit</button>
      <button id="brandApply" class="btn sm ghost"><svg class="i"><use href="#i-palette"/></svg> Apply brand kit</button>
    </div>
    <div id="vstat"></div>
    <div id="studio">
      <div id="rib" class="rib">
        <div class="rtabs">
          <button class="rt on" data-tab="home">Home</button>
          <button class="rt" data-tab="insert">Insert</button>
          <button class="rt" data-tab="format">Format</button>
          <button class="rt" data-tab="design">Design</button>
          <span class="grow"></span>
          <span id="xstat" class="fn xo"></span>
          <button id="xUndo" class="sm ghost xo"><svg class="i"><use href="#i-undo"/></svg> Undo</button>
          <button id="xPres" class="sm ghost xo"><svg class="i"><use href="#i-monitor"/></svg> Present</button>
          <button id="expand" class="sm" title="Expand the editor (Ctrl+E)"><svg class="i"><use href="#i-maximize"/></svg><span>Expand</span></button>
        </div>
        <div class="rpanes">
          <div class="rpane on" data-pane="home">
            <div class="grp"><div class="gb col">
              <div class="fn">Transition <select id="trk"><option value="fade">Fade</option><option value="slide">Slide in</option><option value="zoom">Zoom</option><option value="none">None</option></select></div>
              <div class="fn">Bullets <select id="ank"><option value="none">Appear at once</option><option value="bullets">Fade in one by one</option></select></div>
            </div><div class="gl">Slide motion</div></div>
            <div class="grp"><div class="gb"><button class="btn" id="splitBtn" title="Move text that runs past the bottom onto new slides"><svg class="i"><use href="#i-scissors"/></svg> Split to fit</button></div><div class="gl">Text fit</div></div>
            <div class="grp" id="codeRow"><div class="gb">
              <select id="lang"><option>bash</option><option>javascript</option><option>python</option><option>json</option><option>sql</option></select>
              <button id="play" class="primary"><svg class="i"><use href="#i-play"/></svg> Play typing</button>
            </div><div class="gl">Code</div></div>
            <div class="grp"><div class="gb"><span class="fn" style="max-width:300px;display:block">Click any text on the slide to type in it. Click a shape or picture to move, resize or rotate it. Double-click a shape to type inside it.</span></div><div class="gl">Tip</div></div>
          </div>
          <div class="rpane" data-pane="insert">
            <div class="grp"><div class="gb">
              <button class="btn ib" id="imgTrigger"><svg class="i"><use href="#i-image"/></svg>Picture</button><input type="file" id="simg" accept="image/*" hidden>
              <div class="gb col"><select id="ipos"><option value="right">Image right</option><option value="left">Image left</option></select><button class="btn sm ghost" id="imgRm"><svg class="i"><use href="#i-trash"/></svg> Remove</button></div>
            </div><div class="gl">Pictures</div></div>
            <div class="grp"><div class="gb" style="max-width:560px">
              <button class="btn ib" data-add="text"><svg class="i"><use href="#i-type"/></svg>Text box</button>
              <button class="btn ib" data-add="box"><svg class="i"><use href="#i-square"/></svg>Box</button>
              <button class="btn ib" data-add="circle"><svg class="i"><use href="#i-circle"/></svg>Circle</button>
              <button class="btn ib" data-add="triangle"><svg class="i"><use href="#i-triangle"/></svg>Triangle</button>
              <button class="btn ib" data-add="star"><svg class="i"><use href="#i-star"/></svg>Star</button>
              <button class="btn ib" data-add="arrow"><svg class="i"><use href="#i-arrow"/></svg>Arrow</button>
              <button class="btn ib" data-add="line"><svg class="i"><use href="#i-minus"/></svg>Line</button>
              <button class="btn ib" data-add="highlight"><svg class="i"><use href="#i-highlighter"/></svg>Highlight</button>
            </div><div class="gl">Shapes</div></div>
            <div class="grp"><div class="gb col">
              <div class="fn"><select id="ctype"><option value="bar">Bar</option><option value="line">Line</option><option value="pie">Pie</option></select><select id="cpos"><option value="right">Right side</option><option value="left">Left side</option></select></div>
              <textarea id="cdata" rows="3" placeholder="One item per line: label, value (empty = no chart)" style="width:240px;font:13px Inter,sans-serif"></textarea>
            </div><div class="gl">Chart</div></div>
            <div class="grp"><div class="gb col">
              <div class="fn"><select id="tpos"><option value="right">Right side</option><option value="left">Left side</option></select></div>
              <textarea id="tdata" rows="3" placeholder="One row per line, cells separated by |. First row is the header. e.g. Plan | Cost" style="width:240px;font:13px Inter,sans-serif"></textarea>
            </div><div class="gl">Table</div></div>
          </div>
          <div class="rpane" data-pane="format">
            <div class="grp"><div class="gb col">
              <label class="fn">Zoom <input type="range" id="izoom" min="1" max="3" step="0.05" value="1"></label>
              <label class="fn">Focus X <input type="range" id="ifx" min="0" max="100" value="50"></label>
              <label class="fn">Focus Y <input type="range" id="ify" min="0" max="100" value="50"></label>
            </div><div class="gl">Picture crop</div></div>
            <div class="grp dis" id="grpShape"><div class="gb">
              <label class="fn">Shape <input type="color" id="fc" value="#7dd3fc"></label>
              <label class="fn">Text <input type="color" id="ftc" value="#ffffff"></label>
              <label class="fn"><input type="checkbox" id="ffill"> Fill</label>
              <label class="fn">Size <input type="number" id="ffs" min="1" max="14" step="0.5" value="3"></label>
              <label class="fn">Rotate <input type="number" id="frot" min="-359" max="359" step="5" value="0"></label>
            </div><div class="gl">Shape style</div></div>
            <div class="grp dis" id="grpPos"><div class="gb">
              <label class="fn">X <input type="number" id="fx" step="0.5"></label>
              <label class="fn">Y <input type="number" id="fy" step="0.5"></label>
              <label class="fn">W <input type="number" id="fw" step="0.5"></label>
              <label class="fn">H <input type="number" id="fh" step="0.5"></label>
            </div><div class="gl">Position &amp; size (% of slide)</div></div>
            <div class="grp dis" id="grpArr"><div class="gb">
              <button class="btn sm" id="bFront"><svg class="i"><use href="#i-layers"/></svg> Bring to front</button>
              <button class="btn sm" id="bDup"><svg class="i"><use href="#i-copy"/></svg> Duplicate</button>
              <button class="btn sm dng" id="bDel"><svg class="i"><use href="#i-trash"/></svg> Delete</button>
            </div><div class="gl">Arrange</div></div>
            <div class="grp"><div class="gb" id="decos" style="max-width:420px"></div><div class="gl">Objects on this slide</div></div>
          </div>
          <div class="rpane" data-pane="design">
            <div class="grp"><div class="gb"><select id="dsTheme"></select><select id="dsFont"></select></div><div class="gl">Theme &amp; font</div></div>
            <div class="grp"><div class="gb"><label class="fn"><input type="checkbox" id="dsWm"> Watermark</label><input id="dsHandle" class="handle" placeholder="@yourhandle"></div><div class="gl">Branding</div></div>
          </div>
        </div>
      </div>
      <div id="strip" class="strip"></div>
      <div id="stage" class="stage"></div>
      <div id="tpane" class="ed-slide">
        <div id="ovf" class="ovf" style="display:none"><svg class="i"><use href="#i-warn"/></svg> <span>Text runs past the bottom of this slide.</span> <button class="btn sm" id="splitBtn2"><svg class="i"><use href="#i-scissors"/></svg> Split to fit</button></div>
        <div class="row">
          <select id="lay">
            <option value="bullets">Title &amp; Bullet Points</option>
            <option value="compare">Comparison / Split Card</option>
            <option value="code">Animated Code / Terminal</option>
          </select>
          <input id="stitle" placeholder="Slide title" style="flex:1">
        </div>
        <label class="lab" id="bodyLab">One point per line</label>
        <textarea id="sbody" rows="6"></textarea>
      </div>
    </div>
  </section>
</main>

<div id="pres">
  <div id="tp"></div>
  <div id="pStage"></div>
  <div class="pbar">
    <span id="pCount"></span><span id="recDot" style="display:none;color:#f85149;font-weight:700"><svg class="i"><use href="#i-record"/></svg> REC</span>
    <button id="tpToggle" class="ghost">Teleprompter (T)</button>
    <button id="pPrev" class="ghost"><svg class="i"><use href="#i-chevl"/></svg> Prev</button>
    <button id="pNext" class="ghost">Next <svg class="i"><use href="#i-chevr"/></svg></button>
    <button id="pExit" class="ghost">Exit (Esc)</button>
  </div>
</div>

<div id="lib" class="modal">
  <div class="lcard">
    <div class="ph"><h2>Project Library</h2>
      <div class="row"><span id="libStat" class="fn"></span><button id="libNew" class="primary"><svg class="i"><use href="#i-plus"/></svg> New project</button><button id="libX" class="ghost">Close</button></div>
    </div>
    <div id="libGrid" class="lgrid"></div>
  </div>
</div>

<div id="yt" class="modal">
  <div class="mcard">
    <div class="ph"><h2>YouTube Description &amp; Chapters</h2><button id="ytX" class="ghost">Close</button></div>
    <label class="lab">Chapters (paste into the description)</label>
    <textarea id="chap" rows="8" readonly></textarea>
    <button id="cpChap" class="ghost">Copy chapters</button>
    <label class="lab">Summary box</label>
    <textarea id="sum" rows="6" readonly></textarea>
    <button id="cpSum" class="primary">Copy summary</button>
  </div>
</div>

<script>
const KEY='edutech-creator-studio-v1', API='api.php';
const TYPES=['Hook','Concept Explanation','Live Demo','Key Takeaway','Outro'];
const TH={
 midnight:{bg1:'#0b1020',bg2:'#1e1b4b',h:'#c4b5fd',tx:'#f8fafc',ac:'#a5b4fc',card:'rgba(255,255,255,.07)',cs:'1E2433',font:"Inter,sans-serif",pf:'Calibri'},
 light:{bg1:'#ffffff',bg2:'#eef2ff',h:'#0f172a',tx:'#0f172a',ac:'#4338ca',card:'#f1f5f9',cs:'F1F5F9',font:"Inter,sans-serif",pf:'Calibri'},
 terminal:{bg1:'#020a04',bg2:'#052e16',h:'#4ade80',tx:'#86efac',ac:'#4ade80',card:'rgba(74,222,128,.08)',cs:'0B2214',font:"'JetBrains Mono',monospace",pf:'Courier New'},
 corporate:{bg1:'#0f2a4a',bg2:'#1d4e89',h:'#ffffff',tx:'#e2e8f0',ac:'#f5b041',card:'rgba(255,255,255,.10)',cs:'1B3F6B',font:"Inter,sans-serif",pf:'Calibri'},
 warm:{bg1:'#fdf6e3',bg2:'#f3e2c0',h:'#3b2f2f',tx:'#3b2f2f',ac:'#b5542b',card:'rgba(181,84,43,.10)',cs:'EADBC0',font:"Georgia,serif",pf:'Georgia'},
 sunset:{bg1:'#2b0f3a',bg2:'#c2410c',h:'#fff5f0',tx:'#fff5f0',ac:'#fbbf24',card:'rgba(255,255,255,.12)',cs:'4A1D4F',font:"Inter,sans-serif",pf:'Calibri'}};
const TPL={title:'How APIs Work in 5 Minutes',sections:[
{type:'Hook',heading:'The Secret Handshake',say:'Every time your phone checks the weather, it is making a secret handshake with a faraway server. That handshake is an API. Let us see how it works in five minutes.',screen:'Your phone -> Weather server\nQuestion: What is the weather?\nAnswer: 24°C and sunny'},
{type:'Concept Explanation',heading:'The Restaurant Menu',say:'An API is a restaurant menu. You never walk into the kitchen. You order from the menu, and the waiter brings back exactly what the kitchen prepared.',screen:'API = a contract between two apps\nClient sends a request\nServer sends a response'},
{type:'Concept Explanation',heading:'Before vs. After',say:'Without APIs, every app builds everything from scratch. With APIs, you plug in trusted services with a single request.',screen:'Before | After\nBuild every feature yourself | Call a trusted service\nSlow and error-prone | Fast and reusable'},
{type:'Live Demo',heading:'Make a Real Request',say:'Let us make a real request. I will call a public endpoint with curl and show the JSON that comes back.',screen:'curl "https://api.example.com/weather?city=Nairobi"\n\n{\n  "temp": 24,\n  "sky": "sunny"\n}'},
{type:'Key Takeaway',heading:'The One-Sentence Version',say:'An API is a structured way for programs to ask each other for things. Request in, response out.',screen:'Request in, response out\nA structured contract between apps\nRead the docs for each endpoint'},
{type:'Outro',heading:'See You Next Time',say:'If this clicked, subscribe and tell me which API you want to build with next. See you in the next one.',screen:'Subscribe for weekly builds\nComment: which API should we build next?'}]};

const $=s=>document.querySelector(s);
const IC=n=>`<svg class="i"><use href="#i-${n}"/></svg>`;
const uid=()=>Math.random().toString(36).slice(2,9);
const esc=s=>String(s??'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const words=t=>(t||'').trim().split(/\s+/).filter(Boolean).length;
const lines=t=>(t||'').split('\n').map(l=>l.trim()).filter(Boolean);
const fmt=s=>{s=Math.round(s);const h=Math.floor(s/3600),m=Math.floor(s%3600/60),x=s%60;const p=n=>String(n).padStart(2,'0');return h?`${h}:${p(m)}:${p(x)}`:`${p(m)}:${p(x)}`};
const hl=t=>esc(t).replace(/[^.!?\n]+[.!?]?/g,m=>words(m)>25?`<mark>${m}</mark>`:m)+' ';
const safe=s=>(s||'project').replace(/[^\w]+/g,'-').toLowerCase();
const status=t=>{$('#vstat').textContent=t;const x=$('#xstat');if(x)x.textContent=t;};
const setSync=t=>{$('#sync').textContent=t;};

let P=null,cur=0,pIdx=0,timer=null,actx=null,saveTimer=null;
const cv=document.createElement('canvas');cv.width=1920;cv.height=1080;let g=cv.getContext('2d');

function blank(){return{title:'Untitled Project',sections:[],slides:[],theme:'midnight',watermark:true,handle:'@yourchannel',hl:false,musicName:'',musicId:'',pid:''}}
function loadLocal(){try{P=Object.assign(blank(),JSON.parse(localStorage.getItem(KEY)||'null'))}catch(e){P=blank()}}
// Saves the project and records undo steps (see undo() below)
let lastJs=null,restoring=false,lastSnap=0;const HIST=[];
function save(){
  const js=JSON.stringify(P);
  if(!restoring&&lastJs!==null&&js!==lastJs){
    const now=Date.now();
    if(now-lastSnap>800){HIST.push(lastJs);if(HIST.length>60)HIST.shift();}
    lastSnap=now;
  }
  lastJs=js;
  try{localStorage.setItem(KEY,js);}catch(e){}
  // Every project with content gets a server record so it shows up in the library.
  if(!P.pid&&!restoring&&hasContent()){ensureProject().then(queueServer).catch(()=>{});return;}
  queueServer();
}

const totalWords=()=>P.sections.reduce((a,s)=>a+words(s.say),0);
const totalSec=()=>totalWords()/140*60;
function updStats(){$('#badge').textContent=`Est. length ${fmt(totalSec())} · ${totalWords()} words`;}

// ---------- server sync ----------
let ensuring=null;
const hasContent=()=>!!(P&&(P.sections.length||P.slides.length||P.title!=='Untitled Project'));
function ensureProject(){
  if(P.pid)return Promise.resolve(P.pid);
  return ensuring||(ensuring=(async()=>{
    const r=await fetch(API+'?a=create',{method:'POST'});const j=await r.json();
    if(!r.ok)throw new Error(j.error||'Cannot create project');
    P.pid=j.id;history.replaceState(null,'','?p='+P.pid);
    return P.pid;
  })().finally(()=>{ensuring=null;}));
}
function queueServer(){
  if(!P||!P.pid)return;
  clearTimeout(saveTimer);
  saveTimer=setTimeout(async()=>{
    try{const r=await fetch(API+'?a=save',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({id:P.pid,data:P})});
      setSync(r.ok?'Saved to server':'Server save failed; kept in this browser');}
    catch(e){setSync('Offline: kept in this browser');}
  },1200);
}
async function uploadFile(kind,ref,file){
  const pid=await ensureProject();
  const fd=new FormData();fd.append('project_id',pid);fd.append('kind',kind);fd.append('ref',ref||'');fd.append('file',file);
  const r=await fetch(API+'?a=upload',{method:'POST',body:fd});const j=await r.json();
  if(!r.ok)throw new Error(j.error||'Upload failed');
  return j;
}
async function deleteAsset(id){
  if(!id)return;
  await fetch(API+'?a=delete',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({id})}).catch(()=>{});
}

// ---------- sections ----------
function renderSections(){
  const w=$('#secBox');
  w.innerHTML=P.sections.length?'':'<div class="empty">Start with “Quick Template”, “+ Add Section”, or “Import PDF”.</div>';
  P.sections.forEach((s,i)=>{
    const el=document.createElement('div');el.className='sec';el.dataset.id=s.id;
    el.innerHTML=`<div class="sh"><span class="num">${i+1}</span><select data-k="type">${TYPES.map(t=>`<option${t===s.type?' selected':''}>${t}</option>`).join('')}</select><input data-k="heading" placeholder="Section heading" value="${esc(s.heading)}"><span class="wc"></span><button class="del" data-del>${IC('x')}</button></div>
<div class="ar"><label class="btn sm">${IC('music')} ${s.assetId?'Replace audio':'Add my narration audio'}<input type="file" accept="audio/*" class="af" hidden></label>${s.assetId?`<span class="fn">${esc(s.audioName)}</span><button class="btn sm" data-clr>Remove</button>`:'<span class="fn">Optional: your voice recording for this section</span>'}</div>
<div class="cols"><div class="ed"><label>What I Say (Audio/Script)</label><div class="hlwrap"><div class="mirror"></div><textarea data-k="say" placeholder="Narration, analogies, explanations…">${esc(s.say)}</textarea></div></div>
<div class="ed"><label>What Shows on Screen (Visual Cue)</label><textarea data-k="screen" placeholder="Bullets, diagrams, code, recording notes…">${esc(s.screen)}</textarea></div></div>`;
    w.appendChild(el);refreshSec(el,s);
  });
}
function refreshSec(el,s){
  el.querySelector('.wc').textContent=words(s.say)+' words';
  el.querySelector('.mirror').innerHTML=hl(s.say);
  el.classList.toggle('hl',!!P.hl);
}
const secBox=$('#secBox');
const onEdit=e=>{const el=e.target.closest('.sec'),k=e.target.dataset.k;if(!el||!k)return;const s=P.sections.find(x=>x.id===el.dataset.id);if(!s)return;s[k]=e.target.value;save();refreshSec(el,s);updStats();};
secBox.addEventListener('input',onEdit);
secBox.addEventListener('change',async e=>{
  if(!e.target.classList.contains('af'))return onEdit(e);
  const s=P.sections.find(x=>x.id===e.target.closest('.sec').dataset.id);const f=e.target.files[0];if(!s||!f)return;
  status('Uploading audio…');
  try{const j=await uploadFile('section',s.id,f);await deleteAsset(s.assetId);s.assetId=j.id;s.audioName=j.name;s.audio=true;save();renderSections();status('Audio saved for this section.');}
  catch(err){status('Could not save audio: '+err.message);}
});
secBox.addEventListener('click',async e=>{
  const el=e.target.closest('.sec');if(!el)return;
  const s=P.sections.find(x=>x.id===el.dataset.id);if(!s)return;
  if(e.target.matches('[data-del]')){await deleteAsset(s.assetId);P.sections=P.sections.filter(x=>x!==s);save();renderSections();updStats();}
  if(e.target.matches('[data-clr]')){await deleteAsset(s.assetId);delete s.assetId;s.audio=false;s.audioName='';save();renderSections();}
});
secBox.addEventListener('scroll',e=>{const m=e.target.parentNode&&e.target.parentNode.querySelector&&e.target.parentNode.querySelector('.mirror');if(m)m.scrollTop=e.target.scrollTop;},true);

// ---------- slides ----------
function generate(){
  P.slides=P.sections.map(s=>({id:uid(),sid:s.id,layout:s.type==='Live Demo'?'code':(s.screen.includes('|')?'compare':'bullets'),title:s.heading||s.type,body:s.screen,lang:'bash'}));
  cur=0;SEL=null;save();renderDeck();renderEditor();
}
function imgRect(pos){return pos==='left'?{x:6,y:20,w:40,h:60}:{x:54,y:20,w:40,h:60};}
function slideStyle(){const T=themeFor();return `background:linear-gradient(135deg,${T.bg1},${T.bg2});color:${T.tx};font-family:${T.font};--sa:${T.ac};--hc:${T.h};--cd:${T.card}`;}
const PTO=(()=>{try{const d=document.createElement('div');d.contentEditable='plaintext-only';return d.contentEditable==='plaintext-only';}catch(e){return false;}})();
const imgBox=im=>im.box||imgRect(im.pos);
const FILLK=['box','circle','triangle','star','text'];
const ink=c=>{const m=/^#?([0-9a-f]{6})$/i.exec(String(c));if(!m)return '#ffffff';const n=parseInt(m[1],16);return (0.299*(n>>16)+0.587*(n>>8&255)+0.114*(n&255))/255>.62?'#0b1020':'#ffffff';};
const decoTc=(d,T)=>d.tc||((d.f&&FILLK.includes(d.k))?ink(d.c||T.ac):T.tx);
const decoFs=d=>d.fs||(d.k==='text'?4:3);
const ARROW=[[0,30],[60,30],[60,0],[100,50],[60,100],[60,70],[0,70]],TRI=[[50,2],[98,98],[2,98]];
const STARP=Array.from({length:10},(_,i)=>{const a=(-90+i*36)*Math.PI/180,r=i%2?19:48;return[+(50+r*Math.cos(a)).toFixed(2),+(52+r*Math.sin(a)).toFixed(2)];});
const ptsStr=a=>a.map(p=>p.join(',')).join(' ');
function decoHTML(d,i,E){
  const T=TH[P.theme]||TH.midnight,col=d.c||T.ac,fill=!!d.f;
  let st=`left:${d.x}%;top:${d.y}%;width:${d.w}%;height:${d.h}%;${d.r?`transform:rotate(${d.r}deg);`:''}`;
  let inner='';
  const sv=x=>`<svg class="shp" viewBox="0 0 100 100" preserveAspectRatio="none">${x}</svg>`;
  const sk=`stroke="${col}" fill="${fill?col:'none'}" vector-effect="non-scaling-stroke" style="stroke-width:.35cqw;stroke-linejoin:round"`;
  if(d.k==='arrow')inner=sv(`<polygon points="${ptsStr(ARROW)}" fill="${col}"/>`);
  else if(d.k==='triangle')inner=sv(`<polygon points="${ptsStr(TRI)}" ${sk}/>`);
  else if(d.k==='star')inner=sv(`<polygon points="${ptsStr(STARP)}" ${sk}/>`);
  else if(d.k==='line')inner=sv(`<line x1="0" y1="50" x2="100" y2="50" stroke="${col}" vector-effect="non-scaling-stroke" style="stroke-width:.45cqw;stroke-linecap:round"/>`);
  else if(d.k==='highlight'){st+=`background:${col}55;`;}
  else if(d.k==='text'){if(fill)st+=`background:${col};`;}
  else{st+=(fill?`background:${col};`:`border:.3cqw solid ${col};`)+`border-radius:${d.k==='circle'?'50%':'2cqw'};`;}
  const txt=`<span class="dt" style="font-size:${decoFs(d)}cqw;color:${decoTc(d,T)}">${esc(d.t||'')}</span>`;
  return `<div class="deco k-${d.k}"${E?` data-di="${i}"`:''} style="${st}">${inner}${txt}</div>`;
}
// o.edit = editable preview (stage); o.measure = layout only (used to test whether text fits)
function slideHTML(s,o){
  const E=!!(o&&o.edit),M=!!(o&&o.measure);
  const ce=(n,x='')=>E?` contenteditable="true" spellcheck="false" data-ed="${n}"${x}`:'';
  const L=lines(s.body);let c;
  const reg=s.chart||s.table||s.img;
  const cin=reg?(reg.pos==='left'?'inset:9cqw 9cqw 13cqw 50cqw':'inset:9cqw 50cqw 13cqw 9cqw'):'';
  if(s.layout==='compare'){
    const rows=L.map(l=>l.split('|').map(x=>x.trim()));const hasHead=rows[0]&&rows[0].length>1;
    const hd=hasHead?rows[0]:['Before','After'];const items=hasHead?rows.slice(1):rows;
    c=`<h1${ce('title')}>${esc(s.title)}</h1><div class="cmp">${[0,1].map(i=>`<div class="card"><h3${ce('ch')}>${esc(hd[i]||'')}</h3>${items.map(r=>`<p${ce('cp')}>${esc(r[i]||'')}</p>`).join('')}</div>`).join('')}</div>`;
  }else if(s.layout==='code'){
    c=`<h1${ce('title')}>${esc(s.title)}</h1><div class="win"><div class="bar"><i></i><i></i><i></i><span>${esc(s.lang||'bash')}</span></div><pre class="code"><code${E?` contenteditable="${PTO?'plaintext-only':'true'}" spellcheck="false" data-ed="code"`:''}>${esc(s.body)}</code></pre></div>`;
  }else{
    c=`<h1${ce('title')}>${esc(s.title)}</h1><ul${ce('bul')} class="${s.anim==='bullets'&&!E&&!M?'anim':''}">${L.map((l,k)=>`<li style="animation-delay:${k*0.5}s">${esc(l)}</li>`).join('')}</ul>`;
  }
  let extra='';
  if(!M){
    const r=s.img?imgBox(s.img):null;
    const tr_=!s.chart&&s.table&&parseTable(s.table.data).length?imgRect(s.table.pos||'right'):null;
    const tableHtml=tr_?`<div style="position:absolute;left:${tr_.x}%;top:${tr_.y}%;width:${tr_.w}%;height:${tr_.h}%;overflow:hidden">${tableHTML(s.table,themeFor())}</div>`:'';
    const cr=s.chart&&parseChart(s.chart.data).length?imgRect(s.chart.pos||'right'):null;
    const chartHtml=cr?`<div style="position:absolute;left:${cr.x}%;top:${cr.y}%;width:${cr.w}%;height:${cr.h}%">${chartSVG(s.chart,TH[P.theme]||TH.midnight)}</div>`:'';
    const cz=s.img&&s.img.crop?s.img.crop:{z:1,x:50,y:50};
    const im=r?`<div class="imgbox"${E?' data-im="1"':''} style="left:${r.x}%;top:${r.y}%;width:${r.w}%;height:${r.h}%"><div style="position:absolute;inset:0;overflow:hidden;border-radius:2cqw"><img src="${API}?a=file&id=${s.img.id}" alt="" draggable="false" style="width:100%;height:100%;object-fit:cover;object-position:${cz.x}% ${cz.y}%;transform:scale(${cz.z});transform-origin:${cz.x}% ${cz.y}%"></div></div>`:'';
    extra=im+chartHtml+tableHtml+(s.decos||[]).map((d,i)=>decoHTML(d,i,E)).join('')+(P.watermark?`<div class="wm">${esc(P.handle)}</div>`:'');
  }
  return `<div class="slide${E?' edit':''}" style="${slideStyle()}"><div class="content"${cin?` style="${cin}"`:''}>${c}</div>${extra}</div>`;
}
function renderDeck(){
  cur=Math.max(0,Math.min(cur,P.slides.length-1));
  $('#strip').innerHTML=P.slides.map((s,i)=>`<button class="thumb${i===cur?' on':''}" data-i="${i}">${i+1}. ${esc(s.title||'Untitled')}</button>`).join('');
  $('#stage').innerHTML=P.slides[cur]?`<div class="sw">${slideHTML(P.slides[cur],{edit:true})}</div>`:'<div class="empty">No slides yet. Write or import sections, then click “Generate Slides from Script”.</div>';
  paintSel();checkOverflow();
}
function renderEditor(){
  const s=P.slides[cur];
  ['lay','stitle','sbody','lang','play'].forEach(id=>$('#'+id).disabled=!s);
  if(!s)return;
  $('#lay').value=s.layout;$('#stitle').value=s.title;$('#sbody').value=s.body;$('#lang').value=s.lang||'bash';
  $('#codeRow').style.display=s.layout==='code'?'flex':'none';
  renderDecos();
  $('#trk').value=s.tr||'fade';$('#ank').value=s.anim||'none';
  $('#ctype').value=s.chart?s.chart.type:'bar';$('#cpos').value=s.chart?(s.chart.pos||'right'):'right';$('#cdata').value=s.chart?s.chart.data:'';
  $('#tdata').value=s.table?s.table.data:'';$('#tpos').value=s.table?(s.table.pos||'right'):'right';
  $('#izoom').value=s.img&&s.img.crop?s.img.crop.z:1;$('#ifx').value=s.img&&s.img.crop?s.img.crop.x:50;$('#ify').value=s.img&&s.img.crop?s.img.crop.y:50;
  $('#sbody').rows=s.layout==='code'?12:6;
  $('#sbody').style.fontFamily=s.layout==='code'?"'JetBrains Mono',monospace":'Inter,sans-serif';
  $('#bodyLab').textContent=s.layout==='code'?'Code or terminal commands':s.layout==='compare'?'Rows as "Left | Right" (first row = column headers)':'One point per line';
}
const upd=(k,v)=>{const s=P.slides[cur];if(!s)return;s[k]=v;save();renderDeck();};
$('#lay').onchange=e=>{upd('layout',e.target.value);renderEditor();};
$('#stitle').oninput=e=>upd('title',e.target.value);
$('#sbody').oninput=e=>upd('body',e.target.value);
$('#lang').onchange=e=>upd('lang',e.target.value);
$('#strip').onclick=e=>{const b=e.target.closest('.thumb');if(!b)return;cur=+b.dataset.i;SEL=null;renderDeck();renderEditor();};
$('#play').onclick=()=>{
  const s=P.slides[cur];if(!s||s.layout!=='code')return;
  const el=$('#stage code');if(!el)return;
  clearInterval(timer);const t=s.body;let i=0;el.textContent='';
  timer=setInterval(()=>{i=Math.min(t.length,i+2);el.textContent=t.slice(0,i);if(i>=t.length)clearInterval(timer);},30);
};

// ---------- presentation ----------
function openPres(){
  if(!P.slides.length)generate();
  if(!P.slides.length)return;
  pIdx=cur;$('#pres').classList.add('on');drawPres();
  if(document.documentElement.requestFullscreen)document.documentElement.requestFullscreen().catch(()=>{});
}
function drawPres(){
  const s=P.slides[pIdx];
  $('#pStage').innerHTML=s?slideHTML(s):'';
  const sec=s&&P.sections.find(x=>x.id===s.sid);
  $('#tp').textContent=sec?(sec.say||'(no script for this section)'):'';
  $('#pCount').textContent=(pIdx+1)+' / '+P.slides.length;
}
function step(d){pIdx=Math.max(0,Math.min(P.slides.length-1,pIdx+d));if(REC.on)REC.ev.push({t:(performance.now()-REC.t0)/1000,i:pIdx});drawPres();}
function closePres(){if(REC.on)stopRec();$('#pres').classList.remove('on');if(document.fullscreenElement)document.exitFullscreen().catch(()=>{});}
document.addEventListener('keydown',e=>{
  if(!$('#pres').classList.contains('on'))return;
  if(['ArrowRight','ArrowDown','PageDown',' '].includes(e.key)){e.preventDefault();step(1);}
  else if(['ArrowLeft','ArrowUp','PageUp'].includes(e.key)){e.preventDefault();step(-1);}
  else if(e.key==='Escape')closePres();
  else if(e.key.toLowerCase()==='t')$('#pres').classList.toggle('tp');
});

// ---------- canvas frames (1920x1080) ----------
function wrapT(t,x,y,max,lh){let line='';for(const w of String(t).split(' ')){const k=line?line+' '+w:w;if(g.measureText(k).width>max&&line){g.fillText(line,x,y);y+=lh;line=w;}else line=k;}g.fillText(line,x,y);return y+lh;}
const IMG={};
async function preloadImages(items){
  for(const it of items){const id=it.s.img&&it.s.img.id;
    if(id&&!(id in IMG)){IMG[id]=await new Promise(res=>{const im=new Image();im.onload=()=>res(im);im.onerror=()=>res(null);im.src=`${API}?a=file&id=${id}`;});}}
}
function wrapArr(t,max){const out=[];for(const para of String(t).split('\n')){let line='';for(const w of para.split(' ')){const k=line?line+' '+w:w;if(g.measureText(k).width>max&&line){out.push(line);line=w;}else line=k;}out.push(line);}return out;}
function drawDeco(d,T,W,H){
  const x=d.x*W/100,y=d.y*H/100,w=d.w*W/100,h=d.h*H/100,c=d.c||T.ac;
  g.save();g.translate(x+w/2,y+h/2);if(d.r)g.rotate(d.r*Math.PI/180);g.translate(-w/2,-h/2);
  g.fillStyle=c;g.strokeStyle=c;g.lineWidth=8;g.lineJoin='round';
  const poly=a=>{g.beginPath();a.forEach(([px,py],i)=>i?g.lineTo(px*w/100,py*h/100):g.moveTo(px*w/100,py*h/100));g.closePath();};
  const paint=()=>{if(d.f)g.fill();else g.stroke();};
  if(d.k==='arrow'){poly(ARROW);g.fill();}
  else if(d.k==='triangle'){poly(TRI);paint();}
  else if(d.k==='star'){poly(STARP);paint();}
  else if(d.k==='circle'){g.beginPath();g.ellipse(w/2,h/2,w/2,h/2,0,0,Math.PI*2);paint();}
  else if(d.k==='box'){g.beginPath();if(g.roundRect)g.roundRect(0,0,w,h,38);else g.rect(0,0,w,h);paint();}
  else if(d.k==='line'){g.lineCap='round';g.beginPath();g.moveTo(0,h/2);g.lineTo(w,h/2);g.stroke();}
  else if(d.k==='highlight'){g.globalAlpha=.33;g.fillRect(0,0,w,h);g.globalAlpha=1;}
  else if(d.k==='text'&&d.f){g.fillRect(0,0,w,h);}
  if(d.t){
    const fs=decoFs(d)*W/100;
    g.font='600 '+fs+'px '+T.font;g.fillStyle=decoTc(d,T);g.textAlign='center';g.textBaseline='middle';
    const rows=wrapArr(d.t,Math.max(40,w-fs)),lh=fs*1.2;
    rows.forEach((l,i)=>g.fillText(l,w/2,h/2+(i-(rows.length-1)/2)*lh));
  }
  g.restore();
}
function drawSlide(s,tin,dur){
  const T=themeFor(),W=1920,H=1080;
  const gr=g.createLinearGradient(0,0,W,H);gr.addColorStop(0,T.bg1);gr.addColorStop(1,T.bg2);
  g.fillStyle=gr;g.fillRect(0,0,W,H);
  g.textAlign='left';g.textBaseline='top';
  const reg=s.chart||s.table||s.img,left=!!(reg&&reg.pos==='left'),right=!!reg&&!left;
  const ox=left?1000:120,rx=right?1000:W-120,cw=rx-ox;
  g.font='800 84px '+T.font;g.fillStyle=T.h;
  let y=wrapT(s.title||'',ox,100,cw,100)+30;
  const L=lines(s.body);
  if(s.layout==='compare'){
    const rows=L.map(l=>l.split('|').map(x=>x.trim()));const hasHead=rows[0]&&rows[0].length>1;
    const hd=hasHead?rows[0]:['Before','After'];const items=hasHead?rows.slice(1):rows;
    const half=(cw-20)/2;
    [0,1].forEach(i=>{
      const x=ox+i*(half+20),top=y+10,h=H-top-180;
      g.fillStyle=T.card;g.fillRect(x,top,half,h);
      g.font='700 52px '+T.font;g.fillStyle=T.ac;
      let yy=wrapT(hd[i]||'',x+40,top+40,half-80,64)+20;
      g.font='400 40px '+T.font;g.fillStyle=T.tx;
      items.forEach(r=>{yy=wrapT(r[i]||'',x+40,yy,half-80,54)+14;});
    });
  }else if(s.layout==='code'){
    const shown=Math.floor(s.body.length*Math.min(1,tin/(dur*0.7)));
    const top=y+10,h=H-top-180;
    g.fillStyle='#0d1117';g.fillRect(ox,top,cw,h);
    g.fillStyle='#161b22';g.fillRect(ox,top,cw,64);
    ['#f85149','#d29922','#3fb950'].forEach((c,i)=>{g.fillStyle=c;g.beginPath();g.arc(ox+36+i*34,top+32,10,0,7);g.fill();});
    g.font='400 28px Inter, Arial, sans-serif';g.fillStyle='#8b949e';g.fillText(s.lang||'bash',ox+160,top+20);
    g.font="400 40px 'JetBrains Mono', monospace";g.fillStyle='#e6edf3';
    s.body.slice(0,shown).split('\n').forEach((ln,i)=>g.fillText(ln,ox+50,top+110+i*58));
  }else{
    g.font='500 56px '+T.font;
    L.forEach((l,k)=>{
      g.globalAlpha=s.anim==='bullets'?Math.min(1,Math.max(0,(tin-k*0.5)/0.6)):1;
      g.fillStyle=T.ac;g.beginPath();g.arc(ox+32,y+30,12,0,7);g.fill();g.fillStyle=T.tx;y=wrapT(l,ox+70,y,cw-70,72)+22;
      g.globalAlpha=1;
    });
  }
  const im=s.img&&IMG[s.img.id];
  if(im){
    const r=imgBox(s.img),dx=r.x*W/100,dy=r.y*H/100,dw=r.w*W/100,dh=r.h*H/100;
    const cz=s.img.crop||{z:1,x:50,y:50};
    const sc=Math.max(dw/im.naturalWidth,dh/im.naturalHeight),sw=dw/sc/cz.z,sh=dh/sc/cz.z;
    g.drawImage(im,(im.naturalWidth-sw)*cz.x/100,(im.naturalHeight-sh)*cz.y/100,sw,sh,dx,dy,dw,dh);
  }
  if(s.chart)drawChart(s.chart,T,imgRect(s.chart.pos||'right'));
  else if(s.table&&parseTable(s.table.data).length)drawTable(s.table,T,imgRect(s.table.pos||'right'));
  (s.decos||[]).forEach(d=>drawDeco(d,T,W,H));
  if(P.watermark){g.font='600 38px '+T.font;g.fillStyle=T.tx;g.globalAlpha=.75;g.textAlign='right';g.fillText(P.handle,W-100,H-110);g.globalAlpha=1;g.textAlign='left';}
}

// ---------- slide transitions (video) and bullet animations ----------
const OA=document.createElement('canvas');OA.width=1920;OA.height=1080;const oa=OA.getContext('2d');
const OB=document.createElement('canvas');OB.width=1920;OB.height=1080;const ob=OB.getContext('2d');
const TRANS_SEC=0.6;
// Draw a slide into another canvas context (drawSlide always draws to the global context g)
function drawInto(ctx,s,tin,dur){const prev=g;g=ctx;try{drawSlide(s,tin,dur);}finally{g=prev;}}
// The frame shown at time t: normal slide, or a blend from the previous slide during the transition
function frameAt(tl,t){
  const idx=tl.items.findIndex(x=>t>=x.start&&t<x.start+x.dur);
  const k=idx<0?tl.items.length-1:idx;
  const it=tl.items[k];
  const into=t-it.start;
  const prev=k>0?tl.items[k-1]:null;
  const tr=it.s.tr||'fade';
  if(prev&&tr!=='none'&&into<TRANS_SEC&&prev.s.id!==it.s.id){
    const p=Math.max(0,Math.min(1,into/TRANS_SEC));
    drawInto(oa,prev.s,prev.dur,prev.dur);
    drawInto(ob,it.s,into,it.dur);
    g.globalAlpha=1;g.drawImage(OA,0,0);
    if(tr==='fade'){g.globalAlpha=p;g.drawImage(OB,0,0);g.globalAlpha=1;}
    else if(tr==='slide'){g.drawImage(OB,(1-p)*1920,0);}
    else if(tr==='zoom'){const sc=0.9+0.1*p;g.save();g.globalAlpha=p;g.translate(960,540);g.scale(sc,sc);g.translate(-960,-540);g.drawImage(OB,0,0);g.restore();}
    return;
  }
  drawSlide(it.s,Math.max(0,into),it.dur);
}
// Editor controls for each slide's transition and bullet animation
$('#trk').onchange=e=>{const s=P.slides[cur];if(s){s.tr=e.target.value;save();}};
$('#ank').onchange=e=>{const s=P.slides[cur];if(s){s.anim=e.target.value;save();renderDeck();}};

// ---------- charts: bar, line, pie (preview, video, and native PowerPoint charts) ----------
const PIE=['#7dd3fc','#a78bfa','#f5b041','#4ade80','#f87171','#fbbf24'];
// One item per line: "label, value". The value is taken after the last comma.
function parseChart(t){
  return lines(t).map(l=>{const i=l.lastIndexOf(',');return i<0?{label:l,value:0}:{label:l.slice(0,i).trim(),value:parseFloat(l.slice(i+1))||0};}).filter(r=>r.label);
}
function chartSVG(c,T){
  const rows=parseChart(c.data);if(!rows.length)return '';
  const n=rows.length,max=Math.max(...rows.map(r=>Math.max(0,r.value)),1);
  if(c.type==='pie'){
    const tot=rows.reduce((a,r)=>a+Math.max(0,r.value),0)||1;let a0=-Math.PI/2,out='';
    rows.forEach((r,i)=>{
      const f=Math.max(0,r.value)/tot,a1=a0+f*2*Math.PI;
      const p0=[50+40*Math.cos(a0),50+40*Math.sin(a0)],p1=[50+40*Math.cos(a1),50+40*Math.sin(a1)];
      out+=`<path d="M50 50L${p0[0]} ${p0[1]}A40 40 0 ${f>.5?1:0} 1 ${p1[0]} ${p1[1]}Z" fill="${PIE[i%PIE.length]}"/>`;
      a0=a1;
    });
    const legend=rows.map(r=>`${esc(r.label)} ${esc(r.value)}`).join(' · ');
    return `<svg viewBox="0 0 100 100" width="100%" height="100%">${out}<text x="50" y="99" font-size="4" fill="${T.tx}" text-anchor="middle">${legend}</text></svg>`;
  }
  if(c.type==='line'){
    const pts=rows.map((r,i)=>[n<2?50:6+i*88/(n-1),90-Math.max(0,r.value)/max*78]);
    return `<svg viewBox="0 0 100 100" width="100%" height="100%"><polyline points="${pts.map(p=>p.join(',')).join(' ')}" fill="none" stroke="${T.ac}" stroke-width="1.2"/>`+
      rows.map((r,i)=>`<circle cx="${pts[i][0]}" cy="${pts[i][1]}" r="1.4" fill="${T.ac}"/><text x="${pts[i][0]}" y="${pts[i][1]-3}" font-size="4" fill="${T.tx}" text-anchor="middle">${esc(r.value)}</text><text x="${pts[i][0]}" y="98" font-size="4" fill="${T.tx}" text-anchor="middle">${esc(r.label)}</text>`).join('')+'</svg>';
  }
  const bw=88/n;
  return `<svg viewBox="0 0 100 100" width="100%" height="100%">`+rows.map((r,i)=>{
    const h=Math.max(0,r.value)/max*78,x=6+i*bw+bw*.15;
    return `<rect x="${x}" y="${90-h}" width="${bw*.7}" height="${h}" fill="${T.ac}"/><text x="${x+bw*.35}" y="${88-h}" font-size="4" fill="${T.tx}" text-anchor="middle">${esc(r.value)}</text><text x="${x+bw*.35}" y="98" font-size="4" fill="${T.tx}" text-anchor="middle">${esc(r.label)}</text>`;
  }).join('')+'</svg>';
}
function drawChart(c,T,r){
  const rows=parseChart(c.data);if(!rows.length)return;
  const W=1920,H=1080,x=r.x*W/100,y=r.y*H/100,w=r.w*W/100,h=r.h*H/100,n=rows.length;
  const max=Math.max(...rows.map(q=>Math.max(0,q.value)),1);
  g.save();g.font='500 30px '+T.font;g.fillStyle=T.tx;g.textAlign='center';
  if(c.type==='pie'){
    const cx=x+w/2,cy=y+(h-90)/2,R=Math.min(w,h-90)/2.2;
    const tot=rows.reduce((a,q)=>a+Math.max(0,q.value),0)||1;let a0=-Math.PI/2;
    rows.forEach((q,i)=>{const a1=a0+Math.max(0,q.value)/tot*2*Math.PI;g.fillStyle=PIE[i%PIE.length];g.beginPath();g.moveTo(cx,cy);g.arc(cx,cy,R,a0,a1);g.closePath();g.fill();a0=a1;});
    g.fillStyle=T.tx;g.textBaseline='bottom';g.fillText(rows.map(q=>q.label+' '+q.value).join('   ·   '),x+w/2,y+h,w);
  }else if(c.type==='line'){
    const base=y+h-70,ph=h-140;
    const pts=rows.map((q,i)=>[n<2?x+w/2:x+40+i*(w-80)/(n-1),base-Math.max(0,q.value)/max*ph]);
    g.strokeStyle=T.ac;g.lineWidth=6;g.beginPath();pts.forEach((p,i)=>i?g.lineTo(p[0],p[1]):g.moveTo(p[0],p[1]));g.stroke();
    rows.forEach((q,i)=>{g.fillStyle=T.ac;g.beginPath();g.arc(pts[i][0],pts[i][1],9,0,7);g.fill();g.fillStyle=T.tx;g.textBaseline='bottom';g.fillText(String(q.value),pts[i][0],pts[i][1]-16);g.textBaseline='top';g.fillText(q.label,pts[i][0],base+20,(w-80)/Math.max(1,n));});
  }else{
    const base=y+h-70,ph=h-140,bw=w/n;
    rows.forEach((q,i)=>{const bh=Math.max(0,q.value)/max*ph,bx=x+i*bw+bw*.15;
      g.fillStyle=T.ac;g.fillRect(bx,base-bh,bw*.7,bh);
      g.fillStyle=T.tx;g.textBaseline='bottom';g.fillText(String(q.value),bx+bw*.35,base-bh-8);
      g.textBaseline='top';g.fillText(q.label,bx+bw*.35,base+20,bw*.9);});
  }
  g.restore();
}
// Editor: chart type, data, and side of the slide
function saveChart(){
  const s=P.slides[cur];if(!s)return;
  const d=$('#cdata').value;
  if(!parseChart(d).length)delete s.chart;
  else s.chart={type:$('#ctype').value,data:d,pos:$('#cpos').value};
  save();renderDeck();
}
$('#ctype').onchange=saveChart;$('#cpos').onchange=saveChart;$('#cdata').oninput=saveChart;

// ---------- tables, extra fonts, image cropping, undo ----------
// Theme copy with the chosen font applied everywhere (preview, video, PowerPoint)
function themeFor(){const T={...(TH[P.theme]||TH.midnight)};if(P.font){T.font=`'${P.font}',sans-serif`;T.pf=P.font;}return T;}
// Table: one row per line, cells separated by |; the first row is the header
function parseTable(t){return lines(t).map(l=>l.split('|').map(c=>c.trim()));}
function tableHTML(tb,T){
  const rows=parseTable(tb.data);if(!rows.length)return'';
  return `<table class="tbl" style="border-color:${T.tx}"><thead><tr>${rows[0].map(c=>`<th style="background:${T.ac};color:${T.bg1}">${esc(c)}</th>`).join('')}</tr></thead><tbody>${rows.slice(1).map(r=>`<tr>${r.map(c=>`<td style="background:${T.card}">${esc(c)}</td>`).join('')}</tr>`).join('')}</tbody></table>`;
}
function drawTable(tb,T,r){
  const rows=parseTable(tb.data);if(!rows.length)return;
  const W=1920,H=1080,x=r.x*W/100,y=r.y*H/100,w=r.w*W/100,h=r.h*H/100;
  const cols=Math.max(...rows.map(q=>q.length)),rh=Math.min(110,h/rows.length),cw=w/cols;
  g.save();g.font='500 34px '+T.font;g.textBaseline='middle';
  rows.forEach((row,ri)=>row.forEach((c,ci)=>{
    const cx=x+ci*cw,cy=y+ri*rh;
    g.fillStyle=ri===0?T.ac:T.card;g.fillRect(cx,cy,cw,rh);
    g.globalAlpha=.35;g.strokeStyle=T.tx;g.lineWidth=2;g.strokeRect(cx,cy,cw,rh);g.globalAlpha=1;
    g.fillStyle=ri===0?T.bg1:T.tx;g.fillText(c,cx+16,cy+rh/2,cw-32);
  }));
  g.restore();
}
function saveTable(){
  const s=P.slides[cur];if(!s)return;
  const d=$('#tdata').value;
  if(!parseTable(d).length)delete s.table;else s.table={data:d,pos:$('#tpos').value};
  save();renderDeck();
}
$('#tdata').oninput=saveTable;$('#tpos').onchange=saveTable;
// Image cropping: zoom (1 to 3) and focus point (x, y in %). The same crop is used in preview, video and PowerPoint.
function saveCrop(){
  const s=P.slides[cur];if(!s||!s.img)return;
  s.img.crop={z:+$('#izoom').value,x:+$('#ifx').value,y:+$('#ify').value};
  save();renderDeck();
}
$('#izoom').oninput=saveCrop;$('#ifx').oninput=saveCrop;$('#ify').oninput=saveCrop;
// Cropped JPEG for PowerPoint, matching the on-screen crop and the image's frame shape
async function cropData(img,r){
  const data=await blobUrl(`${API}?a=file&id=${img.id}`);if(!data)return null;
  const im=await new Promise(res=>{const e=new Image();e.onload=()=>res(e);e.onerror=()=>res(null);e.src=data;});
  if(!im)return null;
  const cz=img.crop||{z:1,x:50,y:50},asp=(r.w*1920)/(r.h*1080);
  const W=1600,H=Math.round(W/asp);
  const c=document.createElement('canvas');c.width=W;c.height=H;
  const x=c.getContext('2d');
  const sc=Math.max(W/im.naturalWidth,H/im.naturalHeight),sw=W/sc/cz.z,sh=H/sc/cz.z;
  x.drawImage(im,(im.naturalWidth-sw)*cz.x/100,(im.naturalHeight-sh)*cz.y/100,sw,sh,0,0,W,H);
  return c.toDataURL('image/jpeg',0.9);
}
// Extra fonts: the font menu overrides the theme font
$('#fnt').onchange=e=>{P.font=e.target.value;save();renderDeck();};
// Undo: each editing pause (more than 0.8 s) is one step; Ctrl+Z or the Undo button goes back one step
function undo(){
  if(!HIST.length){status('Nothing to undo.');return;}
  restoring=true;P=JSON.parse(HIST.pop());save();restoring=false;
  cur=Math.max(0,Math.min(cur,P.slides.length-1));
  renderAll();status('Undone.');
}
$('#undoBtn').onclick=undo;
document.addEventListener('keydown',e=>{
  if((e.ctrlKey||e.metaKey)&&!e.shiftKey&&e.key.toLowerCase()==='z'&&!/INPUT|TEXTAREA|SELECT/.test(e.target.tagName)&&!e.target.isContentEditable){e.preventDefault();undo();}
});

// ---------- extensions: Markdown import, captions (SRT), thumbnail (PNG), brand kit ----------
function download(name,data,type){const a=document.createElement('a');a.href=URL.createObjectURL(new Blob([data],{type}));a.download=name;document.body.appendChild(a);a.click();a.remove();}
// Import a .md file made by "Export .md": reads the title and each "### n. heading (Type)" section
function parseMarkdown(md){
  md=md.replace(/\r/g,'');
  const head=md.split('\n## Slides')[0];
  const t=head.match(/^# (.+)$/m);
  const parts=head.split(/^### /m).slice(1);
  const sections=parts.map(p=>{
    const nl=p.indexOf('\n');const title=p.slice(0,nl).trim(),body=p.slice(nl+1);
    const say=(body.split('**What I say:**')[1]||'').split('**What shows on screen:**')[0].trim();
    const screen=(body.split('**What shows on screen:**')[1]||'').trim();
    const m=title.match(/^\d+\.\s*(.*?)\s*\(([^()]+)\)\s*$/);
    return{heading:m?m[1]:title.replace(/^\d+\.\s*/,''),type:m&&TYPES.includes(m[2])?m[2]:'Concept Explanation',say,screen};
  });
  return{title:t?t[1].trim():null,sections};
}
$('#mdTrigger').onclick=()=>$('#mdin').click();
$('#mdin').onchange=async e=>{
  const f=e.target.files[0];if(!f)return;
  try{
    const r=parseMarkdown(await f.text());
    if(r.title)P.title=r.title;
    r.sections.forEach(s=>P.sections.push({id:uid(),...s}));
    save();renderAll();
    status(`Imported ${r.sections.length} section(s) from Markdown. Click Generate Slides to rebuild the deck.`);
  }catch(err){status('Could not read this Markdown file: '+err.message);}
  e.target.value='';
};
// Captions: SRT file, timed from the script (about 140 words per minute), 10 words per caption line
function srtTime(sec){
  const ms=Math.round(sec*1000),h=Math.floor(ms/3600000),m=Math.floor(ms%3600000/60000),x=Math.floor(ms%60000/1000),r=ms%1000;
  const p=(n,k=2)=>String(n).padStart(k,'0');
  return `${p(h)}:${p(m)}:${p(x)},${p(r,3)}`;
}
function buildSRT(){
  let t=0,i=1,out='';
  for(const s of P.sections){
    const dur=Math.max(2,words(s.say)/140*60);
    const w=(s.say||'').trim().split(/\s+/).filter(Boolean);
    const chunks=[];for(let k=0;k<w.length;k+=10)chunks.push(w.slice(k,k+10).join(' '));
    const per=chunks.length?dur/chunks.length:0;
    chunks.forEach((c,k)=>{out+=`${i++}\n${srtTime(t+k*per)} --> ${srtTime(t+(k+1)*per)}\n${c}\n\n`;});
    t+=dur;
  }
  return out;
}
$('#srtBtn').onclick=()=>{
  const srt=buildSRT();
  if(!srt){status('Add narration text first.');return;}
  download(safe(P.title)+'.srt',srt,'text/plain');
  status('Captions (.srt) downloaded. Upload them in YouTube Studio under Subtitles.');
};
// Brand kit: theme, font, handle and watermark setting, saved in this browser
const BRAND_KEY='ecs-brand';
$('#brandSave').onclick=()=>{
  localStorage.setItem(BRAND_KEY,JSON.stringify({theme:P.theme,font:P.font||'',handle:P.handle,watermark:!!P.watermark}));
  status('Brand kit saved in this browser.');
};
$('#brandApply').onclick=()=>{
  let b=null;try{b=JSON.parse(localStorage.getItem(BRAND_KEY)||'null');}catch(e){}
  if(!b){status('No brand kit saved yet. Set the theme, font and handle, then click Save brand kit.');return;}
  Object.assign(P,{theme:b.theme,font:b.font,handle:b.handle,watermark:b.watermark});
  save();renderAll();status('Brand kit applied to this project.');
};
// Thumbnail: 1280x720 PNG with the project title, the first image in the deck, and your handle
$('#thumbBtn').onclick=async()=>{
  const c=document.createElement('canvas');c.width=1280;c.height=720;const x=c.getContext('2d');
  const T=themeFor();
  const gr=x.createLinearGradient(0,0,1280,720);gr.addColorStop(0,T.bg1);gr.addColorStop(1,T.bg2);
  x.fillStyle=gr;x.fillRect(0,0,1280,720);
  const src=P.slides.find(s=>s.img);
  let im=null;
  if(src)im=await new Promise(res=>{const e=new Image();e.onload=()=>res(e);e.onerror=()=>res(null);e.src=`${API}?a=file&id=${src.img.id}`;});
  const textW=im?600:1140;
  x.fillStyle=T.h;x.font=`800 84px ${T.font}`;x.textBaseline='top';
  let y=110,line='';
  for(const w of (P.title||'').split(' ')){const k=line?line+' '+w:w;if(x.measureText(k).width>textW&&line){x.fillText(line,60,y);y+=100;line=w;}else line=k;}
  x.fillText(line,60,y);
  if(im){
    const dx=680,dy=60,dw=540,dh=600,sc=Math.max(dw/im.naturalWidth,dh/im.naturalHeight),sw=dw/sc,sh=dh/sc;
    x.drawImage(im,(im.naturalWidth-sw)/2,(im.naturalHeight-sh)/2,sw,sh,dx,dy,dw,dh);
  }
  if(P.watermark){x.font=`600 36px ${T.font}`;x.fillStyle=T.tx;x.fillText(P.handle||'',60,650);}
  c.toBlob(b=>{
    const a=document.createElement('a');a.href=URL.createObjectURL(b);a.download=safe(P.title)+'-thumbnail.png';
    document.body.appendChild(a);a.click();a.remove();
    status('Thumbnail (1280×720 PNG) downloaded.');
  },'image/png');
};

// ---------- video export: MP4 via WebCodecs (fast path), real-time recording as fallback ----------
const VW=1920,VH=1080,FPS=30,VIDEO_BPS=2500000,AUDIO_BPS=128000,OUT_SR=48000;
const sleepMs=ms=>new Promise(r=>setTimeout(r,ms));
let muxP=null;
function loadMuxer(){
  if(window.Mp4Muxer)return Promise.resolve();
  if(!muxP)muxP=new Promise((res,rej)=>{
    const s=document.createElement('script');s.src='vendor/mp4-muxer.js';s.onload=res;
    s.onerror=()=>{muxP=null;rej(new Error('Video encoder file vendor/mp4-muxer.js is missing on the server.'));};
    document.head.appendChild(s);
  });
  return muxP;
}
async function pickCodecs(sr){
  if(!window.VideoEncoder||!window.AudioEncoder||!window.VideoFrame||!window.AudioData)return null;
  let video=null,audio=null;
  for(const c of [{codec:'avc1.640028',mux:'avc'},{codec:'avc1.4d0028',mux:'avc'},{codec:'avc1.42001f',mux:'avc'},{codec:'vp09.00.31.08',mux:'vp9'}]){
    try{if((await VideoEncoder.isConfigSupported({codec:c.codec,width:VW,height:VH,bitrate:VIDEO_BPS,framerate:FPS})).supported){video=c;break;}}catch(e){}
  }
  for(const c of [{codec:'mp4a.40.2',mux:'aac',sr},{codec:'opus',mux:'opus',sr:48000}]){
    try{if((await AudioEncoder.isConfigSupported({codec:c.codec,sampleRate:c.sr,numberOfChannels:1,bitrate:AUDIO_BPS})).supported){audio=c;break;}}catch(e){}
  }
  return video&&audio?{video,audio}:null;
}
async function encodeMp4(drawAt,pcm,codecs,duration,onProgress){
  await loadMuxer();
  const cvc=codecs.video,ca=codecs.audio;
  const target=new window.Mp4Muxer.ArrayBufferTarget();
  const muxer=new window.Mp4Muxer.Muxer({target,fastStart:'in-memory',
    video:{codec:cvc.mux,width:VW,height:VH},
    audio:{codec:ca.mux,numberOfChannels:1,sampleRate:ca.sr}});
  let err=null;
  const ve=new VideoEncoder({output:(c,m)=>muxer.addVideoChunk(c,m),error:e=>{err=e;}});
  ve.configure({codec:cvc.codec,width:VW,height:VH,bitrate:VIDEO_BPS,framerate:FPS});
  const ae=new AudioEncoder({output:(c,m)=>muxer.addAudioChunk(c,m),error:e=>{err=e;}});
  ae.configure({codec:ca.codec,sampleRate:ca.sr,numberOfChannels:1,bitrate:AUDIO_BPS});
  let aPos=0;
  const pumpAudio=untilSec=>{
    const end=Math.min(pcm.length,Math.ceil(untilSec*ca.sr));
    while(aPos<end){
      const n=Math.min(4096,pcm.length-aPos);
      const ad=new AudioData({format:'f32-planar',sampleRate:ca.sr,numberOfFrames:n,numberOfChannels:1,timestamp:Math.round(aPos/ca.sr*1e6),data:pcm.slice(aPos,aPos+n)});
      ae.encode(ad);ad.close();aPos+=n;
    }
  };
  const N=Math.ceil(duration*FPS);
  for(let i=0;i<N;i++){
    if(err)throw err;
    drawAt(i/FPS);
    const vf=new VideoFrame(cv,{timestamp:Math.round(i*1e6/FPS),duration:Math.round(1e6/FPS)});
    ve.encode(vf,{keyFrame:i%(FPS*2)===0});vf.close();
    pumpAudio((i+1)/FPS+0.25);
    while(ve.encodeQueueSize>10||ae.encodeQueueSize>40){await sleepMs(4);if(err)throw err;}
    if(i%10===0){onProgress(i/N);await sleepMs(0);}
  }
  pumpAudio(Infinity);
  await ve.flush();await ae.flush();
  if(err)throw err;
  muxer.finalize();ve.close();ae.close();
  return new Blob([target.buffer],{type:'video/mp4'});
}
async function recordLive(drawAt,pcm,sr,duration,onProgress){
  if(!window.MediaRecorder)throw new Error('This browser cannot record video. Use Chrome, Edge or Safari.');
  const ac=new (window.AudioContext||window.webkitAudioContext)();
  try{
    await ac.resume();
    const ab=ac.createBuffer(1,pcm.length,sr);ab.copyToChannel(pcm,0);
    const src=ac.createBufferSource();src.buffer=ab;
    const dest=ac.createMediaStreamDestination();src.connect(dest);src.connect(ac.destination);
    const stream=new MediaStream([...cv.captureStream(FPS).getVideoTracks(),...dest.stream.getAudioTracks()]);
    const mime=['video/mp4;codecs=avc1.640028,mp4a.40.2','video/mp4','video/webm;codecs=vp9,opus','video/webm'].find(m=>MediaRecorder.isTypeSupported(m))||'';
    const rec=new MediaRecorder(stream,Object.assign({videoBitsPerSecond:VIDEO_BPS,audioBitsPerSecond:AUDIO_BPS},mime?{mimeType:mime}:{}));
    const chunks=[];rec.ondataavailable=e=>{if(e.data&&e.data.size)chunks.push(e.data);};
    const stopped=new Promise(r=>rec.onstop=r);
    rec.start(1000);
    const start=ac.currentTime+0.15;src.start(start);
    await new Promise(res=>{
      const iv=setInterval(()=>{
        const t=Math.max(0,ac.currentTime-start);
        drawAt(t);onProgress(Math.min(1,t/duration));
        if(t>=duration){clearInterval(iv);res();}
      },1000/FPS);
    });
    await sleepMs(250);rec.stop();await stopped;
    const type=(rec.mimeType||mime||'video/webm').split(';')[0];
    return{blob:new Blob(chunks,{type}),ext:type.includes('mp4')?'mp4':'webm'};
  }finally{try{ac.close();}catch(e){}}
}
async function timeline(){
  if(P.rec&&P.rec.assetId){
    const r=await fetch(API+'?a=file&id='+encodeURIComponent(P.rec.assetId));
    const narr=r.ok?await actx.decodeAudioData(await r.arrayBuffer()):null;
    const items=[];
    for(const sg of P.rec.segs){const sl=P.slides.find(x=>x.id===sg.sid);if(sl)items.push({s:sl,buf:null,start:sg.s,dur:sg.e-sg.s});}
    const end=items.length?items[items.length-1].start+items[items.length-1].dur:0;
    return{items,total:Math.max(P.rec.total,end),narr};
  }
  const items=[];let t=0;
  for(const s of P.slides){
    const sec=P.sections.find(x=>x.id===s.sid);let buf=null;
    if(sec&&sec.assetId){
      const r=await fetch(API+'?a=file&id='+encodeURIComponent(sec.assetId));
      if(r.ok)buf=await actx.decodeAudioData(await r.arrayBuffer());
    }
    const dur=buf?buf.duration+0.6:Math.max(4,words(sec?sec.say:'')/140*60+1.5);
    items.push({s,buf,start:t,dur});t+=dur;
  }
  return{items,total:t};
}
async function exportVideo(){
  if(!P.slides.length)generate();
  if(!P.slides.length){status('Add sections first.');return;}
  const btn=$('#vid');btn.disabled=true;
  if(document.fonts&&P.font)await document.fonts.load('40px "'+P.font+'"');
  try{
    actx=actx||new (window.AudioContext||window.webkitAudioContext)();
    status('Preparing audio…');
    const tl=await timeline();
    await preloadImages(tl.items);
    const duration=tl.total+0.5;
    // Mix all narration and music offline, faster than real time
    const off=new OfflineAudioContext(1,Math.ceil(duration*OUT_SR),OUT_SR);
    tl.items.forEach(it=>{if(it.buf){const src=off.createBufferSource();src.buffer=it.buf;src.connect(off.destination);src.start(it.start);}});
    if(tl.narr){const ns=off.createBufferSource();ns.buffer=tl.narr;ns.connect(off.destination);ns.start(0);}
    if(P.musicId){
      const r=await fetch(API+'?a=file&id='+encodeURIComponent(P.musicId));
      if(r.ok){
        const mb=await actx.decodeAudioData(await r.arrayBuffer());
        const src=off.createBufferSource(),gn=off.createGain();
        src.buffer=mb;src.loop=true;gn.gain.value=0.15;
        src.connect(gn);gn.connect(off.destination);src.start(0);src.stop(duration);
      }
    }
    const pcm=(await off.startRendering()).getChannelData(0);
    const drawAt=t=>frameAt(tl,t);
    let blob=null,ext='mp4',note='';
    const codecs=await pickCodecs(OUT_SR);
    if(codecs){
      try{
        status('Making the video (faster than real time)…');
        blob=await encodeMp4(drawAt,pcm,codecs,duration,f=>status(`Making the video… ${Math.round(f*100)}%`));
      }catch(e){console.warn(e);note='Fast encoder failed ('+(e&&e.message?e.message:e)+'), so it recorded in real time. ';}
    }else note='This browser has no fast encoder, so it recorded in real time. ';
    if(!blob){
      const r=await recordLive(drawAt,pcm,OUT_SR,duration,f=>status(`Recording in real time… ${Math.round(f*100)}% (keep this tab in front)`));
      blob=r.blob;ext=r.ext;
      if(ext==='webm'){
        status('Converting WebM to MP4 on the server…');
        try{
          const fd=new FormData();fd.append('video',blob,'video.webm');
          const rr=await fetch(API+'?a=convert',{method:'POST',body:fd});
          if(rr.ok){blob=await rr.blob();ext='mp4';}
          else{const j=await rr.json().catch(()=>({}));note=(j.error||'Server conversion unavailable.')+' ';}
        }catch(e){note='Server conversion unavailable. ';}
      }
    }
    const a=document.createElement('a');a.href=URL.createObjectURL(blob);a.download=safe(P.title)+'.'+ext;
    document.body.appendChild(a);a.click();a.remove();
    status(`Done: ${fmt(duration)} ${ext.toUpperCase()} video downloaded. ${note}`.trim());
  }catch(err){status('Video export failed: '+err.message);}
  finally{btn.disabled=false;}
}

// ---------- imports: text is split so every slide holds only what fits ----------
// Adds one or more sections for a page/slide. Returns how many were added.
function addPacked(label,title,body,notes,first){
  const clean=t=>String(t).replace(/\|/g,'/').replace(/\s+/g,' ').trim();
  title=clean(title||'').slice(0,56);
  body=body.map(clean).filter(Boolean);
  const head=title?`${label}: ${title}`:label,cont=`${title||label} (cont.)`;
  const chunks=packBullets(head.length>=cont.length?head:cont,body);
  chunks.forEach((c,k)=>{
    P.sections.push({id:uid(),type:(first===0&&k===0)?'Hook':'Concept Explanation',
      heading:k===0?head:cont,
      say:(k===0&&notes)?notes:c.map(l=>/[.!?]$/.test(l)?l:l+'.').join(' '),
      screen:c.join('\n')});
  });
  return chunks.length;
}

// ---------- PDF import ----------
if(window.pdfjsLib)pdfjsLib.GlobalWorkerOptions.workerSrc='https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js';
// Joins wrapped lines back into paragraphs using line gaps, font size and bullet marks
function pdfParas(tc){
  const its=tc.items.filter(it=>it.str.trim()).map(it=>({s:it.str,x:it.transform[4],y:it.transform[5],h:it.height||Math.abs(it.transform[3])||10}));
  its.sort((a,b)=>b.y-a.y||a.x-b.x);
  const rows=[];
  for(const it of its){const r=rows[rows.length-1];if(r&&Math.abs(r.y-it.y)<Math.max(3,r.h*.35))r.p.push(it);else rows.push({y:it.y,h:it.h,p:[it]});}
  rows.forEach(r=>{r.p.sort((a,b)=>a.x-b.x);r.t=r.p.map(p=>p.s).join(' ').replace(/\s+/g,' ').trim();r.h=Math.max(...r.p.map(p=>p.h));});
  const rr=rows.filter(r=>r.t);if(!rr.length)return[];
  const gaps=rr.slice(1).map((r,i)=>rr[i].y-r.y).filter(g=>g>0).sort((a,b)=>a-b),med=gaps.length?gaps[gaps.length>>1]:12;
  const maxLen=Math.max(1,...rr.map(r=>r.t.length));
  const BUL=/^\s*([•●▪■◦·‣*–—-]|\(?\d{1,2}[.)])\s+/,STRIP=/^\s*([•●▪■◦·‣*–—]|-)\s+/;
  const paras=[];let cur=null;
  rr.forEach((r,i)=>{
    const prev=rr[i-1],txt=r.t.replace(STRIP,'');
    const brk=!cur||(prev.y-r.y)>med*1.45||BUL.test(r.t)||Math.abs(r.h-prev.h)>1.5||(/[.!?:]$/.test(prev.t)&&prev.t.length<maxLen*.65);
    if(brk){cur={t:txt};paras.push(cur);}
    else cur.t=/[-‐]$/.test(cur.t)?cur.t.slice(0,-1)+txt:cur.t+' '+txt;
  });
  return paras.map(p=>p.t.replace(/\s+/g,' ').trim()).filter(Boolean);
}
$('#pdf').onchange=async e=>{
  const f=e.target.files[0];if(!f)return;
  if(!window.pdfjsLib){status('PDF reader did not load. Check your connection and retry.');return;}
  status('Reading PDF…');
  try{
    const doc=await pdfjsLib.getDocument({data:await f.arrayBuffer()}).promise;
    await warmFonts();
    let added=0,emptyPages=0;
    for(let n=1;n<=doc.numPages;n++){
      const pg=await doc.getPage(n);const body=pdfParas(await pg.getTextContent());
      if(!body.length){emptyPages++;continue;}
      let title='';
      if(body.length>1&&body[0].length<=70&&!/[.!?]$/.test(body[0]))title=body.shift();
      added+=addPacked(`Page ${n}`,title,body,'',added);
      if(n%5===0){status(`Reading PDF… page ${n} of ${doc.numPages}`);await new Promise(r=>setTimeout(r));}
    }
    save();renderSections();updStats();generate();
    status(added?`Imported ${doc.numPages-emptyPages} page(s) as ${added} slide(s); long text was split so it fits.`+(emptyPages?` ${emptyPages} page(s) had no selectable text and were skipped.`:'')+' Rewrite the narration before recording.':'No selectable text found. Scanned PDFs need OCR first.');
  }catch(err){status('Could not read this PDF: '+err.message);}
  e.target.value='';
};

// ---------- PowerPoint import (.pptx) ----------
const NS_A='http://schemas.openxmlformats.org/drawingml/2006/main';
const xmlDoc=s=>new DOMParser().parseFromString(s,'application/xml');
const pText=p=>Array.from(p.getElementsByTagNameNS(NS_A,'t')).map(t=>t.textContent).join('').replace(/\s+/g,' ').trim();
// Text of each paragraph in a notes page, in reading order; skips slide-number-only lines
function pptParas(doc){return Array.from(doc.getElementsByTagNameNS(NS_A,'p')).map(pText).filter(t=>t&&!/^\d+$/.test(t));}
// Title placeholder -> title; every other text shape and table row -> body lines
function pptSlide(doc){
  let title='';const body=[];
  const SKIP=['sldNum','ftr','dt','hdr'];
  for(const sp of Array.from(doc.getElementsByTagNameNS('*','sp'))){
    const ph=sp.getElementsByTagNameNS('*','ph')[0],type=ph?(ph.getAttribute('type')||'body'):'';
    if(SKIP.includes(type))continue;
    const ps=Array.from(sp.getElementsByTagNameNS(NS_A,'p')).map(pText).filter(t=>t&&!/^\d+$/.test(t));
    if(!ps.length)continue;
    if(/title/i.test(type)&&!title)title=ps.join(' ');else body.push(...ps);
  }
  for(const tr of Array.from(doc.getElementsByTagNameNS(NS_A,'tr'))){
    const row=Array.from(tr.getElementsByTagNameNS(NS_A,'tc')).map(pText).filter(Boolean).join(' – ');
    if(row)body.push(row);
  }
  if(!title&&body.length>1&&body[0].length<=70&&!/[.!?]$/.test(body[0]))title=body.shift();
  return{title,body};
}
$('#pptxTrigger').onclick=()=>$('#pptx').click();
$('#pptx').onchange=async e=>{
  const f=e.target.files[0];if(!f)return;
  if(!window.JSZip){status('PowerPoint reader did not load. Check your connection and reload the page.');return;}
  status('Reading PowerPoint…');
  try{
    const zip=await JSZip.loadAsync(await f.arrayBuffer());
    await warmFonts();
    const relMap={};
    Array.from(xmlDoc(await zip.file('ppt/_rels/presentation.xml.rels').async('string')).getElementsByTagName('Relationship'))
      .forEach(r=>relMap[r.getAttribute('Id')]=r.getAttribute('Target'));
    const order=Array.from(xmlDoc(await zip.file('ppt/presentation.xml').async('string')).getElementsByTagNameNS('*','sldId'))
      .map(n=>relMap[n.getAttribute('r:id')]).filter(Boolean);
    let slideNo=0,added=0,empty=0;
    for(const target of order){
      slideNo++;
      const path='ppt/'+target.replace(/^\/?ppt\//,'');
      const sf=zip.file(path);if(!sf)continue;
      const {title,body}=pptSlide(xmlDoc(await sf.async('string')));
      let notes='';
      const rf=zip.file(path.replace('slides/','slides/_rels/')+'.rels');
      if(rf){
        const nt=Array.from(xmlDoc(await rf.async('string')).getElementsByTagName('Relationship'))
          .map(r=>r.getAttribute('Target')).find(t=>t&&t.includes('notesSlide'));
        const nf=nt&&zip.file('ppt/notesSlides/'+nt.split('/').pop());
        if(nf)notes=pptParas(xmlDoc(await nf.async('string'))).join('. ');
      }
      if(!title&&!body.length){empty++;continue;}
      added+=addPacked(`Slide ${slideNo}`,title,body,notes,added);
      if(slideNo%5===0){status(`Reading PowerPoint… slide ${slideNo} of ${order.length}`);await new Promise(r=>setTimeout(r));}
    }
    save();renderSections();updStats();generate();
    status(added?`Imported ${order.length-empty} slide(s) as ${added} slide(s); long text was split so it fits.`+(empty?` ${empty} slide(s) had no text and were skipped.`:'')+' Rewrite narration if needed.':'No text found in this PowerPoint.');
  }catch(err){status('Could not read this PowerPoint: '+err.message+' (Only .pptx files are supported, not .ppt or .key.)');}
  e.target.value='';
};

// ---------- narration recording: your voice + the slide changes you make ----------
const REC={on:false,mr:null,chunks:[],t0:0,ev:[],stream:null,mime:'audio/webm'};
async function startRec(){
  if(!P.slides.length)generate();
  if(!P.slides.length){status('Add sections first.');return;}
  if(!navigator.mediaDevices||!window.MediaRecorder){status('Recording needs a modern browser with microphone access.');return;}
  let stream;
  try{stream=await navigator.mediaDevices.getUserMedia({audio:true});}
  catch(e){status('Microphone blocked. Allow microphone access in the browser and try again.');return;}
  REC.stream=stream;REC.chunks=[];
  const mime=['audio/webm;codecs=opus','audio/webm','audio/mp4'].find(m=>MediaRecorder.isTypeSupported(m))||'';
  REC.mr=new MediaRecorder(stream,Object.assign({audioBitsPerSecond:64000},mime?{mimeType:mime}:{}));
  REC.mr.ondataavailable=e=>{if(e.data.size)REC.chunks.push(e.data);};
  REC.mime=REC.mr.mimeType||mime||'audio/webm';
  REC.mr.start(1000);
  REC.t0=performance.now();REC.ev=[{t:0,i:0}];REC.on=true;
  pIdx=0;$('#pres').classList.add('on');drawPres();
  $('#recDot').style.display='inline';
  status('Recording. Move through the slides with the arrow keys. Press Esc to stop and save.');
}
async function stopRec(){
  if(!REC.on)return;
  REC.on=false;
  const total=(performance.now()-REC.t0)/1000;
  const stopped=new Promise(r=>REC.mr.onstop=r);
  REC.mr.stop();await stopped;
  REC.stream.getTracks().forEach(t=>t.stop());
  $('#recDot').style.display='none';
  // Each navigation starts a segment that lasts until the next navigation (or the end)
  const segs=[];
  REC.ev.forEach((ev,k)=>{
    const e=k+1<REC.ev.length?REC.ev[k+1].t:total;
    const sl=P.slides[ev.i];
    if(sl&&e-ev.t>=0.05)segs.push({sid:sl.id,s:ev.t,e});
  });
  const type=REC.mime.split(';')[0];
  const blob=new File(REC.chunks,'narration.'+(type.includes('mp4')?'m4a':'webm'),{type});
  status('Saving your narration…');
  try{
    const j=await uploadFile('narration','',blob);
    if(P.rec&&P.rec.assetId)await deleteAsset(P.rec.assetId);
    P.rec={assetId:j.id,total,segs};save();
    status(`Narration saved (${fmt(total)}). Export Video now follows your recorded slide changes.`);
  }catch(err){status('Could not save narration: '+err.message);}
}
$('#recBtn').onclick=startRec;
$('#recClr').onclick=async()=>{if(!P.rec)return;await deleteAsset(P.rec.assetId);P.rec=null;save();status('Narration cleared. Video will use automatic timing again.');};

// ---------- YouTube + Markdown ----------
function ytData(){
  let t=0;
  const chap=P.sections.map(s=>{const l=fmt(t)+' '+(s.heading||s.type);t+=words(s.say)/140*60;return l;}).join('\n');
  const tk=P.sections.find(s=>s.type==='Key Takeaway');
  const sum=`${P.title}\n\nIn this video: ${P.sections.map(s=>s.heading||s.type).join(', ')}.`+(tk&&tk.say?`\n\nKey takeaway: ${tk.say}`:'');
  return{chap,sum};
}
function openYt(){const d=ytData();$('#chap').value=d.chap;$('#sum').value=d.sum;$('#yt').classList.add('on');}
async function copyTxt(id,btn){
  const el=$(id),label=btn.textContent;
  try{await navigator.clipboard.writeText(el.value);}catch(e){el.select();document.execCommand('copy');}
  btn.innerHTML=IC('check')+' Copied';setTimeout(()=>btn.textContent=label,1500);
}
function exportMd(){
  let o=`# ${P.title}\n\nEstimated length: ${fmt(totalSec())} (140 wpm)\n\n## Script\n\n`;
  P.sections.forEach((s,i)=>{o+=`### ${i+1}. ${s.heading||s.type} (${s.type})\n\n**What I say:**\n${s.say}\n\n**What shows on screen:**\n${s.screen}\n\n`;});
  o+=`## Slides\n\n`;
  P.slides.forEach((s,i)=>{o+=`### Slide ${i+1}: ${s.title} [${s.layout}]\n\n${s.body}\n\n`;});
  o+=`## YouTube Chapters\n\n${ytData().chap}\n`;
  const a=document.createElement('a');a.href=URL.createObjectURL(new Blob([o],{type:'text/markdown'}));a.download=safe(P.title)+'.md';
  document.body.appendChild(a);a.click();a.remove();
}

async function blobUrl(url){
  try{const b=await (await fetch(url)).blob();return await new Promise(r=>{const fr=new FileReader();fr.onload=()=>r(fr.result);fr.readAsDataURL(b);});}
  catch(e){return null;}
}
// ---------- PowerPoint export (16:9: text, shapes, arrows, images) ----------
async function exportPptx(){
  if(!window.PptxGenJS){status('PowerPoint export did not load. Check your connection and reload.');return;}
  if(!P.slides.length){status('Generate slides first.');return;}
  status('Building PowerPoint…');
  try{
    const pp=new PptxGenJS();pp.layout='LAYOUT_WIDE';            // 13.33 x 7.5 inches
    const T=themeFor(),hx=c=>String(c).replace('#','');
    const ix=p=>p*13.333/100,iy=p=>p*7.5/100;
    for(const s of P.slides){
      const sl=pp.addSlide();
      sl.background={color:hx(T.bg1)};
      const reg=s.chart||s.table||s.img,left=!!(reg&&reg.pos==='left'),right=!!reg&&!left;
      const ox=left?7.4:0.6,cw=right?6.9:12.1;
      sl.addText(s.title||'',{x:ox,y:0.4,w:cw,h:1.1,fontFace:T.pf,fontSize:34,bold:true,color:hx(T.h)});
      const L=lines(s.body);
      if(s.layout==='compare'){
        const rows=L.map(l=>l.split('|').map(x=>x.trim()));const hasHead=rows[0]&&rows[0].length>1;
        const hd=hasHead?rows[0]:['Before','After'];const items=hasHead?rows.slice(1):rows;
        const half=(cw-0.3)/2;
        [0,1].forEach(i=>{
          const x=ox+i*(half+0.3);
          sl.addShape(pp.ShapeType.rect,{x,y:1.8,w:half,h:5.2,fill:{color:hx(T.cs)}});
          const runs=[{text:hd[i]||'',options:{bold:true,fontSize:22,color:hx(T.ac),breakLine:true}}];
          items.forEach(r=>runs.push({text:r[i]||'',options:{fontSize:17,color:hx(T.tx),breakLine:true}}));
          sl.addText(runs,{x:x+0.25,y:2.0,w:half-0.5,h:4.8,valign:'top',fontFace:T.pf});
        });
      }else if(s.layout==='code'){
        sl.addShape(pp.ShapeType.rect,{x:ox,y:1.7,w:cw,h:5.3,fill:{color:'0D1117'}});
        sl.addText(s.body,{x:ox+0.3,y:1.9,w:cw-0.6,h:4.9,fontFace:'Courier New',fontSize:17,color:'E6EDF3',valign:'top'});
      }else{
        sl.addText(L.map(l=>({text:l,options:{bullet:true,breakLine:true}})),{x:ox,y:1.8,w:cw,h:5.2,fontFace:T.pf,fontSize:22,color:hx(T.tx),valign:'top',paraSpaceAfter:10,fit:'shrink'});
      }
      if(s.img){
        const r=imgBox(s.img),data=await cropData(s.img,r);
        if(data)sl.addImage({data,x:ix(r.x),y:iy(r.y),w:ix(r.w),h:iy(r.h),sizing:{type:'cover',w:ix(r.w),h:iy(r.h)}});
      }
      if(s.chart&&parseChart(s.chart.data).length){
        const rows=parseChart(s.chart.data),rr=imgRect(s.chart.pos||'right'),pie=s.chart.type==='pie';
        const kind=pie?'pie':s.chart.type==='line'?'line':'bar';
        sl.addChart(pp.ChartType[kind],[{name:'Value',labels:rows.map(q=>q.label),values:rows.map(q=>q.value)}],
          {x:ix(rr.x),y:iy(rr.y),w:ix(rr.w),h:iy(rr.h),showLegend:pie,showValue:true,
           chartColors:pie?PIE.map(hx):[hx(T.ac)],catAxisLabelColor:hx(T.tx),valAxisLabelColor:hx(T.tx)});
      }
      (s.decos||[]).forEach(d=>{
        const x=ix(d.x),y=iy(d.y),w=ix(d.w),h=iy(d.h),c=hx(d.c||T.ac),rot=d.r||0;
        const ln={color:c,width:3},o={x,y,w,h,rotate:rot},fl=d.f?{fill:{color:c}}:{};
        if(d.k==='arrow')sl.addShape(pp.ShapeType.rightArrow,{...o,fill:{color:c}});
        else if(d.k==='circle')sl.addShape(pp.ShapeType.ellipse,{...o,line:ln,...fl});
        else if(d.k==='box')sl.addShape(pp.ShapeType.roundRect,{...o,line:ln,...fl});
        else if(d.k==='triangle')sl.addShape(pp.ShapeType.triangle,{...o,line:ln,...fl});
        else if(d.k==='star')sl.addShape(pp.ShapeType.star5,{...o,line:ln,...fl});
        else if(d.k==='line')sl.addShape(pp.ShapeType.line,{x,y:y+h/2,w,h:0,rotate:rot,line:ln});
        else if(d.k==='highlight')sl.addShape(pp.ShapeType.rect,{...o,fill:{color:c,transparency:65}});
        else if(d.k==='text'&&d.f)sl.addShape(pp.ShapeType.rect,{...o,fill:{color:c}});
        if(d.t)sl.addText(d.t,{x,y,w,h,rotate:rot,align:'center',valign:'middle',fontFace:T.pf,fontSize:decoFs(d)*9.6,color:hx(decoTc(d,T))});
      });
      if(s.table&&!s.chart&&parseTable(s.table.data).length){
        const rr=imgRect(s.table.pos||'right'),rows=parseTable(s.table.data);
        const hdr=rows[0].map(t=>({text:t,options:{bold:true,color:'FFFFFF',fill:{color:hx(T.ac)}}}));
        const body=rows.slice(1).map(r=>r.map(t=>({text:t,options:{color:hx(T.tx),fill:{color:hx(T.cs)}}})));
        sl.addTable([hdr,...body],{x:ix(rr.x),y:iy(rr.y),w:ix(rr.w),fontFace:T.pf,fontSize:14,border:{type:'solid',pt:0.75,color:hx(T.tx)}});
      }
      if(P.watermark)sl.addText(P.handle,{x:9.5,y:6.9,w:3.4,h:0.4,align:'right',fontSize:12,color:hx(T.tx),fontFace:T.pf});
    }
    await pp.writeFile({fileName:safe(P.title)+'.pptx'});
    status(`PowerPoint downloaded: ${P.slides.length} slide(s) with editable text, shapes and images.`);
  }catch(e){status('PowerPoint export failed: '+e.message);}
}
$('#pptBtn').onclick=exportPptx;

// ---------- text fit: measure, warn, split ----------
let MS=null;
function msBox(){if(!MS){MS=document.createElement('div');MS.style.cssText='position:fixed;left:-99999px;top:0;width:960px;visibility:hidden;pointer-events:none';document.body.appendChild(MS);}return MS;}
// true when the slide's text runs past the bottom of its content area
function overflows(s){
  const m=msBox();m.innerHTML=slideHTML({...s,anim:'none'},{measure:true});
  const c=m.querySelector('.content'),last=c&&c.lastElementChild;if(!last)return false;
  return last.getBoundingClientRect().bottom>c.getBoundingClientRect().bottom+1.5;
}
async function warmFonts(){
  const f=themeFor().font.split(',')[0].replace(/['"]/g,'').trim();
  try{await Promise.all(['400','500','700','800'].map(w=>document.fonts.load(`${w} 24px "${f}"`)));await document.fonts.ready;}catch(e){}
}
// Splits bullet lines into groups that each fit one slide (sentences first, then words for very long lines)
function packBullets(title,L,ctx){
  const base={...(ctx||{}),layout:'bullets',title,anim:'none'};
  const fit=a=>!overflows({...base,body:a.join('\n')});
  if(!fit(['Ag']))base.title=String(title).slice(0,24);
  const one=t=>fit([t]);
  const units=[];
  for(const line of L){
    if(one(line)){units.push(line);continue;}
    let acc='';const flush=()=>{if(acc){units.push(acc);acc='';}};
    for(const sen of line.split(/(?<=[.!?;:])\s+/)){
      if(one(sen)){if(acc&&!one(acc+' '+sen))flush();acc=acc?acc+' '+sen:sen;continue;}
      flush();let a2='';
      for(const w of sen.split(' ')){const t=a2?a2+' '+w:w;if(a2&&!one(t)){units.push(a2);a2=w;}else a2=t;}
      if(a2)acc=a2;
    }
    flush();
  }
  const out=[];let group=[];
  for(const u of units){
    if(group.length&&(group.length>=6||!fit(group.concat(u)))){out.push(group);group=[];}
    group.push(u);
  }
  if(group.length)out.push(group);
  return out.length?out:[[]];
}
function checkOverflow(){
  const s=P.slides[cur],w=$('#ovf');
  w.style.display=(s&&s.layout==='bullets'&&overflows(s))?'flex':'none';
}
async function splitFit(){
  const s=P.slides[cur];if(!s)return;
  if(s.layout!=='bullets'){status('Split to fit works on bullet slides.');return;}
  await warmFonts();
  const chunks=packBullets(s.title,lines(s.body),s);
  if(chunks.length<2){status('This slide already fits.');return;}
  const base=String(s.title||'').replace(/\s*\(cont\.\)$/,'');
  s.body=chunks[0].join('\n');
  P.slides.splice(cur+1,0,...chunks.slice(1).map(c=>({id:uid(),sid:s.sid,layout:'bullets',title:base+' (cont.)',body:c.join('\n'),lang:'bash',tr:s.tr,anim:s.anim})));
  save();renderDeck();renderEditor();status(`Split into ${chunks.length} slides so the text fits.`);
}
$('#splitBtn').onclick=splitFit;$('#splitBtn2').onclick=splitFit;

// ---------- selection, moving, resizing, rotating ----------
let SEL=null,DRAG=null;
const r1=v=>Math.round(v*10)/10;
const HD=['nw','n','ne','e','se','s','sw','w'];
const HP={nw:[0,0],n:[50,0],ne:[100,0],e:[100,50],se:[100,100],s:[50,100],sw:[0,100],w:[0,50]};
const KN={arrow:'Arrow',box:'Box',circle:'Circle',line:'Line',highlight:'Highlight',triangle:'Triangle',star:'Star',text:'Text box'};
function objRead(){const s=P.slides[cur];if(!s||!SEL)return null;if(SEL.t==='deco')return (s.decos||[])[SEL.i]||null;return s.img?imgBox(s.img):null;}
function objWrite(){const s=P.slides[cur];if(!s||!SEL)return null;if(SEL.t==='deco')return (s.decos||[])[SEL.i]||null;if(!s.img)return null;return s.img.box||(s.img.box={...imgRect(s.img.pos)});}
function selEl(){const sl=$('#stage .slide');if(!sl||!SEL)return null;return SEL.t==='deco'?sl.querySelector(`[data-di="${SEL.i}"]`):sl.querySelector('[data-im]');}
function paintSel(){
  document.querySelectorAll('#stage .sel').forEach(n=>{n.classList.remove('sel');n.querySelectorAll(':scope>.hd').forEach(h=>h.remove());});
  const s=P.slides[cur];
  if(SEL&&s&&!(SEL.t==='deco'?(s.decos||[])[SEL.i]:s.img))SEL=null;
  const el=selEl();
  if(el){
    el.classList.add('sel');
    HD.forEach(h=>{const b=document.createElement('i');b.className='hd';b.dataset.h=h;b.style.left=HP[h][0]+'%';b.style.top=HP[h][1]+'%';el.appendChild(b);});
    if(SEL.t==='deco'){const b=document.createElement('i');b.className='hd rot';b.dataset.h='rot';b.style.left='50%';b.style.top=s.decos[SEL.i].y>=9?'-24px':'24px';el.appendChild(b);}
  }
  syncFields();
}
function syncFields(){
  const o=SEL?objRead():null,dec=!!(o&&SEL.t==='deco');
  $('#grpPos').classList.toggle('dis',!o);$('#grpArr').classList.toggle('dis',!o);$('#grpShape').classList.toggle('dis',!dec);
  const act=document.activeElement;
  if(o)['x','y','w','h'].forEach(k=>{const e=$('#f'+k);if(act!==e)e.value=r1(o[k]);});
  if(dec){
    const T=TH[P.theme]||TH.midnight;
    if(act!==$('#fc'))$('#fc').value=o.c||T.ac;
    if(act!==$('#ftc'))$('#ftc').value=decoTc(o,T);
    $('#ffill').checked=!!o.f;
    if(act!==$('#ffs'))$('#ffs').value=decoFs(o);
    if(act!==$('#frot'))$('#frot').value=o.r||0;
  }
  document.querySelectorAll('#decos .chip').forEach(c=>c.classList.toggle('on',!!SEL&&(SEL.t==='img'?c.dataset.img!==undefined:(SEL.t==='deco'&&+c.dataset.sel===SEL.i&&c.dataset.img===undefined))));
}
function renderDecos(){
  const s=P.slides[cur],box=$('#decos');
  if(!s){box.innerHTML='';return;}
  box.innerHTML=(s.img?`<span class="chip" data-img="1">${IC('image')} Picture</span>`:'')+(s.decos||[]).map((d,i)=>`<span class="chip" data-sel="${i}">${KN[d.k]||d.k} ${i+1}<b data-rm="${i}" title="Delete">${IC('x')}</b></span>`).join('')||'<span class="fn">No shapes yet. Add one from the Insert tab.</span>';
  $('#ipos').value=s.img?s.img.pos:'right';
  syncFields();
}
$('#decos').onclick=e=>{
  const s=P.slides[cur];if(!s)return;
  const rm=e.target.closest('[data-rm]');
  if(rm){SEL={t:'deco',i:+rm.dataset.rm};delSel();return;}
  const c=e.target.closest('.chip');if(!c)return;
  SEL=c.dataset.img!==undefined?{t:'img'}:{t:'deco',i:+c.dataset.sel};paintSel();
};
const DEF={arrow:{w:25,h:12},box:{w:30,h:14},circle:{w:14,h:24},line:{w:30,h:3},highlight:{w:40,h:8},triangle:{w:14,h:24},star:{w:14,h:24},text:{w:30,h:12}};
function addShape(k){
  const s=P.slides[cur];if(!s)return;
  s.decos=s.decos||[];const n=s.decos.length;
  s.decos.push({k,x:35+(n%5)*2,y:40+(n%5)*2,...DEF[k],t:k==='text'?'Your text':''});
  SEL={t:'deco',i:n};save();renderDeck();renderDecos();
  if(k==='text')editDecoText(n);
}
document.querySelectorAll('[data-add]').forEach(b=>b.onclick=()=>addShape(b.dataset.add));
function delSel(){
  const s=P.slides[cur];if(!s||!SEL)return;
  if(SEL.t==='deco')(s.decos||[]).splice(SEL.i,1);else if(s.img){deleteAsset(s.img.id);delete s.img;}
  SEL=null;save();renderDeck();renderEditor();
}
function dupSel(){
  const s=P.slides[cur];if(!s||!SEL||SEL.t!=='deco')return;
  const c={...s.decos[SEL.i]};c.x=r1(c.x+3);c.y=r1(c.y+3);s.decos.push(c);SEL={t:'deco',i:s.decos.length-1};save();renderDeck();renderDecos();
}
function frontSel(){
  const s=P.slides[cur];if(!s||!SEL||SEL.t!=='deco')return;
  const [d]=s.decos.splice(SEL.i,1);s.decos.push(d);SEL.i=s.decos.length-1;save();renderDeck();renderDecos();
}
$('#bDel').onclick=delSel;$('#bDup').onclick=dupSel;$('#bFront').onclick=frontSel;
function commitObj(){const s=P.slides[cur];if(SEL&&SEL.t==='img'&&s.img&&s.img.box){s.img.pos=(s.img.box.x+s.img.box.w/2)<50?'left':'right';}save();renderDeck();}
['x','y','w','h'].forEach(k=>$('#f'+k).oninput=e=>{const o=objWrite();if(!o)return;o[k]=+e.target.value||0;commitObj();});
const setD=(k,v)=>{const o=SEL&&SEL.t==='deco'?objWrite():null;if(!o)return;if(v===''||v==null)delete o[k];else o[k]=v;commitObj();};
$('#fc').oninput=e=>setD('c',e.target.value);
$('#ftc').oninput=e=>setD('tc',e.target.value);
$('#ffill').onchange=e=>setD('f',e.target.checked||'');
$('#ffs').oninput=e=>setD('fs',Math.max(1,+e.target.value||3));
$('#frot').oninput=e=>setD('r',((+e.target.value||0)%360)||'');

// typing inside shapes
function editDecoText(i){
  const el=$(`#stage [data-di="${i}"] .dt`);if(!el)return;
  el.contentEditable=PTO?'plaintext-only':'true';el.parentNode.classList.add('editing');el.focus();
  const r=document.createRange();r.selectNodeContents(el);const sl=getSelection();sl.removeAllRanges();sl.addRange(r);
}
const stage=$('#stage');
stage.addEventListener('dblclick',e=>{const el=e.target.closest('[data-di]');if(el&&!e.target.closest('.hd'))editDecoText(+el.dataset.di);});
stage.addEventListener('focusout',e=>{const t=e.target;if(t.classList&&t.classList.contains('dt')){t.contentEditable='false';t.parentNode.classList.remove('editing');}});
stage.addEventListener('mousedown',e=>{if(e.target.closest('[data-di],[data-im]')&&!e.target.isContentEditable)e.preventDefault();});

// editing the slide's own words directly on the slide
function readCmp(){
  const cards=[...stage.querySelectorAll('.card')];if(cards.length<2)return $('#sbody').value;
  const cl=t=>t.replace(/\n/g,' ').replace(/\|/g,'/').trim();
  const h=cards.map(c=>cl(c.querySelector('h3').innerText));
  const ps=cards.map(c=>[...c.querySelectorAll('p')].map(p=>cl(p.innerText)));
  const out=[h.join(' | ')];
  for(let k=0;k<Math.max(ps[0].length,ps[1].length);k++)out.push((ps[0][k]||'')+' | '+(ps[1][k]||''));
  return out.join('\n');
}
stage.addEventListener('input',e=>{
  const s=P.slides[cur],t=e.target;if(!s)return;
  const dt=t.closest&&t.closest('.dt');
  if(dt){const d=(s.decos||[])[+dt.parentNode.dataset.di];if(d){d.t=dt.innerText.replace(/\n$/,'');save();}return;}
  const k=t.dataset&&t.dataset.ed;if(!k)return;
  if(k==='title'){s.title=t.innerText.replace(/\n/g,' ');$('#stitle').value=s.title;const b=$('#strip .thumb.on');if(b)b.textContent=(cur+1)+'. '+(s.title||'Untitled');}
  else if(k==='bul'){const li=[...t.querySelectorAll('li')];s.body=(li.length?li.map(x=>x.innerText.replace(/\n/g,' ').trim()):[t.innerText]).join('\n');$('#sbody').value=s.body;}
  else if(k==='code'){s.body=t.innerText.replace(/\n$/,'');$('#sbody').value=s.body;}
  else if(k==='ch'||k==='cp'){s.body=readCmp();$('#sbody').value=s.body;}
  save();checkOverflow();
});
stage.addEventListener('keydown',e=>{const k=e.target.dataset&&e.target.dataset.ed;if(e.key==='Enter'&&(k==='title'||k==='ch'||k==='cp')){e.preventDefault();e.target.blur();}});
stage.addEventListener('paste',e=>{
  const t=e.target;if(!t.isContentEditable)return;
  e.preventDefault();
  const tx=(e.clipboardData||window.clipboardData).getData('text/plain');
  const one=['title','ch','cp'].includes(t.dataset.ed)||t.classList.contains('dt');
  document.execCommand('insertText',false,one?tx.replace(/\s*\n\s*/g,' '):tx);
});

// drag: move, resize (corners and sides), rotate
stage.addEventListener('pointerdown',e=>{
  if(e.button!==0)return;
  const sl=$('#stage .slide.edit');if(!sl)return;
  if(e.target.isContentEditable&&e.target.closest('.editing'))return;
  const hd=e.target.closest('.hd'),el=e.target.closest('[data-di],[data-im]');
  if(!el){SEL=null;paintSel();return;}
  e.preventDefault();
  if(document.activeElement&&document.activeElement.blur)document.activeElement.blur();
  SEL=el.dataset.di!==undefined?{t:'deco',i:+el.dataset.di}:{t:'img'};
  paintSel();
  const o=objRead();if(!o)return;
  DRAG={m:hd?(hd.dataset.h==='rot'?'rot':'size'):'move',h:hd&&hd.dataset.h,sx:e.clientX,sy:e.clientY,o:{...o},rc:sl.getBoundingClientRect(),el:selEl(),sl,moved:false};
});
function showGuides(sl,gx,gy){
  hideGuides();
  if(gx!=null){const v=document.createElement('i');v.className='gd gv';v.style.left=gx+'%';sl.appendChild(v);}
  if(gy!=null){const v=document.createElement('i');v.className='gd gh';v.style.top=gy+'%';sl.appendChild(v);}
}
const hideGuides=()=>document.querySelectorAll('#stage .gd').forEach(n=>n.remove());
document.addEventListener('pointermove',e=>{
  if(!DRAG)return;
  const D=DRAG,o=objWrite();if(!o)return;
  const dx=e.clientX-D.sx,dy=e.clientY-D.sy,W=D.rc.width,H=D.rc.height;
  if(!D.moved&&Math.abs(dx)+Math.abs(dy)<3)return;
  D.moved=true;
  if(D.m==='move'){
    let nx=D.o.x+dx/W*100,ny=D.o.y+dy/H*100;const gx={},gy={};
    const snap=(v,size,out)=>{for(const [pt,off] of [[50,size/2],[0,0],[100,size]]){if(Math.abs(v+off-pt)<1.1){out.g=pt;return pt-off;}}return v;};
    if(!e.altKey){nx=snap(nx,D.o.w,gx);ny=snap(ny,D.o.h,gy);}
    o.x=r1(nx);o.y=r1(ny);showGuides(D.sl,gx.g,gy.g);
  }else if(D.m==='rot'){
    const cx=D.rc.left+(D.o.x+D.o.w/2)/100*W,cy=D.rc.top+(D.o.y+D.o.h/2)/100*H;
    let a=Math.atan2(e.clientY-cy,e.clientX-cx)*180/Math.PI+90;a=((a%360)+360)%360;
    if(e.shiftKey)a=Math.round(a/15)*15;
    for(const k of [0,90,180,270,360])if(Math.abs(a-k)<3)a=k%360;
    o.r=Math.round(a)%360;
  }else{
    const th=(D.o.r||0)*Math.PI/180,cs=Math.cos(th),sn=Math.sin(th);
    const ldx=dx*cs+dy*sn,ldy=-dx*sn+dy*cs;
    const w0=D.o.w/100*W,h0=D.o.h/100*H,cx0=(D.o.x+D.o.w/2)/100*W,cy0=(D.o.y+D.o.h/2)/100*H;
    const hx=D.h.includes('e')?1:D.h.includes('w')?-1:0,hy=D.h.includes('s')?1:D.h.includes('n')?-1:0;
    let w1=hx?Math.max(14,w0+hx*ldx):w0,h1=hy?Math.max(8,h0+hy*ldy):h0;
    if(hx&&hy&&e.shiftKey){const k=Math.max(w1/w0,h1/h0);w1=w0*k;h1=h0*k;}
    const ax=-hx*w0/2,ay=-hy*h0/2,Ax=cx0+ax*cs-ay*sn,Ay=cy0+ax*sn+ay*cs;
    const bx=-hx*w1/2,by=-hy*h1/2,cx1=Ax-(bx*cs-by*sn),cy1=Ay-(bx*sn+by*cs);
    o.w=r1(w1/W*100);o.h=r1(h1/H*100);o.x=r1((cx1-w1/2)/W*100);o.y=r1((cy1-h1/2)/H*100);
  }
  const el=D.el;
  if(el){el.style.left=o.x+'%';el.style.top=o.y+'%';el.style.width=o.w+'%';el.style.height=o.h+'%';if(SEL&&SEL.t==='deco')el.style.transform=o.r?`rotate(${o.r}deg)`:'';}
  syncFields();
});
document.addEventListener('pointerup',()=>{
  const D=DRAG;if(!D)return;DRAG=null;hideGuides();
  if(D.moved)commitObj();
});

// keyboard: nudge, delete, duplicate, escape, expand
document.addEventListener('keydown',e=>{
  if($('#pres').classList.contains('on'))return;
  const ae=document.activeElement,typing=!!ae&&(/INPUT|TEXTAREA|SELECT/.test(ae.tagName)||ae.isContentEditable);
  if((e.ctrlKey||e.metaKey)&&e.key.toLowerCase()==='e'){e.preventDefault();toggleExpand();return;}
  if(e.key==='Escape'){
    if($('#lib').classList.contains('on'))return;
    if(typing&&ae.isContentEditable){ae.blur();return;}
    if(SEL){SEL=null;paintSel();return;}
    if(document.body.classList.contains('xmax'))toggleExpand(false);
    return;
  }
  if(typing||!SEL)return;
  if(e.key==='Delete'||e.key==='Backspace'){e.preventDefault();delSel();}
  else if((e.ctrlKey||e.metaKey)&&e.key.toLowerCase()==='d'){e.preventDefault();dupSel();}
  else if(e.key.startsWith('Arrow')){
    const o=objWrite();if(!o)return;e.preventDefault();
    const k=e.shiftKey?2:.5;
    if(e.key==='ArrowLeft')o.x=r1(o.x-k);else if(e.key==='ArrowRight')o.x=r1(o.x+k);
    else if(e.key==='ArrowUp')o.y=r1(o.y-k);else o.y=r1(o.y+k);
    commitObj();
  }
});

// ---------- expand the editor, ribbon tabs ----------
function toggleExpand(on){
  const b=document.body;on=on===undefined?!b.classList.contains('xmax'):on;
  b.classList.toggle('xmax',on);
  $('#expand').innerHTML=IC(on?'minimize':'maximize')+'<span>'+(on?'Collapse':'Expand')+'</span>';
  renderDeck();
}
$('#expand').onclick=()=>toggleExpand();
$('#xUndo').onclick=()=>undo();
$('#xPres').onclick=()=>openPres();
document.querySelectorAll('.rt').forEach(b=>b.onclick=()=>{
  document.querySelectorAll('.rt').forEach(x=>x.classList.toggle('on',x===b));
  document.querySelectorAll('.rpane').forEach(p=>p.classList.toggle('on',p.dataset.pane===b.dataset.tab));
});
// Design tab mirrors the toolbar controls
$('#dsTheme').innerHTML=$('#theme').innerHTML;$('#dsFont').innerHTML=$('#fnt').innerHTML;
function syncDesign(){$('#dsTheme').value=P.theme;$('#dsFont').value=P.font||'';$('#dsWm').checked=!!P.watermark;$('#dsHandle').value=P.handle;}
$('#dsTheme').onchange=e=>{P.theme=e.target.value;$('#theme').value=P.theme;save();renderDeck();};
$('#dsFont').onchange=e=>{P.font=e.target.value;$('#fnt').value=P.font;save();renderDeck();};
$('#dsWm').onchange=e=>{P.watermark=e.target.checked;$('#wmTog').checked=P.watermark;save();renderDeck();};
$('#dsHandle').oninput=e=>{P.handle=e.target.value;$('#handle').value=P.handle;save();renderDeck();};

// ---------- pictures ----------
$('#imgTrigger').onclick=()=>$('#simg').click();
$('#simg').onchange=async e=>{
  const s=P.slides[cur],f=e.target.files[0];if(!s||!f)return;
  status('Uploading image…');
  try{const j=await uploadFile('image',s.id,f);if(s.img)await deleteAsset(s.img.id);s.img={id:j.id,pos:s.img?s.img.pos:'right',box:s.img&&s.img.box};if(!s.img.box)delete s.img.box;save();renderDeck();renderEditor();status('Image added to this slide. Drag it to move, or use the handles to resize.');}
  catch(err){status('Could not add image: '+err.message);}
  e.target.value='';
};
$('#ipos').onchange=e=>{const s=P.slides[cur];if(s&&s.img){s.img.pos=e.target.value;delete s.img.box;save();renderDeck();}};
$('#imgRm').onclick=async()=>{const s=P.slides[cur];if(s&&s.img){await deleteAsset(s.img.id);delete s.img;if(SEL&&SEL.t==='img')SEL=null;save();renderDeck();renderEditor();}};

$('#pdfTrigger').onclick=()=>$('#pdf').click();

// ---------- wiring ----------
function renderAll(){
  SEL=null;syncDesign();
  $('#ptitle').value=P.title;document.title=P.title+' · EduTech Creator Studio';
  $('#wmTog').checked=!!P.watermark;$('#handle').value=P.handle;$('#theme').value=P.theme;$('#hlTog').checked=!!P.hl;
  $('#mname').textContent=P.musicName||'No background music';
  $('#fnt').value=P.font||'';
  renderSections();renderDeck();renderEditor();updStats();
}
$('#newType').innerHTML=TYPES.map(t=>`<option>${t}</option>`).join('');
$('#addBtn').onclick=()=>{P.sections.push({id:uid(),type:$('#newType').value,heading:'',say:'',screen:''});save();renderSections();updStats();$('.left').scrollTop=1e9;};
$('#tplBtn').onclick=()=>{P.title=TPL.title;P.sections=TPL.sections.map(s=>({...s,id:uid()}));P.slides=[];cur=0;save();renderAll();};
$('#ptitle').oninput=e=>{P.title=e.target.value;document.title=P.title+' · EduTech Creator Studio';save();};
$('#handle').oninput=e=>{P.handle=e.target.value;save();renderDeck();};
$('#wmTog').onchange=e=>{P.watermark=e.target.checked;save();renderDeck();};
$('#theme').onchange=e=>{P.theme=e.target.value;save();renderDeck();};
$('#hlTog').onchange=e=>{P.hl=e.target.checked;save();renderSections();};
$('#music').onchange=async e=>{
  const f=e.target.files[0];if(!f)return;status('Uploading music…');
  try{const j=await uploadFile('music','',f);await deleteAsset(P.musicId);P.musicId=j.id;P.musicName=j.name;save();$('#mname').textContent=j.name;status('Background music saved.');}
  catch(err){status('Could not save music: '+err.message);}
};
$('#mclr').onclick=async()=>{await deleteAsset(P.musicId);P.musicId='';P.musicName='';save();$('#mname').textContent='No background music';};
$('#gen').onclick=generate;
$('#vid').onclick=exportVideo;
$('#presBtn').onclick=openPres;
$('#pExit').onclick=closePres;
$('#pPrev').onclick=()=>step(-1);
$('#pNext').onclick=()=>step(1);
$('#tpToggle').onclick=()=>$('#pres').classList.toggle('tp');
$('#ytBtn').onclick=openYt;
$('#ytX').onclick=()=>$('#yt').classList.remove('on');
$('#cpChap').onclick=e=>copyTxt('#chap',e.target);
$('#cpSum').onclick=e=>copyTxt('#sum',e.target);
$('#expBtn').onclick=exportMd;

['theme','fnt','wmTog','handle'].forEach(id=>{$('#'+id).addEventListener('change',syncDesign);$('#'+id).addEventListener('input',syncDesign);});

// ---------- project library ----------
async function flushSave(){
  clearTimeout(saveTimer);
  if(!P)return;
  try{
    if(!P.pid&&hasContent())await ensureProject();
    if(P.pid)await fetch(API+'?a=save',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({id:P.pid,data:P})});
  }catch(e){}
}
function thumbHTML(it){
  const m=it.meta||{},keep=P;
  try{
    P=Object.assign(blank(),{theme:m.theme||'midnight',font:m.font||'',watermark:false,handle:m.handle||''});
    if(!m.first)return `<div class="slide" style="${slideStyle()}"><div class="content"><h1>${esc(it.title)}</h1><ul><li>No slides yet</li></ul></div></div>`;
    return slideHTML(m.first);
  }catch(e){return '<div class="slide"></div>';}
  finally{P=keep;}
}
function ago(t){
  if(!t)return 'Earlier';
  const d=Date.now()/1000-t;
  if(d<60)return 'Just now';if(d<3600)return Math.floor(d/60)+' min ago';if(d<86400)return Math.floor(d/3600)+' h ago';
  return new Date(t*1000).toLocaleDateString(undefined,{day:'numeric',month:'short',year:'numeric'});
}
function renderLibrary(items){
  const g=$('#libGrid');
  if(!items.length){g.innerHTML='<div class="empty" style="grid-column:1/-1">No saved projects yet. Click “New project” to start one.</div>';return;}
  g.innerHTML=items.map(it=>{
    const m=it.meta||{},cur=P&&P.pid===it.id;
    const len=m.words?fmt(m.words/140*60):'00:00';
    const created=it.created?new Date(it.created*1000).toLocaleString():'';
    return `<div class="lc${cur?' cur':''}" data-id="${it.id}">
      <div class="lt" data-act="open">${thumbHTML(it)}</div>
      <div class="lb"><div class="ln" data-act="open" title="${esc(it.title)}">${esc(it.title)}${cur?'<span class="cbadge">OPEN NOW</span>':''}</div>
        <div class="lm" title="${esc(created?'Created '+created:'')}">${esc(ago(it.updated||it.created))} · ${m.slides||0} slide${m.slides===1?'':'s'} · ${len}</div></div>
      <div class="la"><button class="sm" data-act="open">Open</button><button class="sm ghost" data-act="dup" title="Copy this project, including its audio and images, to use as a template">${IC('copy')} Duplicate</button><button class="sm ghost dng" data-act="del">Delete</button></div>
    </div>`;}).join('');
}
async function loadLibrary(){
  $('#libStat').textContent='Loading…';
  try{
    const r=await fetch(API+'?a=list');const j=await r.json();
    if(!r.ok)throw new Error(j.error||'Cannot load projects');
    window._lib=j.projects;renderLibrary(j.projects);$('#libStat').textContent=j.projects.length+' project'+(j.projects.length===1?'':'s');
  }catch(e){$('#libGrid').innerHTML='';$('#libStat').textContent=e.message;}
}
async function openLibrary(){
  $('#lib').classList.add('on');
  $('#libStat').textContent='Saving current project…';
  await flushSave();
  await loadLibrary();
}
async function newProject(){
  await flushSave();
  try{localStorage.setItem(KEY,JSON.stringify(blank()));}catch(e){}
  location.href=location.pathname;
}
$('#libBtn').onclick=openLibrary;
$('#newBtn').onclick=newProject;
$('#libNew').onclick=newProject;
$('#libX').onclick=()=>$('#lib').classList.remove('on');
$('#lib').addEventListener('mousedown',e=>{if(e.target.id==='lib')$('#lib').classList.remove('on');});
document.addEventListener('keydown',e=>{if(e.key==='Escape'&&$('#lib').classList.contains('on'))$('#lib').classList.remove('on');});
$('#libGrid').onclick=async e=>{
  const b=e.target.closest('[data-act]');if(!b)return;
  const card=b.closest('.lc');const id=card.dataset.id;
  const it=(window._lib||[]).find(x=>x.id===id)||{title:'this project'};
  const act=b.dataset.act;
  if(act==='open'){
    if(P&&P.pid===id){$('#lib').classList.remove('on');return;}
    location.href='?p='+id;
  }else if(act==='dup'){
    b.disabled=true;$('#libStat').textContent='Duplicating…';
    try{
      const r=await fetch(API+'?a=duplicate',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({id})});
      const j=await r.json();if(!r.ok)throw new Error(j.error||'Duplicate failed');
      await loadLibrary();$('#libStat').textContent='Created “'+j.title+'”';
    }catch(err){b.disabled=false;$('#libStat').textContent=err.message;}
  }else if(act==='del'){
    if(!confirm('Delete “'+it.title+'”?\n\nIts audio, images and music are deleted too. This cannot be undone.'))return;
    b.disabled=true;
    try{
      const r=await fetch(API+'?a=trash',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({id})});
      const j=await r.json();if(!r.ok)throw new Error(j.error||'Delete failed');
      if(P&&P.pid===id){clearTimeout(saveTimer);try{localStorage.removeItem(KEY);}catch(e){}location.href=location.pathname;return;}
      await loadLibrary();
    }catch(err){b.disabled=false;$('#libStat').textContent=err.message;}
  }
};

(async function init(){
  let missing=false;
  const q=new URLSearchParams(location.search).get('p');
  if(q&&/^[a-z0-9]{12}$/.test(q)){
    try{
      const r=await fetch(API+'?a=load&id='+q);
      if(r.ok){const j=await r.json();P=Object.assign(blank(),j.data||{});P.pid=j.id;setSync('Loaded from server');}
      else if(r.status===404){P=blank();history.replaceState(null,'',location.pathname);missing=true;}
    }catch(e){}
  }
  if(!P)loadLocal();
  renderAll();
  lastJs=JSON.stringify(P);
  if(missing){setSync('That project no longer exists.');openLibrary();}
})();
</script>
</body>
</html>
