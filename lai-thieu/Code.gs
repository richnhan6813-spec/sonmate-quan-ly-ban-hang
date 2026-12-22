/**
 * QUẢN LÝ BÁN HÀNG - ứng dụng bán hàng, công nợ, kho (điện thoại + máy tính)
 * Dán vào Apps Script gắn với file Google Sheets "QUẢN LÝ BÁN HÀNG".
 */
var TZ = 'Asia/Ho_Chi_Minh';
var CFG = {
  ten: '',
  diachi: '',
  sdt: '',
  nganhang: '',
  nguong: 3,
  mien: 500000000
};

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Quản lý bán hàng')
    .addItem('Đặt lại mật khẩu một tài khoản', 'datLaiMatKhau')
    .addToUi();
}
function doGet() {
  return HtmlService.createHtmlOutput(HTML_)
    .setTitle('Quản lý bán hàng')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/* ---------- giao diện (nhúng sẵn) ---------- */
var HTML_ = String.raw`<!DOCTYPE html>
<html lang="vi">
<head>
<base target="_top">
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1, viewport-fit=cover">
<meta name="theme-color" content="#065f46">
<title>Quản lý bán hàng</title>
<style>
:root{--p:#047857;--p2:#065f46;--p3:#d1fae5;--p4:#ecfdf5;--ink:#0f172a;--mut:#64748b;--line:#e2e8f0;--bg:#f1f5f9;--card:#fff;--red:#dc2626;--amb:#d97706;--blue:#2563eb;--r:14px;--sh:0 1px 2px rgba(15,23,42,.06),0 4px 14px rgba(15,23,42,.05)}
*{box-sizing:border-box;-webkit-tap-highlight-color:transparent}
html{-webkit-text-size-adjust:100%}
body{margin:0;font:15px/1.5 -apple-system,BlinkMacSystemFont,"Segoe UI",Roboto,"Helvetica Neue",Arial,sans-serif;background:var(--bg);color:var(--ink)}
.hidden{display:none!important}
svg.i{width:20px;height:20px;fill:none;stroke:currentColor;stroke-width:1.8;stroke-linecap:round;stroke-linejoin:round;flex:none}
h1,h2,h3{margin:0;line-height:1.25}
h2.pt{font-size:22px;font-weight:750;letter-spacing:-.01em}
h3{font-size:15px;font-weight:700}
.sub{color:var(--mut);font-size:13.5px;margin:3px 0 0}
.mut{color:var(--mut);font-size:13px}
input,select,textarea,button{font:inherit;color:inherit}
input,select,textarea{width:100%;min-height:44px;padding:10px 12px;border:1px solid var(--line);border-radius:10px;background:#fff;transition:border-color .15s,box-shadow .15s}
input:focus,select:focus,textarea:focus{outline:0;border-color:var(--p);box-shadow:0 0 0 3px rgba(4,120,87,.15)}
label{display:block;font-size:12.5px;font-weight:600;color:#475569;margin:12px 0 5px}
.btn{display:inline-flex;align-items:center;justify-content:center;gap:8px;min-height:44px;padding:0 18px;border:0;border-radius:10px;background:var(--p);color:#fff;font-weight:650;cursor:pointer;transition:background .15s,transform .05s}
.btn:hover{background:var(--p2)}.btn:active{transform:scale(.98)}
.btn.sec{background:#fff;color:var(--ink);border:1px solid var(--line)}.btn.sec:hover{background:#f8fafc}
.btn.soft{background:var(--p4);color:var(--p2)}.btn.soft:hover{background:var(--p3)}
.btn.red{background:var(--red)}.btn.red:hover{background:#b91c1c}
.btn.sm{min-height:36px;padding:0 12px;font-size:13.5px;border-radius:9px}
.btn.block{width:100%}
.btn:disabled{opacity:.55;cursor:not-allowed}
.card{background:var(--card);border-radius:var(--r);box-shadow:var(--sh);padding:16px;margin-bottom:14px}
.card.flat{box-shadow:none;border:1px solid var(--line)}
.row{display:grid;grid-template-columns:repeat(auto-fit,minmax(min(100%,230px),1fr));gap:0 12px}
.bar{display:flex;gap:10px;align-items:center;justify-content:space-between;margin-bottom:16px;flex-wrap:wrap}
.search{position:relative;flex:1;min-width:200px}
.search svg{position:absolute;left:12px;top:12px;color:var(--mut)}
.search input{padding-left:40px}
.grid{display:grid;gap:12px;grid-template-columns:1fr}
.kpis{display:grid;gap:12px;grid-template-columns:repeat(2,1fr);margin-bottom:14px}
.kpi{background:var(--card);border-radius:var(--r);box-shadow:var(--sh);padding:14px 16px}
.kpi small{color:var(--mut);font-size:12.5px;font-weight:600;display:block}
.kpi b{display:block;font-size:18px;font-weight:750;margin-top:4px;letter-spacing:-.01em}
.kpi span{font-size:12.5px;color:var(--mut)}
.kpi.g b{color:var(--p)}.kpi.a b{color:var(--amb)}.kpi.b b{color:var(--blue)}
.li{display:flex;gap:12px;align-items:center;justify-content:space-between}
.li .l{min-width:0}.li .l b{display:block;font-weight:650;overflow:hidden;text-overflow:ellipsis}
.li .r{text-align:right;flex:none}
.click{cursor:pointer;transition:box-shadow .15s,transform .1s}.click:hover{box-shadow:0 2px 4px rgba(15,23,42,.08),0 8px 22px rgba(15,23,42,.09)}
.tag{display:inline-block;padding:2px 10px;border-radius:99px;font-size:12px;font-weight:650;background:#e2e8f0;color:#334155}
.tag.ok{background:var(--p3);color:var(--p2)}.tag.low{background:#fef3c7;color:#92400e}.tag.out{background:#fee2e2;color:#991b1b}
.empty{text-align:center;color:var(--mut);padding:36px 12px}
.empty svg{width:40px;height:40px;opacity:.45;margin-bottom:8px}
.sk{height:64px;border-radius:var(--r);background:linear-gradient(90deg,#e8edf3 25%,#f4f7fa 50%,#e8edf3 75%);background-size:200% 100%;animation:sk 1.2s infinite;margin-bottom:12px}
@keyframes sk{to{background-position:-200% 0}}
.line{display:grid;grid-template-columns:1fr 84px;gap:8px;padding:12px;border:1px solid var(--line);border-radius:12px;margin-bottom:10px;background:#fcfdfd;position:relative}
.line .lm{grid-column:1/-1}
.line .ft{grid-column:1/-1;display:flex;justify-content:space-between;align-items:center;font-size:13px;color:var(--mut)}
.line .x{background:none;border:0;color:var(--red);cursor:pointer;padding:4px;min-height:0;width:auto}
.line.p3{grid-template-columns:1fr 84px 130px}
.tot{display:flex;justify-content:space-between;align-items:center;padding:14px 16px;background:var(--p4);border-radius:12px;margin:14px 0 12px}
.tot b{font-size:20px;color:var(--p2)}
.chart{display:flex;align-items:flex-end;gap:8px;height:120px;margin-top:10px}
.chart div{flex:1;display:flex;flex-direction:column;justify-content:flex-end;align-items:center;height:100%;font-size:11px;color:var(--mut)}
.chart i{display:block;width:100%;max-width:34px;background:linear-gradient(var(--p),#34d399);border-radius:6px 6px 0 0;min-height:3px}
table{width:100%;border-collapse:collapse}
th,td{padding:8px 8px;border-bottom:1px solid var(--line);text-align:left;font-size:14px}
th{font-size:12px;text-transform:uppercase;letter-spacing:.04em;color:var(--mut);background:#f8fafc}
.n{text-align:right}
/* đăng nhập */
.auth{min-height:100vh;display:flex}
.auth .hero{display:none;flex:1;background:linear-gradient(145deg,#064e3b,#047857 60%,#10b981);color:#fff;padding:56px;flex-direction:column;justify-content:center}
.auth .hero h1{font-size:38px;font-weight:800;letter-spacing:-.02em;margin-bottom:14px}
.auth .hero p{font-size:17px;opacity:.9;max-width:420px}
.auth .hero ul{margin:26px 0 0;padding:0;list-style:none;opacity:.92}.auth .hero li{margin:8px 0}
.auth .form{flex:1;display:flex;align-items:center;justify-content:center;padding:20px}
.auth .box{width:100%;max-width:390px}
.auth .logo{display:flex;align-items:center;gap:10px;font-weight:800;font-size:19px;color:var(--p2);margin-bottom:24px}
.logo .m{width:40px;height:40px;border-radius:11px;background:var(--p);color:#fff;display:flex;align-items:center;justify-content:center}
.err{color:var(--red);font-size:13.5px;min-height:20px;margin:10px 0 2px}
.pw{position:relative}.pw button{position:absolute;right:4px;top:4px;min-height:36px;width:40px;background:none;border:0;color:var(--mut);cursor:pointer}
/* khung ứng dụng */
#app{display:flex;min-height:100vh}
#side{display:none}
#top{position:sticky;top:0;z-index:10;display:flex;align-items:center;justify-content:space-between;height:54px;padding:0 14px;background:rgba(255,255,255,.92);backdrop-filter:blur(8px);border-bottom:1px solid var(--line)}
#top b{font-size:16px}
#wrap{flex:1;min-width:0}
main{padding:16px 14px 100px;max-width:1120px;margin:0 auto}
#bn{position:fixed;left:0;right:0;bottom:0;z-index:10;display:flex;background:#fff;border-top:1px solid var(--line);padding-bottom:env(safe-area-inset-bottom)}
#bn a{flex:1;display:flex;flex-direction:column;align-items:center;gap:2px;padding:8px 2px 7px;font-size:11px;color:var(--mut);cursor:pointer;font-weight:600}
#bn a.on{color:var(--p)}
.ov{position:fixed;inset:0;background:rgba(15,23,42,.45);z-index:30;display:flex;align-items:flex-end;justify-content:center}
.sheet{background:#fff;width:100%;max-width:520px;border-radius:20px 20px 0 0;padding:18px;max-height:85vh;overflow:auto}
.sheet .mi{display:flex;align-items:center;gap:12px;padding:13px 8px;border-radius:10px;cursor:pointer;font-weight:600}
.sheet .mi:hover{background:#f1f5f9}
#toast{position:fixed;left:50%;bottom:84px;transform:translateX(-50%);background:#0f172a;color:#fff;padding:11px 18px;border-radius:12px;z-index:50;max-width:92vw;white-space:pre-line;box-shadow:0 8px 28px rgba(0,0,0,.25);font-size:14px}
#toast.err{background:var(--red)}
/* hóa đơn */
.doc{background:#fff;border:1px solid var(--line);border-radius:6px;padding:26px;font-family:"Times New Roman",Times,serif;color:#000;max-width:800px;margin:0 auto}
.doc h1{text-align:center;margin:14px 0 4px;font-size:24px}
.doc .hd{display:flex;justify-content:space-between;gap:12px;border-bottom:2px solid #000;padding-bottom:10px}
.doc table th,.doc table td{border:1px solid #000;font-size:14px;color:#000;background:#fff;text-transform:none;letter-spacing:0}
.doc table th{background:#f1f1f1}
.doc .sig{display:flex;justify-content:space-around;margin-top:26px;text-align:center}
@media(min-width:760px){.kpi b{font-size:22px}.grid{grid-template-columns:repeat(2,1fr)}.kpis{grid-template-columns:repeat(4,1fr)}.auth .hero{display:flex}}
@media(min-width:900px){
 #side{display:flex;flex-direction:column;position:sticky;top:0;height:100vh;width:248px;flex:none;background:#fff;border-right:1px solid var(--line);padding:18px 12px}
 #side .brand{display:flex;gap:10px;align-items:center;font-weight:800;font-size:17px;color:var(--p2);padding:4px 8px 18px}
 #side nav{flex:1;overflow:auto}
 #side nav a{display:flex;gap:12px;align-items:center;padding:11px 12px;border-radius:10px;color:#334155;font-weight:600;cursor:pointer;margin-bottom:2px}
 #side nav a:hover{background:#f1f5f9}
 #side nav a.on{background:var(--p4);color:var(--p2)}
 #side .me{border-top:1px solid var(--line);padding:12px 8px 2px;font-size:13px}
 #top,#bn{display:none}
 main{padding:30px 34px 50px}
 #toast{bottom:28px}
 .line{grid-template-columns:1fr 90px 150px 1fr}
 .line .lm{grid-column:auto}.line .ft{grid-column:auto;flex-direction:column;align-items:flex-end;gap:4px;justify-content:center}
 .line.p3{grid-template-columns:1fr 90px 150px 1fr}
 .line:not(.p3){grid-template-columns:1fr 90px 1fr}
 .ov{align-items:center}.sheet{border-radius:18px}
}
@media(min-width:1300px){.grid{grid-template-columns:repeat(3,1fr)}}
@media print{body{background:#fff}#side,#top,#bn,.noprint,#toast{display:none!important}main{padding:0;max-width:none}.doc{border:0;padding:0;max-width:none}}

/* giao diện cũ (đơn giản) */
body.simple{background:#fff;font-size:16px}
body.simple #side,body.simple #bn{display:none!important}
body.simple #top{display:flex!important;background:#0f5132;color:#fff;border:0}
body.simple #top .btn.sec{background:transparent;color:#fff;border-color:rgba(255,255,255,.5)}
body.simple #top #thome{margin-right:8px}
body.simple #wrap{width:100%}
body.simple main{max-width:820px;padding:14px 12px 40px}
body.simple .card,body.simple .kpi{box-shadow:none;border:1px solid #cbd5e1;border-radius:6px}
body.simple .btn{border-radius:6px}
body.simple h2.pt{font-size:19px}
body.simple #toast{bottom:20px}
.shead{background:#14532d;color:#fff;text-align:center;padding:14px 10px;font-weight:800;font-size:18px;border-radius:4px;margin-bottom:10px}
.shead small{display:block;font-weight:400;font-size:13px;opacity:.9;margin-top:2px}
.tiles{display:grid;grid-template-columns:repeat(auto-fit,minmax(138px,1fr));gap:8px}
.tile{padding:14px 10px;color:#fff;cursor:pointer;border-radius:4px;display:flex;flex-direction:column;gap:2px;min-height:96px;justify-content:center}
.tile svg{width:26px;height:26px}.tile b{font-size:15px;letter-spacing:.02em}.tile span{font-size:12.5px;opacity:.92}
.t-g{background:#2e7d32}.t-b{background:#1565c0}.t-o{background:#ef6c00}.t-p{background:#6a1b9a}.t-t{background:#00838f}
.stitle{margin:16px 0 6px;font-weight:800;font-size:13px;color:#475569;letter-spacing:.04em}
.lks{display:grid;grid-template-columns:repeat(auto-fit,minmax(170px,1fr));gap:6px}
.lk{display:flex;gap:8px;align-items:center;padding:12px 10px;border:1px solid #cbd5e1;background:#f8fafc;border-radius:4px;cursor:pointer;font-weight:600;font-size:14.5px}
.lk:hover{background:#e2e8f0}
.stab{border:1px solid #cbd5e1;border-radius:4px}
.sr{display:flex;justify-content:space-between;gap:10px;padding:9px 12px;border-bottom:1px solid #e2e8f0;font-size:15px}
.sr:last-child{border-bottom:0}.sr:nth-child(odd){background:#f8fafc}
.sbt{width:100%;border-collapse:collapse;min-width:520px;font-size:14.5px}
.sbt th{background:#14532d;color:#fff;padding:8px 6px;font-size:13px;text-align:left}
.sbt td{border-bottom:1px solid #e2e8f0;padding:3px 4px}
.sbt td.n{text-align:right;white-space:nowrap;padding-right:8px}
.sbt td.stt{width:30px;text-align:center;color:#64748b}
.sbt input{width:100%;padding:8px 6px;border:1px solid #cbd5e1;border-radius:4px;font-size:15px;min-height:0;height:auto}
.sbt td:nth-child(3) input{width:58px}.sbt td:nth-child(4) input{width:92px}
.sbt td:nth-child(2) input{min-width:170px}.sbt{min-width:640px}
.hdv{background:#fff;border:1px solid var(--line);border-radius:14px;padding:30px 34px;max-width:760px;margin:0 auto;color:#1a1a1a;font-family:system-ui,-apple-system,"Segoe UI",Roboto,Arial,sans-serif;box-sizing:border-box;overflow-x:auto}
.hdv .hv-t{font-size:26px;font-weight:800;color:#e0590d;line-height:1.25;overflow-wrap:anywhere}
.hdv .hv-s{color:#555;font-size:15px;line-height:1.55}.hdv .hv-sm{font-size:13px;color:#888}
.hdv .hv-o{border:0;border-top:3px solid #e0590d;margin:14px 0 18px}
.hdv h1{text-align:center;font-size:30px;margin:0;letter-spacing:.2px;color:#1a1a1a}
.hdv .hv-m{text-align:center;color:#666;font-size:15px;margin:4px 0 16px}
.hdv .hv-k{margin-bottom:14px;font-size:17px}
.hdv .hv-tb{width:100%;border-collapse:collapse;font-size:16px}
.hdv .hv-tb th{background:#f3efe8;text-align:left;padding:11px 12px;font-size:16px;color:#1a1a1a;text-transform:none;letter-spacing:0;border:0}
.hdv .hv-tb td{padding:13px 12px;border-bottom:1px solid #eee;border-top:0;border-left:0;border-right:0;color:#1a1a1a;background:#fff;font-size:16px}
.hdv .r{text-align:right;white-space:nowrap}
.hdv .hv-tot{border-top:3px solid #1a1a1a;margin-top:8px;padding:4px 12px 8px}
.hdv .hv-l{display:flex;justify-content:space-between;gap:12px;padding:5px 0;color:#555;font-size:15px}
.hdv .hv-l b{color:#1a1a1a}
.hdv .hv-g{display:flex;justify-content:space-between;align-items:baseline;gap:12px;padding:12px 0 6px;font-size:26px;font-weight:800}
.hdv .hv-or{color:#e0590d;font-size:30px}.hdv .hv-rd{color:#c92a2a!important}
.hdv .hv-pay{display:flex;justify-content:space-between;align-items:flex-end;gap:16px;border-top:1px solid #ddd;margin-top:10px;padding-top:16px;font-size:16px;line-height:1.7}
.hdv .hv-ph{font-size:19px}.hdv .hv-q svg{display:block;width:150px;height:150px}
.hdv .hv-th{text-align:center;font-style:italic;color:#777;margin-top:22px;font-size:17px}
@media(max-width:520px){.hdv{padding:18px 14px;border-radius:10px}.hdv .hv-t{font-size:20px}.hdv h1{font-size:23px}.hdv .hv-tb th,.hdv .hv-tb td{padding:10px 5px;font-size:13px}.hdv .hv-g{font-size:20px}.hdv .hv-or{font-size:23px}.hdv .hv-pay{flex-direction:column;align-items:flex-start}.hdv .hv-q svg{width:140px;height:140px}}
@media print{.hdv{border:0;padding:0;max-width:none;border-radius:0}}
.smft{display:flex;flex-direction:column;align-items:center;gap:2px;text-align:center;color:#8a94a3;font-size:12px;line-height:1.5;padding:18px 12px 0}.smft b{letter-spacing:3px;font-size:13px;color:#5b6675}#smft{padding:0 0 84px}#smft .smft{padding-top:0}.auth .box .smft{margin-top:22px;padding-top:14px;border-top:1px solid var(--line)}@media(min-width:900px){#smft{padding-bottom:26px}}@media print{#smft,.auth .box .smft{display:none}}.hlp a.btn{text-decoration:none}.hlp ol{margin:8px 0 0;padding-left:20px;line-height:1.7}</style>
</head>
<body>
<svg width="0" height="0" style="position:absolute"><defs>
<symbol id="i-home" viewBox="0 0 24 24"><path d="M3 11l9-8 9 8M5 10v10h5v-6h4v6h5V10"/></symbol>
<symbol id="i-tag" viewBox="0 0 24 24"><path d="M3 12V4h8l10 10-8 8L3 12z"/><circle cx="7.5" cy="8.5" r="1.2"/></symbol>
<symbol id="i-box" viewBox="0 0 24 24"><path d="M21 8l-9-5-9 5v8l9 5 9-5V8zM3 8l9 5 9-5M12 13v8"/></symbol>
<symbol id="i-users" viewBox="0 0 24 24"><circle cx="9" cy="8" r="3.5"/><path d="M2 20c0-3.5 3-6 7-6s7 2.5 7 6M16 4.5a3.5 3.5 0 010 7M18 14.3c2.3.7 4 2.5 4 5.7"/></symbol>
<symbol id="i-cart" viewBox="0 0 24 24"><path d="M3 4h2l2.4 11h11l2-8H6"/><circle cx="9" cy="20" r="1.4"/><circle cx="17" cy="20" r="1.4"/></symbol>
<symbol id="i-hand" viewBox="0 0 24 24"><path d="M12 3v11M8 7l4-4 4 4M4 14v5a2 2 0 002 2h12a2 2 0 002-2v-5"/></symbol>
<symbol id="i-in" viewBox="0 0 24 24"><path d="M12 3v12M7 10l5 5 5-5M4 20h16"/></symbol>
<symbol id="i-ret" viewBox="0 0 24 24"><path d="M9 14L4 9l5-5M4 9h10a6 6 0 010 12h-3"/></symbol>
<symbol id="i-doc" viewBox="0 0 24 24"><path d="M14 3H7a2 2 0 00-2 2v14a2 2 0 002 2h10a2 2 0 002-2V8l-5-5zM14 3v5h5M9 13h6M9 17h6"/></symbol>
<symbol id="i-cog" viewBox="0 0 24 24"><circle cx="12" cy="12" r="3"/><path d="M19.4 15a1.7 1.7 0 00.3 1.8l.1.1a2 2 0 11-2.8 2.8l-.1-.1a1.7 1.7 0 00-1.8-.3 1.7 1.7 0 00-1 1.5V21a2 2 0 11-4 0v-.1a1.7 1.7 0 00-1-1.5 1.7 1.7 0 00-1.8.3l-.1.1a2 2 0 11-2.8-2.8l.1-.1a1.7 1.7 0 00.3-1.8 1.7 1.7 0 00-1.5-1H3a2 2 0 110-4h.1a1.7 1.7 0 001.5-1 1.7 1.7 0 00-.3-1.8l-.1-.1a2 2 0 112.8-2.8l.1.1a1.7 1.7 0 001.8.3h0a1.7 1.7 0 001-1.5V3a2 2 0 114 0v.1a1.7 1.7 0 001 1.5h0a1.7 1.7 0 001.8-.3l.1-.1a2 2 0 112.8 2.8l-.1.1a1.7 1.7 0 00-.3 1.8v0a1.7 1.7 0 001.5 1H21a2 2 0 110 4h-.1a1.7 1.7 0 00-1.5 1z"/></symbol>
<symbol id="i-more" viewBox="0 0 24 24"><circle cx="5" cy="12" r="1.5"/><circle cx="12" cy="12" r="1.5"/><circle cx="19" cy="12" r="1.5"/></symbol>
<symbol id="i-plus" viewBox="0 0 24 24"><path d="M12 5v14M5 12h14"/></symbol>
<symbol id="i-search" viewBox="0 0 24 24"><circle cx="11" cy="11" r="7"/><path d="M20 20l-4-4"/></symbol>
<symbol id="i-x" viewBox="0 0 24 24"><path d="M6 6l12 12M18 6L6 18"/></symbol>
<symbol id="i-print" viewBox="0 0 24 24"><path d="M6 9V3h12v6M6 18H4v-7h16v7h-2M7 14h10v7H7z"/></symbol>
<symbol id="i-out" viewBox="0 0 24 24"><path d="M9 21H5a2 2 0 01-2-2V5a2 2 0 012-2h4M16 17l5-5-5-5M21 12H9"/></symbol>
<symbol id="i-eye" viewBox="0 0 24 24"><path d="M1 12s4-7 11-7 11 7 11 7-4 7-11 7S1 12 1 12z"/><circle cx="12" cy="12" r="3"/></symbol>
<symbol id="i-back" viewBox="0 0 24 24"><path d="M15 18l-6-6 6-6"/></symbol>
<symbol id="i-wallet" viewBox="0 0 24 24"><path d="M3 7a2 2 0 012-2h13v4M3 7v11a2 2 0 002 2h15V9H5a2 2 0 01-2-2zM16 14.5h2"/></symbol>
<symbol id="i-truck" viewBox="0 0 24 24"><path d="M2 6h11v10H2zM13 9h4l4 4v3h-8M6 19a1.7 1.7 0 100-.01M17 19a1.7 1.7 0 100-.01"/></symbol>
<symbol id="i-cash" viewBox="0 0 24 24"><rect x="2" y="6" width="20" height="12" rx="2"/><circle cx="12" cy="12" r="2.6"/></symbol>
<symbol id="i-chart" viewBox="0 0 24 24"><path d="M4 20V4M4 20h16M8 16v-5M12 16V8M16 16v-3"/></symbol>
<symbol id="i-cog2" viewBox="0 0 24 24"><path d="M12 2v4M12 18v4M4.9 4.9l2.8 2.8M16.3 16.3l2.8 2.8M2 12h4M18 12h4M4.9 19.1l2.8-2.8M16.3 7.7l2.8-2.8"/></symbol>
<symbol id="i-receipt" viewBox="0 0 24 24"><path d="M6 3h12v18l-3-2-3 2-3-2-3 2zM9 8h6M9 12h6"/></symbol><symbol id="i-help" viewBox="0 0 24 24"><circle cx="12" cy="12" r="9"/><path d="M9.5 9.3a2.6 2.6 0 015 .9c0 1.7-2.5 2.1-2.5 3.6M12 17h.01"/></symbol><symbol id="i-edit" viewBox="0 0 24 24"><path d="M4 20h4L19 9l-4-4L4 16zM13.5 6.5l4 4"/></symbol></defs></svg>

<div id="login" class="auth hidden">
 <div class="hero"><h1>Quản lý<br>bán hàng</h1><p>Bán hàng, công nợ, nhập hàng và tồn kho trên một nơi duy nhất, dùng được cả trên điện thoại và máy tính.</p>
  <ul><li>✓ Giá vốn bình quân tự tính, lãi lỗ chính xác</li><li>✓ In phiếu bán, gửi ảnh phiếu cho khách</li><li>✓ Phân quyền quản trị / nhân viên</li></ul></div>
 <div class="form"><div class="box">
  <div class="logo"><span class="m"><svg class="i"><use href="#i-box"/></svg></span>Quản lý bán hàng</div>
  <h2 class="pt">Đăng nhập</h2><p class="sub">Nhập tài khoản được cấp để tiếp tục.</p>
  <label>Tên đăng nhập</label><input id="lu" autocomplete="username" autocapitalize="none" spellcheck="false">
  <label>Mật khẩu</label><div class="pw"><input id="lp" type="password" autocomplete="current-password"><button type="button" id="lpe" aria-label="Hiện mật khẩu"><svg class="i"><use href="#i-eye"/></svg></button></div>
  <div id="lmsg" class="err"></div>
  <button id="lbtn" class="btn block">Đăng nhập</button>
 <div class="smft"><b>SONMATE</b><span>Designed &amp; Developed by Sonmate</span><span>© 2026 Sonmate. All rights reserved.</span></div>
 </div></div>
</div>

<div id="chpw" class="auth hidden"><div class="form"><div class="box">
  <div class="logo"><span class="m"><svg class="i"><use href="#i-box"/></svg></span>Quản lý bán hàng</div>
  <h2 class="pt">Đổi mật khẩu</h2><p class="sub" id="chnote">Lần đăng nhập đầu tiên cần đặt mật khẩu mới, tối thiểu 8 ký tự.</p>
  <label>Mật khẩu hiện tại</label><input id="po" type="password" autocomplete="current-password">
  <label>Mật khẩu mới</label><input id="pn" type="password" autocomplete="new-password">
  <label>Nhập lại mật khẩu mới</label><input id="pn2" type="password" autocomplete="new-password">
  <div id="pmsg" class="err"></div>
  <button id="pbtn" class="btn block">Lưu mật khẩu</button>
  <button id="pcancel" class="btn sec block hidden" style="margin-top:10px">Hủy</button>
<div class="smft"><b>SONMATE</b><span>Designed &amp; Developed by Sonmate</span><span>© 2026 Sonmate. All rights reserved.</span></div>
</div></div></div>

<div id="app" class="hidden">
 <aside id="side"><div class="brand"><span class="logo"><span class="m"><svg class="i"><use href="#i-box"/></svg></span></span>Quản lý bán hàng</div><nav id="snav"></nav><div class="me"><b id="meN"></b><div class="mut" id="meR"></div><button class="btn sec sm block" id="sout" style="margin-top:10px"><svg class="i"><use href="#i-out"/></svg>Đăng xuất</button></div></aside>
 <div id="wrap"><header id="top"><div style="display:flex;align-items:center"><button class="btn sec sm hidden" id="thome">‹ Trang chủ</button><b id="ttl">Quản lý bán hàng</b></div><button class="btn sec sm" id="tout"><svg class="i"><use href="#i-out"/></svg></button></header><main id="main"></main><footer id="smft"><div class="smft"><b>SONMATE</b><span>Designed &amp; Developed by Sonmate</span><span>© 2026 Sonmate. All rights reserved.</span></div></footer></div>
 <nav id="bn"></nav>
</div>
<div id="toast" class="hidden"></div>
<div id="ovl" class="ov hidden"></div>

<script>
var S = {token: null, name: '', role: '', cfg: {}, prods: [], cust: [], sup: [], view: ''};
var $ = function (id) { return document.getElementById(id); };
function esc(s) { return String(s == null ? '' : s).replace(/[&<>"]/g, function (c) { return {'&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;'}[c]; }); }
function fmt(n) { return Number(n || 0).toLocaleString('vi-VN'); }
function ic(n) { return '<svg class="i"><use href="#i-' + n + '"/></svg>'; }
function today() { var d = new Date(); return d.getFullYear() + '-' + ('0' + (d.getMonth() + 1)).slice(-2) + '-' + ('0' + d.getDate()).slice(-2); }
var tt;
function toast(m, err) { var t = $('toast'); t.textContent = m; t.className = err ? 'err' : ''; clearTimeout(tt); tt = setTimeout(function () { t.className = 'hidden'; }, err ? 6000 : 2600); }
function run(fn, a) { return new Promise(function (ok, no) { var r = google.script.run.withSuccessHandler(ok).withFailureHandler(no); r[fn].apply(r, a); }); }
function call(action, p) {
  return run('api', [S.token, action, p || {}]).catch(function (e) {
    var m = String(e && e.message || e);
    if (m.indexOf('HET_PHIEN') >= 0) { toLogin('Phiên đã hết hạn, vui lòng đăng nhập lại.'); throw new Error('Hết phiên'); }
    throw new Error(m.replace(/^Error:\s*/, ''));
  });
}
function guard(btn, fn) { if (btn) btn.disabled = true; return fn().catch(function (e) { toast(e.message, true); }).then(function () { if (btn) btn.disabled = false; }); }
function save(k, v) { try { sessionStorage.setItem(k, v); } catch (e) {} }
function load(k) { try { return sessionStorage.getItem(k); } catch (e) { return null; } }
function sheet(html) { var o = $('ovl'); o.innerHTML = '<div class="sheet">' + html + '</div>'; o.classList.remove('hidden'); o.onclick = function (e) { if (e.target === o) closeSheet(); }; }
function closeSheet() { $('ovl').classList.add('hidden'); $('ovl').innerHTML = ''; }
function confirmBox(msg, label) {
  return new Promise(function (ok) {
    sheet('<h3>Xác nhận</h3><p style="margin:10px 0 18px">' + esc(msg) + '</p><div class="row"><button class="btn sec" id="cn">Hủy</button><button class="btn red" id="cy">' + esc(label || 'Đồng ý') + '</button></div>');
    $('cn').onclick = function () { closeSheet(); ok(false); }; $('cy').onclick = function () { closeSheet(); ok(true); };
  });
}
function empty(icon, text) { return '<div class="empty">' + ic(icon) + '<div>' + text + '</div></div>'; }
function skel() { return '<div class="sk"></div><div class="sk"></div><div class="sk"></div>'; }

/* ----- đăng nhập ----- */
function toLogin(msg) {
  S.token = null; save('tk', ''); closeSheet();
  $('app').classList.add('hidden'); $('chpw').classList.add('hidden'); $('login').classList.remove('hidden');
  $('lmsg').textContent = msg || ''; $('lp').value = '';
}
$('lbtn').onclick = doLogin;
$('lp').onkeydown = function (e) { if (e.key === 'Enter') doLogin(); };
$('lpe').onclick = function () { $('lp').type = $('lp').type === 'password' ? 'text' : 'password'; };
function doLogin() {
  var b = $('lbtn'); b.disabled = true; $('lmsg').textContent = '';
  run('login', [$('lu').value, $('lp').value]).then(function (r) {
    b.disabled = false;
    if (!r.ok) { $('lmsg').textContent = r.msg; return; }
    S.token = r.token; S.name = r.name; S.role = r.role; save('tk', r.token);
    $('login').classList.add('hidden');
    if (r.must) { $('chpw').classList.remove('hidden'); $('po').value = $('lp').value; $('pcancel').classList.add('hidden'); } else startApp();
  }).catch(function (e) { b.disabled = false; $('lmsg').textContent = e.message; });
}
$('pbtn').onclick = function () {
  var n = $('pn').value, m = $('pmsg'); m.textContent = '';
  if (n.length < 8) { m.textContent = 'Mật khẩu mới tối thiểu 8 ký tự.'; return; }
  if (n !== $('pn2').value) { m.textContent = 'Hai lần nhập chưa giống nhau.'; return; }
  var b = $('pbtn'); b.disabled = true;
  run('changePassword', [S.token, $('po').value, n]).then(function () {
    b.disabled = false; $('chpw').classList.add('hidden'); $('po').value = $('pn').value = $('pn2').value = ''; toast('Đã đổi mật khẩu.'); startApp();
  }).catch(function (e) { b.disabled = false; m.textContent = String(e.message).replace(/^Error:\s*/, ''); });
};
$('pcancel').onclick = function () { $('chpw').classList.add('hidden'); $('app').classList.remove('hidden'); };
function doOut() { run('logout', [S.token]).then(function () { toLogin('Đã đăng xuất.'); }); }
$('sout').onclick = doOut; $('tout').onclick = doOut;
function startApp() {
  call('me').then(function (me) {
    S.name = me.name; S.role = me.role; S.cfg = me.cfg;
    $('meN').textContent = me.name; $('meR').textContent = me.role === 'admin' ? 'Quản trị viên' : 'Nhân viên';
    $('app').classList.remove('hidden');
    return reload();
  }).then(function () { buildNav(); go('home'); }).catch(function (e) { toast(e.message, true); });
}

/* ----- điều hướng ----- */
var NAV = [['home', 'Tổng quan', 'home', 0], ['ban', 'Bán hàng', 'cart', 0], ['phieu', 'Phiếu bán', 'doc', 0], ['hd', 'Hóa đơn', 'receipt', 0], ['kh', 'Khách hàng', 'users', 0], ['no', 'Công nợ', 'wallet', 0], ['nhap', 'Nhập hàng', 'in', 0], ['kho', 'Kho hàng', 'box', 0], ['sp', 'Sản phẩm', 'tag', 0], ['ncc', 'Nhà cung cấp', 'truck', 0], ['tc', 'Thu - chi', 'cash', 0], ['cp', 'Chi phí', 'cog2', 1], ['bc', 'Báo cáo', 'chart', 1], ['cai', 'Tài khoản & cài đặt', 'cog', 0], ['help', 'Trợ giúp', 'help', 0]];
var MAIN = ['home', 'ban', 'no', 'kho'];
function navList() { return NAV.filter(function (n) { return !n[3] || S.role === 'admin'; }); }
function title(v) { if (v === 'sua') return 'Sửa phiếu bán'; for (var i = 0; i < NAV.length; i++) if (NAV[i][0] === v) return NAV[i][1]; return ''; }
function applyBrand() {
  var n = (S.cfg && S.cfg.ngan) || 'Quản lý bán hàng', b = document.querySelector('#side .brand');
  if (b && b.lastChild) b.lastChild.nodeValue = n;
  document.title = n;
}
function buildNav() {
  applyUI(); applyBrand();
  var L = navList();
  $('snav').innerHTML = L.map(function (n) { return '<a data-v="' + n[0] + '">' + ic(n[2]) + n[1] + '</a>'; }).join('');
  $('bn').innerHTML = L.filter(function (n) { return MAIN.indexOf(n[0]) >= 0; }).map(function (n) { return '<a data-v="' + n[0] + '">' + ic(n[2]) + n[1] + '</a>'; }).join('') + '<a id="more">' + ic('more') + 'Thêm</a>';
  Array.prototype.forEach.call(document.querySelectorAll('#snav a,#bn a[data-v]'), function (a) { a.onclick = function () { go(a.getAttribute('data-v')); }; });
  $('more').onclick = function () {
    sheet('<h3 style="margin-bottom:6px">Chức năng khác</h3>' + L.filter(function (n) { return MAIN.indexOf(n[0]) < 0; }).map(function (n) { return '<div class="mi" data-v="' + n[0] + '">' + ic(n[2]) + n[1] + '</div>'; }).join(''));
    Array.prototype.forEach.call($('ovl').querySelectorAll('.mi'), function (a) { a.onclick = function () { closeSheet(); go(a.getAttribute('data-v')); }; });
  };
}
function go(v, arg) {
  S.view = v; S.onSum = null; $('ttl').textContent = title(v); if ($('thome')) $('thome').classList.toggle('hidden', !(S.ui === 'don' && v !== 'home'));
  Array.prototype.forEach.call(document.querySelectorAll('#snav a,#bn a[data-v]'), function (a) { a.classList.toggle('on', a.getAttribute('data-v') === v); });
  $('more').classList.toggle('on', MAIN.indexOf(v) < 0);
  $('main').innerHTML = skel(); window.scrollTo(0, 0);
  Promise.resolve(V[v](arg)).catch(function (e) { $('main').innerHTML = '<div class="card">' + esc(e.message) + '</div>'; });
}
function head(t, s, extra) { return '<div class="bar"><div><h2 class="pt">' + t + '</h2>' + (s ? '<p class="sub">' + s + '</p>' : '') + '</div>' + (extra || '') + '</div>'; }
function reload() { return Promise.all([call('products'), call('customers'), call('suppliers')]).then(function (r) { S.prods = r[0]; S.cust = r[1]; S.sup = r[2]; }); }
function dl() {
  return '<datalist id="dlp">' + S.prods.filter(function (p) { return !p.an; }).map(function (p) { return '<option value="' + esc(p.ma + ' - ' + p.ten) + '">'; }).join('') + '</datalist>' +
    '<datalist id="dlc">' + S.cust.map(function (c) { return '<option value="' + esc(c.ma + ' - ' + c.ten) + '">'; }).join('') + '</datalist>' +
    '<datalist id="dln">' + S.sup.map(function (c) { return '<option value="' + esc(c.ma + ' - ' + c.ten) + '">'; }).join('') + '</datalist>';
}
function maOf(v) { return String(v || '').split(' - ')[0].trim(); }
function prodOf(ma) { for (var i = 0; i < S.prods.length; i++) if (S.prods[i].ma === ma) return S.prods[i]; return null; }
function custOf(ma) { for (var i = 0; i < S.cust.length; i++) if (S.cust[i].ma === ma) return S.cust[i]; return null; }
function supOf(ma) { for (var i = 0; i < S.sup.length; i++) if (S.sup[i].ma === ma) return S.sup[i]; return null; }
function isAdm() { return S.role === 'admin'; }
function tabsBar(items, cur, id) {
  return '<div class="noprint" style="display:flex;gap:8px;margin-bottom:16px;flex-wrap:wrap" id="' + id + '">' + items.map(function (t) { return '<button class="btn sm ' + (cur === t[0] ? '' : 'sec') + '" data-t="' + t[0] + '">' + t[1] + '</button>'; }).join('') + '</div>';
}
function money(n) { return fmt(Math.round(n)) + ' đ'; }

/* ----- dòng hàng ----- */
function addLine(box, mode) {
  var d = document.createElement('div'); d.className = 'line p3';
  d.innerHTML = '<input class="lm" list="dlp" placeholder="Chọn hoặc gõ sản phẩm"><input class="ls" type="number" inputmode="decimal" min="0" step="any" placeholder="SL">' +
    (mode === 'ban' ? '<input class="lg" type="number" inputmode="numeric" min="0" placeholder="Giá (bỏ trống = giá bán)">' : '<input class="lg" type="number" inputmode="numeric" min="0" placeholder="Thành tiền cả dòng">') +
    '<div class="ft"><span class="info"></span><button class="x" type="button" aria-label="Xóa dòng">' + ic('x') + '</button></div>';
  d.querySelector('.x').onclick = function () { d.remove(); sum(mode); };
  Array.prototype.forEach.call(d.querySelectorAll('input'), function (i) { i.oninput = function () { sum(mode); }; });
  box.appendChild(d);
}
function readLines(box, mode) {
  return Array.prototype.map.call(box.querySelectorAll('.line'), function (d) {
    var g = d.querySelector('.lg').value;
    var o = {ma: maOf(d.querySelector('.lm').value), sl: d.querySelector('.ls').value};
    if (mode === 'ban') o.gia = g; else o.tong = g;
    return o;
  }).filter(function (i) { return i.ma || i.sl || i.tong || i.gia; });
}
function sum(mode) {
  var box = $('lines'); if (!box) return;
  var t = 0;
  Array.prototype.forEach.call(box.querySelectorAll('.line'), function (d) {
    var p = prodOf(maOf(d.querySelector('.lm').value)), sl = +d.querySelector('.ls').value || 0, g = d.querySelector('.lg').value, info = d.querySelector('.info');
    if (!p) { info.textContent = ''; return; }
    if (mode === 'ban') {
      var gia = g !== '' ? +g : p.giaban, tt = gia * sl; t += tt;
      info.innerHTML = fmt(gia) + ' × ' + sl + ' = <b>' + fmt(tt) + ' đ</b> · tồn ' + p.ton + (sl > p.ton ? ' <span style="color:var(--red)">(không đủ)</span>' : '');
    } else {
      var tong = +g || 0; t += tong;
      info.innerHTML = (sl > 0 && tong > 0 ? 'Đơn giá nhập ≈ <b>' + fmt(Math.round(tong / sl)) + ' đ</b>' : 'Nhập số lượng và thành tiền') + ' · tồn ' + p.ton;
    }
  });
  var c = $('f_cuoc') ? (+$('f_cuoc').value || 0) : 0;
  if ($('tong')) $('tong').textContent = fmt(t) + ' đ';
  if ($('tong2')) $('tong2').textContent = fmt(t + c) + ' đ';
  if (S.onSum) S.onSum(t + c);
}
function pickCust(inputId) { return maOf($(inputId).value); }
function newCustForm(done) {
  sheet('<h3>Thêm khách hàng</h3><label>Tên khách hàng</label><input id="n_ten"><label>Điện thoại</label><input id="n_sdt" inputmode="tel"><label>Địa chỉ</label><input id="n_dc"><div class="row" style="margin-top:16px"><button class="btn sec" id="n_x">Đóng</button><button class="btn" id="n_ok">Lưu</button></div>');
  $('n_x').onclick = closeSheet;
  $('n_ok').onclick = function () {
    guard($('n_ok'), function () {
      return call('saveCust', {ten: $('n_ten').value, sdt: $('n_sdt').value, diachi: $('n_dc').value}).then(function (r) { return reload().then(function () { closeSheet(); toast('Đã thêm khách hàng.'); done(r.ma); }); });
    });
  };
}

var V = {};
/* ----- tổng quan ----- */
V.home = function () {
  if (S.ui === 'don') return homeSimple();
  return call('dash').then(function (d) {
    var mx = Math.max.apply(null, d.tuan.map(function (x) { return x.v; }).concat([1])), a = isAdm();
    $('main').innerHTML = head('Xin chào, ' + esc(S.name), 'Tình hình kinh doanh hôm nay') +
      '<div class="kpis"><div class="kpi g"><small>Doanh thu hôm nay</small><b>' + money(d.homnay.dt) + '</b><span>' + d.homnay.phieu + ' phiếu · đã thu ' + money(d.thu) + '</span></div>' +
      '<div class="kpi"><small>Doanh thu tháng này</small><b>' + money(d.thang.dt) + '</b><span>' + d.thang.phieu + ' phiếu' + (a ? ' · lãi gộp ' + money(d.thang.lai) : '') + '</span></div>' +
      '<div class="kpi a"><small>Khách đang nợ</small><b>' + money(d.no.kh) + '</b><span>Đã gồm cước thu hộ</span></div>' +
      (a ? '<div class="kpi b"><small>Giá trị tồn (giá vốn BQ)</small><b>' + money(d.ton.giatri) + '</b><span>Nợ nhà cung cấp ' + money(d.no.ncc) + '</span></div>' : '<div class="kpi b"><small>Nợ nhà cung cấp</small><b>' + money(d.no.ncc) + '</b></div>') + '</div>' +
      '<div class="row" style="align-items:start"><div class="card"><h3>Doanh thu 7 ngày gần nhất</h3><div class="chart">' + d.tuan.map(function (x) { return '<div title="' + fmt(x.v) + ' đ"><i style="height:' + Math.round(x.v / mx * 100) + '%"></i>' + esc(x.d) + '</div>'; }).join('') + '</div></div>' +
      '<div class="card"><h3>Sắp hết hàng</h3>' + (d.canh.length ? d.canh.map(function (r) { return '<div class="li" style="padding:9px 0;border-bottom:1px solid var(--line)"><div class="l"><b>' + esc(r.ten) + '</b><span class="mut">' + esc(r.ma) + '</span></div><div class="r"><b>' + r.ton + '</b> <span class="tag ' + (r.ton <= 0 ? 'out' : 'low') + '">' + (r.ton <= 0 ? 'Hết hàng' : 'Sắp hết') + '</span></div></div>'; }).join('') : empty('box', 'Chưa có mặt hàng nào sắp hết.')) + '</div>' +
      '<div class="card"><h3>Khách nợ nhiều nhất</h3>' + (d.no.top.length ? d.no.top.map(function (r) { return '<div class="li" style="padding:9px 0;border-bottom:1px solid var(--line)"><b>' + esc(r.ten) + '</b><b>' + money(r.con) + '</b></div>'; }).join('') : empty('wallet', 'Không có khách nợ.')) + '</div>' +
      (a ? '<div class="card"><h3>Doanh thu năm nay</h3><div style="font-size:22px;font-weight:750;margin:8px 0">' + money(d.nam.dt) + '</div><div style="height:10px;background:#e2e8f0;border-radius:99px;overflow:hidden"><i style="display:block;height:100%;width:' + Math.min(100, Math.round(d.nam.dt / d.mien * 100)) + '%;background:var(--p)"></i></div><p class="mut" style="margin:8px 0 0">So với mốc ' + fmt(d.mien) + ' đ/năm (mức tham khảo hộ kinh doanh miễn thuế GTGT và TNCN, nên hỏi chi cục thuế để chắc). Cước thu hộ không tính vào doanh thu.</p></div>' : '') + '</div>' +
      '<div class="row"><button class="btn" id="q1">' + ic('cart') + 'Tạo phiếu bán</button><button class="btn soft" id="q2">' + ic('in') + 'Nhập hàng</button><button class="btn soft" id="q3">' + ic('wallet') + 'Thu tiền khách</button></div>';
    $('q1').onclick = function () { go('ban'); }; $('q2').onclick = function () { go('nhap'); }; $('q3').onclick = function () { go('tc'); };
  });
};
/* ----- bán hàng ----- */
V.ban = function () {
  if (S.ui === 'don') return banSimple();
  return reload().then(function () {
    $('main').innerHTML = dl() + head('Bán hàng', 'Bỏ trống giá thì lấy giá bán trong danh mục. Cước vận chuyển chỉ là tiền thu hộ, không tính doanh thu.') +
      '<div class="card"><div class="row"><div><label>Ngày bán</label><input id="f_ngay" type="date" value="' + today() + '"></div><div><label>Khách hàng</label><div style="display:flex;gap:8px"><input id="f_khach" list="dlc" placeholder="Chọn hoặc gõ tên khách"><button class="btn soft" id="nc" type="button" style="padding:0 12px">' + ic('plus') + '</button></div></div></div></div>' +
      '<div class="card"><h3 style="margin-bottom:12px">Mặt hàng</h3><div id="lines"></div><button class="btn soft sm" id="addl" type="button">' + ic('plus') + 'Thêm dòng</button>' +
      '<div class="row"><div><label>Cước vận chuyển (thu hộ)</label><input id="f_cuoc" type="number" inputmode="numeric" min="0" placeholder="0"></div><div><label>Khách trả ngay</label><input id="f_thu" type="number" inputmode="numeric" min="0" placeholder="0"></div><div><label>Hình thức</label><select id="f_ht"><option>Tiền mặt</option><option>Chuyển khoản</option></select></div></div>' +
      '<div class="tot"><span>Tiền hàng (doanh thu)</span><b id="tong">0 đ</b></div><div class="tot" style="margin-top:-4px"><span>Khách phải trả (hàng + cước)</span><b id="tong2">0 đ</b></div><button id="save" class="btn block">Lưu phiếu bán &amp; xem phiếu</button></div>';
    var box = $('lines'); addLine(box, 'ban'); addLine(box, 'ban');
    $('addl').onclick = function () { addLine(box, 'ban'); };
    $('f_cuoc').oninput = function () { sum('ban'); };
    $('nc').onclick = function () { newCustForm(function (ma) { var c = custOf(ma); $('f_khach').value = c.ma + ' - ' + c.ten; var o = $('dlc'); o.innerHTML += '<option value="' + esc(c.ma + ' - ' + c.ten) + '">'; }); };
    $('save').onclick = function () {
      guard($('save'), function () {
        return call('sale', {ngay: $('f_ngay').value, khach: pickCust('f_khach'), cuoc: $('f_cuoc').value, thu: $('f_thu').value, ht: $('f_ht').value, items: readLines(box, 'ban')}).then(function (r) { toast('Đã lưu phiếu ' + r.id); return reload().then(function () { go('phieu', {id: r.id}); }); });
      });
    };
  });
};
/* ----- phiếu bán ----- */
function docSo(n) {
  n = Math.round(n); if (!n) return 'Không đồng chẵn';
  var d = ['không', 'một', 'hai', 'ba', 'bốn', 'năm', 'sáu', 'bảy', 'tám', 'chín'];
  function g(x, full) {
    var tr = Math.floor(x / 100), ch = Math.floor(x % 100 / 10), dv = x % 10, s = '';
    if (tr > 0 || full) s += d[tr] + ' trăm ';
    if (ch > 1) s += d[ch] + ' mươi '; else if (ch == 1) s += 'mười '; else if (dv > 0 && (tr > 0 || full)) s += 'lẻ ';
    if (dv > 0) { if (dv == 1 && ch > 1) s += 'mốt'; else if (dv == 5 && ch > 0) s += 'lăm'; else s += d[dv]; }
    return s.trim();
  }
  var ty = Math.floor(n / 1e9), tri = Math.floor(n % 1e9 / 1e6), ng = Math.floor(n % 1e6 / 1e3), dn = n % 1e3, t = '';
  if (ty) t += g(ty, false) + ' tỷ '; if (tri) t += g(tri, !!ty) + ' triệu '; if (ng) t += g(ng, !!(ty || tri)) + ' nghìn '; if (dn) t += g(dn, !!(ty || tri || ng));
  t = t.trim(); return t.charAt(0).toUpperCase() + t.slice(1) + ' đồng chẵn';
}
function docHTML(d) {
  var c = d.cfg, phai = d.tong + d.cuoc;
  var h = '<div class="doc"><div class="hd"><div><b style="font-size:18px">' + esc(c.ten) + '</b>' + (c.diachi ? '<div>Địa chỉ: ' + esc(c.diachi) + '</div>' : '') + (c.sdt ? '<div>ĐT: ' + esc(c.sdt) + '</div>' : '') + '</div></div><h1>PHIẾU BÁN HÀNG</h1><div style="text-align:center">Ngày ' + esc(d.ngay) + ' &nbsp; Số phiếu: ' + esc(d.id) + '</div>' +
    '<p><b>Khách hàng: ' + esc(d.kh.ten) + '</b>' + (d.kh.sdt ? '<br>Điện thoại: ' + esc(d.kh.sdt) : '') + (d.kh.diachi ? '<br>Địa chỉ: ' + esc(d.kh.diachi) : '') + '</p>' +
    '<table><tr><th>STT</th><th>Tên hàng hóa</th><th>ĐVT</th><th class="n">Số lượng</th><th class="n">Đơn giá</th><th class="n">Thành tiền</th></tr>' +
    d.items.map(function (i, k) { return '<tr><td>' + (k + 1) + '</td><td>' + esc(i.ten) + '</td><td>' + esc(i.dvt) + '</td><td class="n">' + i.sl + '</td><td class="n">' + fmt(i.gia) + '</td><td class="n">' + fmt(i.tt) + '</td></tr>'; }).join('') +
    '<tr><td colspan="5"><b>Cộng tiền hàng</b></td><td class="n"><b>' + fmt(d.tong) + '</b></td></tr>' +
    (d.cuoc ? '<tr><td colspan="5">Cước vận chuyển (thu hộ)</td><td class="n">' + fmt(d.cuoc) + '</td></tr>' : '') +
    '<tr><td colspan="5"><b>Tổng thanh toán</b></td><td class="n"><b>' + fmt(phai) + '</b></td></tr>' +
    (d.thu ? '<tr><td colspan="5">Đã thanh toán khi mua</td><td class="n">' + fmt(d.thu) + '</td></tr><tr><td colspan="5"><b>Còn lại phiếu này</b></td><td class="n"><b>' + fmt(phai - d.thu) + '</b></td></tr>' : '') +
    '<tr><td colspan="6"><b>Bằng chữ:</b> ' + docSo(phai - (d.thu || 0)) + '</td></tr></table>' +
    '<p>Công nợ hiện tại của khách (tất cả phiếu): <b>' + fmt(d.conno) + ' đ</b>' + (c.nganhang ? '<br>Thanh toán chuyển khoản: ' + esc(c.nganhang) : '') + '</p>' +
    '<div class="sig"><div><b>Người nhận hàng</b><br><i>(Ký, họ tên)</i></div><div><b>Người bán</b><br><i>(Ký, họ tên)</i></div></div></div>';
  return h;
}
V.phieu = function (arg) {
  arg = arg || {};
  if (arg.id) {
    return call('getDoc', {id: arg.id}).then(function (d) {
      $('main').innerHTML = '<div class="noprint"><div style="display:flex;gap:10px;margin-bottom:14px;flex-wrap:wrap"><button class="btn" id="shr">' + ic('in') + 'Gửi ảnh cho khách</button><button class="btn soft" id="pr">' + ic('print') + 'In / Lưu PDF</button><button class="btn sec" id="bk">' + ic('back') + 'Danh sách</button>' + (isAdm() ? '<button class="btn soft" id="ed">' + ic('edit') + 'Sửa phiếu</button><button class="btn red" id="dl">' + ic('x') + 'Xóa phiếu</button>' : '') + '</div></div>' + docHTML(d);
      $('pr').onclick = function () { window.print(); }; $('shr').onclick = function () { shareInvoice(d); }; $('bk').onclick = function () { go('phieu'); };
      if (isAdm()) $('ed').onclick = function () { go('sua', {id: d.id, back: 'phieu'}); };
      if (isAdm()) $('dl').onclick = function () {
        confirmBox('Xóa phiếu ' + d.id + ' của ' + d.kh.ten + '? Các dòng hàng bị xóa khỏi Bán hàng và Lịch sử mua, tồn kho được hoàn lại. Công nợ của khách giảm ' + fmt(d.tong + d.cuoc - d.thu) + ' đ (từ ' + fmt(d.conno) + ' đ còn ' + fmt(d.conno - d.tong - d.cuoc + d.thu) + ' đ)' + (d.thu ? ', phiếu thu ghi kèm khi bán (' + fmt(d.thu) + ' đ) cũng bị xóa' : '') + '. Phiếu thu khác có ghi số phiếu này cũng bị xóa. Có ghi nhật ký.', 'Xóa phiếu').then(function (y) {
          if (y) guard($('dl'), function () { return call('delDoc', {id: d.id}).then(function (r) { toast('Đã xóa phiếu ' + d.id + '. Công nợ ' + r.ten + ': ' + fmt(r.truoc) + ' → ' + fmt(r.sau) + ' đ'); return reload().then(function () { go('phieu'); }); }); });
        });
      };
    });
  }
  $('main').innerHTML = head('Phiếu bán', 'Chọn phiếu để xem, in hoặc xóa') + '<div class="search" style="margin-bottom:14px">' + ic('search') + '<input id="q" placeholder="Tìm số phiếu hoặc tên khách"></div><div id="pl" class="grid"></div>';
  function draw() {
    return call('docs', {q: $('q').value}).then(function (ls) {
      $('pl').innerHTML = ls.map(function (x) {
        return '<div class="card click li" data-id="' + esc(x.id) + '" style="margin:0"><div class="l"><b>' + esc(x.id) + ' · ' + esc(x.ten) + '</b><span class="mut">' + esc(x.ngay) + ' · ' + x.dong + ' dòng' + (x.cuoc ? ' · cước ' + fmt(x.cuoc) : '') + '</span></div><div class="r"><b>' + fmt(x.tong) + ' đ</b>' + (x.lai !== undefined ? '<div class="mut">lãi ' + fmt(Math.round(x.lai)) + '</div>' : '') + '</div></div>';
      }).join('') || '<div style="grid-column:1/-1">' + empty('doc', 'Chưa có phiếu nào.') + '</div>';
      Array.prototype.forEach.call($('pl').querySelectorAll('.card[data-id]'), function (c) { c.onclick = function () { go('phieu', {id: c.getAttribute('data-id')}); }; });
    });
  }
  var tm; $('q').oninput = function () { clearTimeout(tm); tm = setTimeout(draw, 300); };
  return draw();
};
/* ----- mã QR (byte, mức sửa lỗi M, phiên bản 1-10) + VietQR ----- */
var QR_ = (function () {
  var EC = [null, [26, 10, 1, 16, 0, 0], [44, 16, 1, 28, 0, 0], [70, 26, 1, 44, 0, 0], [100, 18, 2, 32, 0, 0], [134, 24, 2, 43, 0, 0], [172, 16, 4, 27, 0, 0], [196, 18, 4, 31, 0, 0], [242, 22, 2, 38, 2, 39], [292, 22, 3, 36, 2, 37], [346, 26, 4, 43, 1, 44]];
  var AL = [null, [], [6, 18], [6, 22], [6, 26], [6, 30], [6, 34], [6, 22, 38], [6, 24, 42], [6, 26, 46], [6, 28, 50]];
  var EXP = [], LOG = [], i, v = 1;
  for (i = 0; i < 255; i++) { EXP[i] = v; LOG[v] = i; v <<= 1; if (v & 256) v ^= 285; }
  for (i = 255; i < 512; i++) EXP[i] = EXP[i - 255];
  function mul(a, b) { return a && b ? EXP[LOG[a] + LOG[b]] : 0; }
  function rsGen(n) { var g = [1], k, j; for (k = 0; k < n; k++) { var ng = new Array(g.length + 1).fill(0); for (j = 0; j < g.length; j++) { ng[j] ^= g[j]; ng[j + 1] ^= mul(g[j], EXP[k]); } g = ng; } return g; }
  function rsEnc(data, n) { var g = rsGen(n), r = new Array(n).fill(0), k, j; data.forEach(function (b) { var f = b ^ r[0]; r.shift(); r.push(0); for (j = 0; j < n; j++) r[j] ^= mul(g[j + 1], f); }); return r; }
  function bch(v, poly, deg) { var r = v << deg, t; var pb = 0; for (t = poly; t > 0; t >>= 1) pb++; while (true) { var l = 0; for (t = r; t > 0; t >>= 1) l++; if (l < pb) break; r ^= poly << (l - pb); } return r; }
  function toBytes(s) { return unescape(encodeURIComponent(s)).split('').map(function (c) { return c.charCodeAt(0); }); }
  var memo = {};
  function make(text) { return memo[text] || (memo = {}, memo[text] = build(text)); }
  function build(text) {
    var by = toBytes(text), ver, cap;
    for (ver = 1; ver <= 9; ver++) { var e = EC[ver]; cap = e[2] * e[3] + e[4] * e[5]; if (by.length + 2 <= cap) break; }
    if (ver > 9) throw new Error('Nội dung QR quá dài');
    var e = EC[ver], bits = [];
    function put(val, n) { for (var k = n - 1; k >= 0; k--) bits.push((val >> k) & 1); }
    put(4, 4); put(by.length, 8); by.forEach(function (b) { put(b, 8); });
    var tot = cap * 8; put(0, Math.min(4, tot - bits.length)); while (bits.length % 8) bits.push(0);
    for (var pad = 0xEC; bits.length < tot; pad ^= 0xEC ^ 0x11) put(pad, 8);
    var cw = [], k, j; for (k = 0; k < bits.length; k += 8) { var b = 0; for (j = 0; j < 8; j++) b = b << 1 | bits[k + j]; cw.push(b); }
    var blocks = [], pos = 0, ecs = [];
    for (k = 0; k < e[2] + e[4]; k++) { var len = k < e[2] ? e[3] : e[5], d = cw.slice(pos, pos + len); pos += len; blocks.push(d); ecs.push(rsEnc(d, e[1])); }
    var out = [], maxd = Math.max(e[3], e[5]);
    for (k = 0; k < maxd; k++) blocks.forEach(function (d) { if (k < d.length) out.push(d[k]); });
    for (k = 0; k < e[1]; k++) ecs.forEach(function (d) { out.push(d[k]); });
    var N = ver * 4 + 17, M = [], F = [];
    for (k = 0; k < N; k++) { M.push(new Array(N).fill(0)); F.push(new Array(N).fill(false)); }
    function set(r, c, v, f) { if (r >= 0 && r < N && c >= 0 && c < N) { M[r][c] = v ? 1 : 0; if (f !== false) F[r][c] = true; } }
    function finder(r, c) { for (var a = -1; a <= 7; a++) for (var b = -1; b <= 7; b++) { var on = a >= 0 && a <= 6 && b >= 0 && b <= 6 && (a == 0 || a == 6 || b == 0 || b == 6 || (a >= 2 && a <= 4 && b >= 2 && b <= 4)); set(r + a, c + b, on); } }
    finder(0, 0); finder(0, N - 7); finder(N - 7, 0);
    for (k = 8; k < N - 8; k++) { set(6, k, k % 2 == 0); set(k, 6, k % 2 == 0); }
    var ap = AL[ver]; ap.forEach(function (r) { ap.forEach(function (c) { if ((r == 6 && c == 6) || (r == 6 && c == ap[ap.length - 1]) || (c == 6 && r == ap[ap.length - 1])) return; for (var a = -2; a <= 2; a++) for (var b = -2; b <= 2; b++) set(r + a, c + b, Math.max(Math.abs(a), Math.abs(b)) != 1); }); });
    for (k = 0; k < 9; k++) { F[8][k] = F[k][8] = true; } for (k = 0; k < 8; k++) { F[8][N - 1 - k] = F[N - 1 - k][8] = true; } set(N - 8, 8, 1);
    if (ver >= 7) { var vi = ver << 12 | bch(ver, 0x1F25, 12); for (k = 0; k < 18; k++) { var bt = (vi >> k) & 1, a = N - 11 + k % 3, b = Math.floor(k / 3); set(a, b, bt); set(b, a, bt); } }
    var bi = [], up = true, col, row;
    out.forEach(function (b) { for (var q = 7; q >= 0; q--) bi.push((b >> q) & 1); });
    var idx = 0;
    for (col = N - 1; col > 0; col -= 2) {
      if (col == 6) col--;
      for (var t = 0; t < N; t++) { row = up ? N - 1 - t : t; for (j = 0; j < 2; j++) { var cc = col - j; if (!F[row][cc]) { M[row][cc] = idx < bi.length ? bi[idx] : 0; idx++; } } }
      up = !up;
    }
    function mask(m, r, c) { switch (m) { case 0: return (r + c) % 2 == 0; case 1: return r % 2 == 0; case 2: return c % 3 == 0; case 3: return (r + c) % 3 == 0; case 4: return (Math.floor(r / 2) + Math.floor(c / 3)) % 2 == 0; case 5: return r * c % 2 + r * c % 3 == 0; case 6: return (r * c % 2 + r * c % 3) % 2 == 0; default: return ((r + c) % 2 + r * c % 3) % 2 == 0; } }
    function fmtBits(m, G) {
      var f = m, d = (f << 10 | bch(f, 0x537, 10)) ^ 0x5412, q;
      function bit(q) { return (d >> q) & 1; }
      for (q = 0; q <= 5; q++) G[q][8] = bit(q);
      G[7][8] = bit(6); G[8][8] = bit(7); G[8][7] = bit(8);
      for (q = 9; q < 15; q++) G[8][14 - q] = bit(q);
      for (q = 0; q < 8; q++) G[8][N - 1 - q] = bit(q);
      for (q = 8; q < 15; q++) G[N - 15 + q][8] = bit(q);
      G[N - 8][8] = 1;
    }
    function penalty(G) {
      var p = 0, r, c, run, s;
      for (r = 0; r < N; r++) { run = 1; for (c = 1; c < N; c++) { if (G[r][c] == G[r][c - 1]) { run++; if (run == 5) p += 3; else if (run > 5) p++; } else run = 1; } }
      for (c = 0; c < N; c++) { run = 1; for (r = 1; r < N; r++) { if (G[r][c] == G[r - 1][c]) { run++; if (run == 5) p += 3; else if (run > 5) p++; } else run = 1; } }
      for (r = 0; r < N - 1; r++) for (c = 0; c < N - 1; c++) { s = G[r][c]; if (s == G[r][c + 1] && s == G[r + 1][c] && s == G[r + 1][c + 1]) p += 3; }
      var pat = [1, 0, 1, 1, 1, 0, 1, 0, 0, 0, 0], pat2 = pat.slice().reverse();
      function chk(get) { for (var a = 0; a < N; a++) for (var b = 0; b + 11 <= N; b++) { var m1 = true, m2 = true; for (var z = 0; z < 11; z++) { var x = get(a, b + z); if (x != pat[z]) m1 = false; if (x != pat2[z]) m2 = false; if (!m1 && !m2) break; } if (m1) p += 40; if (m2) p += 40; } }
      chk(function (a, b) { return G[a][b]; }); chk(function (a, b) { return G[b][a]; });
      var dark = 0; for (r = 0; r < N; r++) for (c = 0; c < N; c++) dark += G[r][c];
      p += Math.floor(Math.abs(dark * 20 - N * N * 10) / (N * N)) * 10;
      return p;
    }
    var best = null, bp = 1e9, m, r2, c2;
    for (m = 0; m < 8; m++) {
      var G = M.map(function (rw) { return rw.slice(); });
      for (r2 = 0; r2 < N; r2++) for (c2 = 0; c2 < N; c2++) if (!F[r2][c2] && mask(m, r2, c2)) G[r2][c2] ^= 1;
      fmtBits(m, G); var pn = penalty(G); if (pn < bp) { bp = pn; best = G; }
    }
    return best;
  }
  /* SVG: một đường vẽ duy nhất nên nhẹ và nhanh */
  function svg(text, px) {
    var G = make(text), N = G.length, d = '', r, c, s;
    for (r = 0; r < N; r++) { c = 0; while (c < N) { if (G[r][c]) { s = c; while (c < N && G[r][c]) c++; d += 'M' + (s + 4) + ' ' + (r + 4) + 'h' + (c - s) + 'v1h-' + (c - s) + 'z'; } else c++; } }
    return '<svg class="qr" viewBox="0 0 ' + (N + 8) + ' ' + (N + 8) + '" width="' + px + '" height="' + px + '" shape-rendering="crispEdges"><rect width="100%" height="100%" fill="#fff"/><path d="' + d + '"/></svg>';
  }
  function draw(x, text, px, py, size) {
    var G = make(text), N = G.length, u = size / (N + 8), r, c;
    x.fillStyle = '#fff'; x.fillRect(px, py, size, size); x.fillStyle = '#000';
    for (r = 0; r < N; r++) for (c = 0; c < N; c++) if (G[r][c]) x.fillRect(px + (c + 4) * u, py + (r + 4) * u, Math.ceil(u), Math.ceil(u));
  }
  return { make: make, svg: svg, draw: draw };
})();
var BANKS_ = [['techcombank', '970407'], ['vietcombank', '970436'], ['vcb', '970436'], ['vietinbank', '970415'], ['bidv', '970418'], ['agribank', '970405'], ['mbbank', '970422'], ['mb bank', '970422'], ['quan doi', '970422'], ['acb', '970416'], ['sacombank', '970403'], ['tpbank', '970423'], ['vpbank', '970432'], ['shb', '970443'], ['hdbank', '970437'], ['vib', '970441'], ['ocb', '970448'], ['msb', '970426'], ['maritime', '970426'], ['seabank', '970440'], ['eximbank', '970431'], ['lpbank', '970449'], ['lienvietpostbank', '970449'], ['nam a', '970428'], ['bac a', '970409'], ['vietbank', '970433'], ['scb', '970429'], ['abbank', '970425'], ['ncb', '970419'], ['pvcombank', '970412'], ['pgbank', '970430'], ['kienlongbank', '970452'], ['bao viet', '970438'], ['baovietbank', '970438'], ['saigonbank', '970400'], ['vietcapitalbank', '970454'], ['ocean', '970414'], ['gpbank', '970408'], ['dongabank', '970406'], ['cake', '546034'], ['ubank', '546035'], ['timo', '963388'], ['vikki', '970406']];
function noDau(s) { return String(s == null ? '' : s).normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/đ/g, 'd').replace(/Đ/g, 'D'); }
/* tách "Techcombank - 0123456789 - NGUYEN VAN A" (thứ tự nào cũng được) thành ngân hàng, số tài khoản, chủ tài khoản */
function parseBank(t) {
  var o = {nh: '', stk: '', chu: '', bin: ''}, parts = String(t || '').split(/\s+-\s+|\s*[;|\n]\s*/).map(function (s) { return s.trim(); }).filter(Boolean), rest = [];
  parts.forEach(function (p) {
    var q = p.replace(/^(stk|số tk|so tk|số tài khoản|tk)\s*[:.]?\s*/i, '').replace(/^(chủ tk|chu tk|chủ tài khoản|ctk)\s*[:.]?\s*/i, '');
    if (!o.stk && /^[\d\s.]{6,24}$/.test(q) && q.replace(/\D/g, '').length >= 6) { o.stk = q.replace(/\D/g, ''); return; }
    var low = noDau(q).toLowerCase().replace(/^ngan hang\s+/, '');
    if (!o.bin) for (var i = 0; i < BANKS_.length; i++) if (low.indexOf(BANKS_[i][0]) >= 0 && low.length < 40) { o.bin = BANKS_[i][1]; o.nh = q.replace(/^ngân hàng\s+/i, ''); return; }
    rest.push(q);
  });
  if (!o.nh && rest.length > 1) o.nh = rest.shift();
  o.chu = rest.join(' ').replace(/^(chủ tk|chu tk|chủ tài khoản)\s*[:.]?\s*/i, '');
  return o;
}
function crc16(s) { var c = 0xFFFF, i, k; for (i = 0; i < s.length; i++) { c ^= s.charCodeAt(i) << 8; for (k = 0; k < 8; k++) c = c & 0x8000 ? ((c << 1) ^ 0x1021) & 0xFFFF : (c << 1) & 0xFFFF; } return ('0000' + c.toString(16).toUpperCase()).slice(-4); }
function tlv(id, v) { v = String(v); return id + ('0' + v.length).slice(-2) + v; }
/* nội dung VietQR (chuẩn NAPAS 247), trả về '' nếu thiếu ngân hàng hoặc số tài khoản */
function vietQR(bk, amount, note) {
  if (!bk.bin || !bk.stk) return '';
  var acc = tlv('00', 'A000000727') + tlv('01', tlv('00', bk.bin) + tlv('01', bk.stk)) + tlv('02', 'QRIBFTTA');
  var s = tlv('00', '01') + tlv('01', amount > 0 ? '12' : '11') + tlv('38', acc) + tlv('53', '704') + (amount > 0 ? tlv('54', String(Math.round(amount))) : '') + tlv('58', 'VN') + (note ? tlv('62', tlv('08', noDau(note).replace(/[^A-Za-z0-9 ]/g, '').slice(0, 25))) : '') + '6304';
  return s + crc16(s);
}

/* ----- mục Hóa đơn (mẫu hiện đại, có mã QR chuyển khoản) ----- */
var HD_OR = '#e0590d';
function hdSl(n) { return Number(n || 0).toLocaleString('vi-VN', {maximumFractionDigits: 3}); }
var hdBk = {t: null, v: null};
function hdBank(c) { var t = (c && c.nganhang) || ''; if (hdBk.t !== t) { hdBk.t = t; hdBk.v = parseBank(t); } return hdBk.v; }
function hdInfo(d) {
  var c = d.cfg || {}, bk = hdBank(c), phai = d.tong + d.cuoc, con = phai - (d.thu || 0), qr = '';
  if (con > 0) { try { qr = vietQR(bk, con, d.id); } catch (e) { qr = ''; } }
  return {c: c, bk: bk, phai: phai, con: con, qr: qr};
}
function hdHTML(d) {
  var f = hdInfo(d), c = f.c, bk = f.bk, k = d.kh;
  var rows = d.items.map(function (i, n) {
    return '<tr><td>' + (n + 1) + '. ' + esc(i.ten) + '</td><td class="r">' + hdSl(i.sl) + ' ' + esc(i.dvt) + '</td><td class="r">' + fmt(i.gia) + '</td><td class="r"><b>' + fmt(i.tt) + '</b></td></tr>';
  }).join('');
  var sub = '';
  if (d.cuoc) sub += '<div class="hv-l"><span>Tiền hàng</span><span>' + fmt(d.tong) + '</span></div><div class="hv-l"><span>Cước vận chuyển (thu hộ)</span><span>' + fmt(d.cuoc) + '</span></div>';
  var pay = '';
  if (bk.stk || c.nganhang) {
    pay = '<div class="hv-pay"><div class="hv-pl"><b class="hv-ph">Thanh toán chuyển khoản</b>' +
      (bk.stk ? '<div>STK: ' + esc(bk.stk) + (bk.nh ? ' - ' + esc(bk.nh) : '') + '</div>' + (bk.chu ? '<div>Chủ TK: ' + esc(bk.chu) + '</div>' : '') : '<div>' + esc(c.nganhang) + '</div>') +
      (f.qr ? '<div>Nội dung: ' + esc(d.id) + '</div><div class="hv-s hv-sm">Quét mã để chuyển đúng số tiền</div>' : (f.con <= 0 ? '<div class="hv-s hv-sm">Phiếu này đã thanh toán đủ.</div>' : '')) + '</div>' +
      (f.qr ? '<div class="hv-q">' + QR_.svg(f.qr, 150) + '</div>' : '') + '</div>';
  }
  return '<div class="hdv"><div class="hv-t">' + esc(c.ten || '') + '</div>' + (c.diachi ? '<div class="hv-s">Địa chỉ: ' + esc(c.diachi) + '</div>' : '') + (c.sdt ? '<div class="hv-s">Zalo: ' + esc(c.sdt) + '</div>' : '') + '<hr class="hv-o">' +
    '<h1>HÓA ĐƠN BÁN HÀNG</h1><div class="hv-m">Số: ' + esc(d.id) + ' &nbsp;·&nbsp; Ngày: ' + esc(d.ngay) + '</div>' +
    '<div class="hv-k"><b>Khách hàng: ' + esc(k.ten) + '</b>' + (k.diachi ? '<div class="hv-s">Địa chỉ: ' + esc(k.diachi) + '</div>' : '') + (k.sdt ? '<div class="hv-s">Điện thoại: ' + esc(k.sdt) + '</div>' : '') + '</div>' +
    '<table class="hv-tb"><tr><th>Tên hàng</th><th class="r">SL</th><th class="r">Đơn giá</th><th class="r">Thành tiền</th></tr>' + rows + '</table>' +
    '<div class="hv-tot">' + sub + '<div class="hv-g"><span>TỔNG CỘNG</span><span class="hv-or">' + fmt(f.phai) + ' đ</span></div>' +
    (d.thu ? '<div class="hv-l"><span>Đã thanh toán khi mua</span><span>' + fmt(d.thu) + ' đ</span></div><div class="hv-l"><b>Còn lại phiếu này</b><b>' + fmt(f.con) + ' đ</b></div>' : '') +
    '<div class="hv-l"><span>Tổng nợ hiện tại</span><b class="hv-rd">' + fmt(d.conno) + ' đ</b></div></div>' + pay + '<div class="hv-th">Cảm ơn quý khách!</div></div>';
}
function paintHD(x, d, W) {
  var f = hdInfo(d), c = f.c, bk = f.bk, k = d.kh, P = 36, IW = W - 2 * P, y = P, F = 'system-ui,-apple-system,"Segoe UI",Roboto,Arial,sans-serif';
  function font(sz, b, it) { x.font = (it ? 'italic ' : '') + (b ? '700 ' : '400 ') + sz + 'px ' + F; }
  function wrap(t, mw) {
    var out = [];
    String(t == null ? '' : t).split('\n').forEach(function (p) {
      var cur = '';
      p.split(' ').forEach(function (w) { var tr = cur ? cur + ' ' + w : w; if (x.measureText(tr).width > mw && cur) { out.push(cur); cur = w; } else cur = tr; });
      out.push(cur);
    });
    return out;
  }
  function text(t, px, py, al, col) { x.textAlign = al || 'left'; x.fillStyle = col || '#1a1a1a'; x.fillText(t, px, py); }
  function para(t, sz, b, lh, col, al) { font(sz, b); wrap(t, IW).forEach(function (l) { y += lh; text(l, al === 'center' ? W / 2 : P, y, al || 'left', col); }); }
  function line(yy, h, col) { x.fillStyle = col; x.fillRect(P, yy, IW, h); }
  x.fillStyle = '#fff'; x.fillRect(0, 0, W, 5000);
  if (c.ten) para(c.ten, 30, true, 38, HD_OR);
  if (c.diachi) para('Địa chỉ: ' + c.diachi, 19, false, 29, '#555');
  if (c.sdt) para('Zalo: ' + c.sdt, 19, false, 29, '#555');
  y += 16; line(y, 3, HD_OR); y += 22;
  para('HÓA ĐƠN BÁN HÀNG', 38, true, 48, '#1a1a1a', 'center');
  y += 2; para('Số: ' + d.id + '   ·   Ngày: ' + d.ngay, 19, false, 30, '#666', 'center');
  y += 14; para('Khách hàng: ' + k.ten, 23, true, 34);
  if (k.diachi) para('Địa chỉ: ' + k.diachi, 19, false, 29, '#555');
  if (k.sdt) para('Điện thoại: ' + k.sdt, 19, false, 29, '#555');
  y += 16;
  var cx = [P + 14, P + IW * 0.58, P + IW * 0.78, P + IW - 14], nameW = IW * 0.58 - 40;
  x.fillStyle = '#f3efe8'; x.fillRect(P, y, IW, 46); font(21, true);
  text('Tên hàng', cx[0], y + 31, 'left'); text('SL', cx[1], y + 31, 'right'); text('Đơn giá', cx[2], y + 31, 'right'); text('Thành tiền', cx[3], y + 31, 'right'); y += 46;
  d.items.forEach(function (it, n) {
    font(21, false); var nm = wrap((n + 1) + '. ' + it.ten, nameW), h = Math.max(54, nm.length * 28 + 24);
    nm.forEach(function (l, j) { text(l, cx[0], y + 34 + j * 28, 'left'); });
    text(hdSl(it.sl) + ' ' + it.dvt, cx[1], y + 34, 'right'); text(fmt(it.gia), cx[2], y + 34, 'right');
    font(21, true); text(fmt(it.tt), cx[3], y + 34, 'right');
    line(y + h - 1, 1, '#eee'); y += h;
  });
  y += 14; line(y, 3, '#1a1a1a'); y += 6;
  function lr(l, r, sz, b, col, rcol, lh) { y += lh; font(sz, b); text(l, cx[0], y, 'left', col); text(r, cx[3], y, 'right', rcol || col); }
  if (d.cuoc) { lr('Tiền hàng', fmt(d.tong), 20, false, '#555', null, 34); lr('Cước vận chuyển (thu hộ)', fmt(d.cuoc), 20, false, '#555', null, 32); }
  y += 4; font(34, true); y += 52; text('TỔNG CỘNG', cx[0], y, 'left'); font(40, true); text(fmt(f.phai) + ' đ', cx[3], y, 'right', HD_OR);
  if (d.thu) { lr('Đã thanh toán khi mua', fmt(d.thu) + ' đ', 20, false, '#555', null, 38); lr('Còn lại phiếu này', fmt(f.con) + ' đ', 21, true, '#1a1a1a', null, 34); }
  y += 40; font(21, false); text('Tổng nợ hiện tại', cx[0], y, 'left', '#666'); font(21, true); text(fmt(d.conno) + ' đ', cx[3], y, 'right', '#c92a2a');
  y += 20; line(y, 1, '#ddd'); y += 8;
  if (bk.stk || c.nganhang) {
    var top = y + 14, qs = f.qr ? 190 : 0, ly = top;
    font(24, true); ly += 28; text('Thanh toán chuyển khoản', P, ly, 'left');
    font(20, false);
    var lines = bk.stk ? ['STK: ' + bk.stk + (bk.nh ? ' - ' + bk.nh : '')].concat(bk.chu ? ['Chủ TK: ' + bk.chu] : []) : wrap(c.nganhang, IW - qs - 20);
    if (f.qr) lines.push('Nội dung: ' + d.id); else if (f.con <= 0) lines.push('Phiếu này đã thanh toán đủ.');
    lines.forEach(function (l) { ly += 30; text(l, P, ly, 'left'); });
    if (f.qr) { font(16, false); ly += 26; text('Quét mã để chuyển đúng số tiền', P, ly, 'left', '#888'); QR_.draw(x, f.qr, P + IW - qs, top - 4, qs); }
    y = Math.max(ly, top + qs) + 14;
  }
  y += 18; font(21, false, true); text('Cảm ơn quý khách!', W / 2, y + 20, 'center', '#777');
  return y + 20 + P;
}
function hdCanvas(d) {
  var W = 720, sc = document.createElement('canvas').getContext('2d'), h = Math.ceil(paintHD(sc, d, W));
  var c = document.createElement('canvas'), S = 2; c.width = W * S; c.height = h * S;
  var x = c.getContext('2d'); x.scale(S, S); paintHD(x, d, W);
  return c;
}
V.hd = function (arg) {
  arg = arg || {};
  if (arg.id) {
    return call('getDoc', {id: arg.id}).then(function (d) {
      $('main').innerHTML = '<div class="noprint"><div style="display:flex;gap:10px;margin-bottom:14px;flex-wrap:wrap"><button class="btn" id="shr">' + ic('in') + 'Gửi ảnh cho khách</button><button class="btn soft" id="pr">' + ic('print') + 'In / Lưu PDF</button><button class="btn sec" id="bk">' + ic('back') + 'Danh sách</button>' + (isAdm() ? '<button class="btn soft" id="ed">' + ic('edit') + 'Sửa hóa đơn</button><button class="btn red" id="dl">' + ic('x') + 'Xóa hóa đơn</button>' : '') + '</div></div>' + hdHTML(d);
      $('pr').onclick = function () { window.print(); }; $('shr').onclick = function () { shareInvoice(d, hdCanvas); }; $('bk').onclick = function () { go('hd'); };
      if (isAdm()) $('ed').onclick = function () { go('sua', {id: d.id, back: 'hd'}); };
      if (isAdm()) $('dl').onclick = function () {
        confirmBox('Xóa hóa đơn ' + d.id + ' của ' + d.kh.ten + '? Các dòng hàng bị xóa khỏi Bán hàng và Lịch sử mua, tồn kho được hoàn lại. Công nợ của khách giảm ' + fmt(d.tong + d.cuoc - d.thu) + ' đ (từ ' + fmt(d.conno) + ' đ còn ' + fmt(d.conno - d.tong - d.cuoc + d.thu) + ' đ). Có ghi nhật ký.', 'Xóa hóa đơn').then(function (y) {
          if (y) guard($('dl'), function () { return call('delDoc', {id: d.id}).then(function (r) { toast('Đã xóa hóa đơn ' + d.id + '. Công nợ ' + r.ten + ': ' + fmt(r.truoc) + ' → ' + fmt(r.sau) + ' đ'); return reload().then(function () { go('hd'); }); }); });
        });
      };
    });
  }
  $('main').innerHTML = head('Hóa đơn', 'Mẫu hóa đơn có mã QR chuyển khoản, gửi ảnh cho khách') + '<div class="search" style="margin-bottom:14px">' + ic('search') + '<input id="q" placeholder="Tìm số hóa đơn hoặc tên khách"></div><div id="pl" class="grid"></div>';
  function draw() {
    return call('docs', {q: $('q').value}).then(function (ls) {
      $('pl').innerHTML = ls.map(function (x) {
        return '<div class="card click li" data-id="' + esc(x.id) + '" style="margin:0"><div class="l"><b>' + esc(x.id) + ' · ' + esc(x.ten) + '</b><span class="mut">' + esc(x.ngay) + ' · ' + x.dong + ' dòng' + (x.cuoc ? ' · cước ' + fmt(x.cuoc) : '') + '</span></div><div class="r"><b>' + fmt(x.tong + (x.cuoc || 0)) + ' đ</b></div></div>';
      }).join('') || '<div style="grid-column:1/-1">' + empty('doc', 'Chưa có hóa đơn nào.') + '</div>';
    });
  }
  $('pl').onclick = function (e) { var c = e.target.closest ? e.target.closest('.card[data-id]') : null; if (c) go('hd', {id: c.getAttribute('data-id')}); };
  var tm; $('q').oninput = function () { clearTimeout(tm); tm = setTimeout(draw, 250); };
  return draw();
};

V.help = function () {
  var Z = '0786319499';
  $('main').innerHTML = head('Trợ giúp', 'Cần hỗ trợ hoặc góp ý, liên hệ trực tiếp qua Zalo') + '<div class="card hlp"><h3>Liên hệ hỗ trợ</h3><p class="mut">Zalo: <b>' + Z + '</b></p><div class="row" style="margin-top:10px"><a class="btn" href="https://zalo.me/' + Z + '" target="_blank" rel="noopener">Nhắn Zalo</a><a class="btn soft" href="tel:' + Z + '">Gọi điện</a><button class="btn sec" id="hcp">Sao chép số</button></div></div>' +
    '<div class="card hlp"><h3>Hướng dẫn nhanh</h3><ol><li><b>Bán hàng:</b> chọn khách, chọn sản phẩm, nhập số lượng rồi lưu phiếu.</li><li><b>Hóa đơn:</b> mở hóa đơn để in, lưu PDF hoặc gửi ảnh cho khách qua Zalo.</li><li><b>Mã QR chuyển khoản:</b> vào Tài khoản và cài đặt, điền ô Thanh toán dạng "STK: 123456789 - Techcombank - TEN CHU TK".</li><li><b>Công nợ:</b> xem nợ từng khách, thu tiền và điều chỉnh công nợ.</li><li><b>Nhập hàng, Kho hàng:</b> nhập hàng từ nhà cung cấp, theo dõi tồn kho.</li><li><b>Quên mật khẩu:</b> nhờ quản trị viên đặt lại trong Tài khoản và cài đặt.</li></ol></div>';
  $('hcp').onclick = function () { (navigator.clipboard ? navigator.clipboard.writeText(Z) : Promise.reject()).then(function () { toast('Đã sao chép số Zalo ' + Z); }).catch(function () { toast('Số Zalo: ' + Z); }); };
};
/* ----- sửa phiếu bán (xuất nhầm hàng, sai số lượng, giá, khách, cước) ----- */
V.sua = function (arg) {
  arg = arg || {};
  var back = arg.back || 'phieu';
  return Promise.all([call('getDoc', {id: arg.id}), reload()]).then(function (r) {
    var d = r[0], goal = d.tong + d.cuoc;
    /* tồn khả dụng khi sửa = tồn hiện tại cộng lại số lượng của chính phiếu này */
    d.items.forEach(function (i) { var p = prodOf(i.ma); if (p) p.ton += i.sl; });
    $('main').innerHTML = dl() + head('Sửa phiếu ' + d.id, 'Sửa xong bấm Lưu. Số phiếu giữ nguyên, công nợ và tồn kho tự tính lại, có ghi nhật ký.') +
      '<div class="card"><div class="row"><div><label>Ngày bán</label><input id="f_ngay" type="date" value="' + esc(d.iso || today()) + '"></div><div><label>Khách hàng</label><input id="f_khach" list="dlc" value="' + esc(d.kh.ma + ' - ' + d.kh.ten) + '"></div></div></div>' +
      '<div class="card"><h3 style="margin-bottom:6px">Mặt hàng</h3><p class="mut" style="margin:0 0 12px">Xuất nhầm hàng: chọn lại sản phẩm ở dòng đó, giá sẽ tự lấy theo giá bán của sản phẩm mới. Bỏ dòng nhầm bằng nút x.</p><div id="lines"></div><button class="btn soft sm" id="addl" type="button">' + ic('plus') + 'Thêm dòng</button>' +
      '<div class="row"><div><label>Cước vận chuyển (thu hộ)</label><input id="f_cuoc" type="number" inputmode="numeric" min="0" value="' + (d.cuoc || '') + '" placeholder="0"></div></div>' +
      '<div class="tot"><span>Tiền hàng (doanh thu)</span><b id="tong">0 đ</b></div><div class="tot" style="margin-top:-4px"><span>Khách phải trả (hàng + cước)</span><b id="tong2">0 đ</b></div>' +
      '<div id="e_no" class="card" style="background:#f8fafc;margin:12px 0 0;font-size:14px"></div>' +
      '<div class="row" style="margin-top:14px"><button class="btn sec" id="e_cancel" type="button">Hủy</button><button class="btn" id="save" type="button">Lưu thay đổi</button></div></div>';
    var box = $('lines');
    d.items.forEach(function (it) {
      addLine(box, 'ban');
      var ln = box.lastChild, lm = ln.querySelector('.lm');
      lm.value = it.ma + ' - ' + it.ten; ln.querySelector('.ls').value = it.sl; ln.querySelector('.lg').value = it.gia; ln.setAttribute('data-ma', it.ma);
      lm.onchange = function () {
        var m = maOf(lm.value);
        if (m !== ln.getAttribute('data-ma')) { ln.setAttribute('data-ma', m); ln.querySelector('.lg').value = ''; sum('ban'); }
      };
    });
    $('addl').onclick = function () { addLine(box, 'ban'); };
    $('f_cuoc').oninput = function () { sum('ban'); };
    var newTot = goal;
    function note() {
      var km = pickCust('f_khach'), c = custOf(km), same = km === d.kh.ma, delta = newTot - goal, t;
      if (same) t = 'Công nợ ' + esc(d.kh.ten) + ': <b>' + fmt(d.conno) + ' đ</b> → <b>' + fmt(d.conno + delta) + ' đ</b>' + (delta ? ' (' + (delta > 0 ? 'tăng ' : 'giảm ') + fmt(Math.abs(delta)) + ' đ)' : ' (không đổi)');
      else t = '<b>Đổi khách:</b> công nợ ' + esc(d.kh.ten) + ' giảm ' + fmt(goal) + ' đ, công nợ ' + esc(c ? c.ten : '(chưa chọn khách)') + ' tăng ' + fmt(newTot) + ' đ.' + (d.thu ? ' Khoản khách trả ngay ' + fmt(d.thu) + ' đ ghi kèm phiếu này cũng chuyển sang khách mới.' : '');
      $('e_no').innerHTML = t;
    }
    S.onSum = function (t) { newTot = t; note(); };
    $('f_khach').oninput = note; sum('ban');
    function leave() { return reload().then(function () { go(back, {id: d.id}); }); }
    $('e_cancel').onclick = leave;
    $('save').onclick = function () {
      var items = readLines(box, 'ban');
      if (!items.length) { toast('Phiếu phải còn ít nhất một mặt hàng. Muốn bỏ cả phiếu hãy dùng "Xóa phiếu".', true); return; }
      confirmBox('Lưu thay đổi phiếu ' + d.id + '? Tổng phải trả ' + fmt(goal) + ' đ → ' + fmt(newTot) + ' đ. Nội dung cũ được ghi trong nhật ký để đối chiếu.', 'Lưu thay đổi').then(function (y) {
        if (y) guard($('save'), function () {
          return call('editDoc', {id: d.id, ngay: $('f_ngay').value, khach: pickCust('f_khach'), cuoc: $('f_cuoc').value, items: items}).then(function (r2) {
            toast('Đã sửa phiếu ' + r2.id + '. Công nợ ' + r2.ten + ': ' + fmt(r2.truoc) + ' → ' + fmt(r2.sau) + ' đ');
            return leave();
          });
        });
      });
    };
  });
};
/* ----- khách hàng ----- */
V.kh = function () {
  return reload().then(function () {
    $('main').innerHTML = head('Khách hàng', S.cust.length + ' khách', '<button class="btn" id="addc">' + ic('plus') + 'Thêm</button>') + '<div class="search" style="margin-bottom:14px">' + ic('search') + '<input id="q" placeholder="Tìm tên hoặc số điện thoại"></div><div id="cl" class="grid"></div>';
    function draw() {
      var q = $('q').value.toLowerCase(), l = S.cust.filter(function (c) { return (c.ten + ' ' + c.sdt + ' ' + c.ma).toLowerCase().indexOf(q) >= 0; });
      $('cl').innerHTML = l.map(function (c) {
        return '<div class="card click li" data-m="' + esc(c.ma) + '" style="margin:0"><div class="l"><b>' + esc(c.ten) + '</b><span class="mut">' + esc(c.sdt || 'Chưa có số điện thoại') + '</span></div><div class="r"><b style="color:' + (c.con > 0 ? 'var(--amb)' : 'inherit') + '">' + money(c.con) + '</b><div class="mut">đã mua ' + money(c.mua) + '</div></div></div>';
      }).join('') || '<div style="grid-column:1/-1">' + empty('users', 'Chưa có khách hàng.') + '</div>';
      Array.prototype.forEach.call($('cl').querySelectorAll('.card[data-m]'), function (c) { c.onclick = function () { detail(custOf(c.getAttribute('data-m'))); }; });
    }
    function form(c) {
      c = c || {ma: '', ten: '', sdt: '', diachi: '', no: ''};
      sheet('<h3>' + (c.ma ? 'Sửa khách hàng' : 'Thêm khách hàng') + '</h3><label>Tên khách hàng</label><input id="c_ten" value="' + esc(c.ten) + '"><label>Điện thoại</label><input id="c_sdt" inputmode="tel" value="' + esc(c.sdt) + '"><label>Địa chỉ</label><input id="c_dc" value="' + esc(c.diachi) + '">' + (isAdm() ? '<label>Nợ đầu kỳ</label><input id="c_no" type="number" value="' + esc(c.no) + '">' : '') + '<div class="row" style="margin-top:16px"><button class="btn sec" id="c_x">Đóng</button><button class="btn" id="c_save">Lưu</button></div>');
      $('c_x').onclick = closeSheet;
      $('c_save').onclick = function () {
        guard($('c_save'), function () {
          return call('saveCust', {ma: c.ma, ten: $('c_ten').value, sdt: $('c_sdt').value, diachi: $('c_dc').value, no: $('c_no') ? $('c_no').value : ''}).then(reload).then(function () { closeSheet(); toast('Đã lưu khách hàng.'); draw(); });
        });
      };
    }
    function detail(c) {
      call('docs', {q: c.ten}).then(function (h) {
        h = h.filter(function (x) { return x.kh === c.ma; });
        sheet('<div class="li"><div class="l"><h3>' + esc(c.ten) + '</h3><span class="mut">' + esc(c.sdt) + ' ' + esc(c.diachi) + '</span></div><button class="btn soft sm" id="c_edit">Sửa</button></div><div class="tot"><span>Còn nợ</span><b>' + money(c.con) + '</b></div><div class="row"><button class="btn soft sm" id="c_sk">Sao kê công nợ</button><button class="btn sm" id="c_thu">Thu tiền</button></div><h3 style="margin:18px 0 6px">Lịch sử mua</h3>' +
          (h.length ? h.map(function (x) { return '<div class="li" style="padding:10px 0;border-top:1px solid var(--line)"><div><b>' + esc(x.id) + '</b> <span class="mut">' + esc(x.ngay) + '</span></div><a href="#" data-id="' + esc(x.id) + '" style="color:var(--p);font-weight:650;text-decoration:none">' + fmt(x.tong) + ' đ ›</a></div>'; }).join('') : empty('doc', 'Chưa có phiếu bán.')) + '<button class="btn sec block" id="c_x" style="margin-top:14px">Đóng</button>');
        $('c_x').onclick = closeSheet; $('c_edit').onclick = function () { form(c); };
        $('c_sk').onclick = function () { closeSheet(); statement('kh', c.ma); };
        $('c_thu').onclick = function () { closeSheet(); go('tc', {loai: 'thu', ma: c.ma}); };
        Array.prototype.forEach.call($('ovl').querySelectorAll('a[data-id]'), function (a) { a.onclick = function (e) { e.preventDefault(); closeSheet(); go('phieu', {id: a.getAttribute('data-id')}); }; });
      }).catch(function (e) { toast(e.message, true); });
    }
    $('q').oninput = draw; $('addc').onclick = function () { form(null); }; draw();
  });
};
/* ----- sao kê / công nợ ----- */
function statement(loai, ma) {
  call('statement', {loai: loai, ma: ma}).then(function (s) {
    sheet('<h3>Sao kê ' + (loai === 'kh' ? 'công nợ khách' : 'công nợ nhà cung cấp') + '</h3><div class="mut" style="margin-bottom:8px">' + esc(s.ten) + '</div><div style="max-height:55vh;overflow:auto"><table><tr><th>Ngày</th><th>Nội dung</th><th class="n">' + (loai === 'kh' ? 'Phát sinh' : 'Nhập') + '</th><th class="n">' + (loai === 'kh' ? 'Đã thu' : 'Đã trả') + '</th><th class="n">Dư</th></tr><tr><td></td><td>Nợ đầu kỳ</td><td></td><td></td><td class="n">' + fmt(s.dau) + '</td></tr>' +
      s.lines.map(function (l) { return '<tr><td>' + esc(l.ngay) + '</td><td>' + esc(l.nd) + '</td><td class="n">' + (l.tang ? fmt(l.tang) : '') + '</td><td class="n">' + (l.giam ? fmt(l.giam) : '') + '</td><td class="n">' + fmt(l.du) + '</td></tr>'; }).join('') + '</table></div><div class="tot"><span>' + (loai === 'kh' ? 'Còn phải thu' : 'Còn phải trả') + '</span><b>' + money(s.con) + '</b></div>' + (loai === 'kh' && isAdm() ? '<button class="btn soft block" id="s_adj" style="margin-bottom:8px">Điều chỉnh công nợ khách này</button>' : '') + '<button class="btn sec block" id="s_x">Đóng</button>');
    $('s_x').onclick = closeSheet;
    if ($('s_adj')) $('s_adj').onclick = function () { adjDebt(ma); };
  }).catch(function (e) { toast(e.message, true); });
}
V.no = function (arg) {
  var tab = (arg && arg.tab) || 'kh';
  return call('debts').then(function (d) {
    var L = tab === 'kh' ? d.kh : d.ncc, tot = L.reduce(function (a, x) { return a + (x.con > 0 ? x.con : 0); }, 0), pre = L.reduce(function (a, x) { return a + (x.con < 0 ? -x.con : 0); }, 0);
    $('main').innerHTML = head('Công nợ', '', isAdm() && tab === 'kh' ? '<button class="btn" id="adj">' + ic('wallet') + 'Điều chỉnh công nợ</button>' : '') + tabsBar([['kh', 'Khách nợ mình'], ['ncc', 'Mình nợ nhà cung cấp']], tab, 'tb') +
      '<div class="kpis"><div class="kpi a"><small>' + (tab === 'kh' ? 'Tổng khách còn nợ' : 'Tổng còn nợ NCC') + '</small><b>' + money(tot) + '</b></div>' + (pre ? '<div class="kpi b"><small>' + (tab === 'kh' ? 'Khách trả dư' : 'Đã trả trước NCC') + '</small><b>' + money(pre) + '</b></div>' : '') + '</div>' +
      '<div class="grid">' + (L.map(function (x) {
        return '<div class="card click li" data-m="' + esc(x.ma) + '" style="margin:0"><div class="l"><b>' + esc(x.ten) + '</b><span class="mut">' + esc(x.sdt || '') + '</span></div><div class="r"><b style="color:' + (x.con < 0 ? 'var(--blue)' : 'var(--amb)') + '">' + money(x.con) + '</b>' + (x.con < 0 ? '<div class="mut">trả dư</div>' : '') + '</div></div>';
      }).join('') || '<div style="grid-column:1/-1">' + empty('wallet', 'Không có công nợ.') + '</div>') + '</div>';
    if ($('adj')) $('adj').onclick = function () { adjDebt('', d); };
    Array.prototype.forEach.call($('tb').querySelectorAll('button'), function (b) { b.onclick = function () { go('no', {tab: b.getAttribute('data-t')}); }; });
    Array.prototype.forEach.call($('main').querySelectorAll('.card[data-m]'), function (c) { c.onclick = function () { statement(tab, c.getAttribute('data-m')); }; });
  });
};
/* ----- nhập hàng ----- */
V.nhap = function () {
  return reload().then(function () {
    $('main').innerHTML = dl() + head('Nhập hàng', 'Nhập số lượng và thành tiền cả dòng. Giá nhập mới được tính bình quân với tồn cũ để ra giá vốn thực.') +
      '<div class="card"><div class="row"><div><label>Ngày nhập</label><input id="f_ngay" type="date" value="' + today() + '"></div><div><label>Nhà cung cấp</label><input id="f_ncc" list="dln" placeholder="Chọn nhà cung cấp"></div></div></div>' +
      '<div class="card"><h3 style="margin-bottom:12px">Mặt hàng</h3><div id="lines"></div><button class="btn soft sm" id="addl" type="button">' + ic('plus') + 'Thêm dòng</button>' +
      '<div class="row"><div><label>Trả nhà cung cấp ngay</label><input id="f_tra" type="number" inputmode="numeric" min="0" placeholder="0"></div><div><label>Hình thức</label><select id="f_ht"><option>Tiền mặt</option><option>Chuyển khoản</option></select></div></div>' +
      '<div class="tot"><span>Tổng tiền nhập</span><b id="tong">0 đ</b></div><button id="save" class="btn block">Lưu phiếu nhập</button></div>';
    var box = $('lines'); addLine(box, 'nhap'); addLine(box, 'nhap');
    $('addl').onclick = function () { addLine(box, 'nhap'); };
    $('save').onclick = function () {
      guard($('save'), function () {
        return call('purchase', {ngay: $('f_ngay').value, ncc: maOf($('f_ncc').value), tra: $('f_tra').value, ht: $('f_ht').value, items: readLines(box, 'nhap')}).then(function (r) { toast('Đã nhập ' + r.so + ' dòng hàng, tổng ' + fmt(r.tong) + ' đ.'); return reload().then(function () { go('kho'); }); });
      });
    };
  });
};
/* ----- kho ----- */
V.kho = function () {
  return call('stock').then(function (rows) {
    var a = isAdm(), tong = rows.reduce(function (s, r) { return s + (r.giatri || 0); }, 0);
    $('main').innerHTML = head('Kho hàng', 'Tồn = tồn đầu + nhập − bán ± điều chỉnh', '<button class="btn" id="kk">' + ic('box') + 'Kiểm kho</button>') +
      (a ? '<div class="kpis"><div class="kpi b"><small>Giá trị tồn (giá vốn bình quân)</small><b>' + money(tong) + '</b></div></div>' : '') +
      '<div class="bar"><div class="search">' + ic('search') + '<input id="q" placeholder="Tìm sản phẩm trong kho"></div><select id="fs" style="width:auto"><option value="">Tất cả</option><option value="low">Sắp hết / hết</option></select></div><div id="kl" class="grid"></div>';
    function st(r) { return r.ton <= 0 ? 'out' : r.ton <= r.nguong ? 'low' : 'ok'; }
    function draw() {
      var q = $('q').value.toLowerCase(), f = $('fs').value;
      var l = rows.filter(function (r) { return (r.ma + ' ' + r.ten).toLowerCase().indexOf(q) >= 0 && (!f || st(r) !== 'ok') && (!r.an || r.ton > 0); });
      $('kl').innerHTML = l.map(function (r) {
        return '<div class="card li" style="margin:0"><div class="l"><b>' + esc(r.ten) + '</b><span class="mut">' + esc(r.ma) + ' · ' + esc(r.dvt) + ' · nhập ' + r.nhap + ' · bán ' + r.ban + (r.dc ? ' · chỉnh ' + (r.dc > 0 ? '+' : '') + r.dc : '') + '</span></div><div class="r"><div style="font-size:22px;font-weight:750">' + r.ton + '</div><span class="tag ' + st(r) + '">' + (st(r) === 'out' ? 'Hết hàng' : st(r) === 'low' ? 'Sắp hết' : 'Còn hàng') + '</span>' + (a ? '<div class="mut">' + money(r.giatri) + '</div>' : '') + '</div></div>';
      }).join('') || '<div style="grid-column:1/-1">' + empty('box', 'Không có sản phẩm phù hợp.') + '</div>';
    }
    $('q').oninput = draw; $('fs').onchange = draw; draw();
    $('kk').onclick = function () {
      sheet('<h3>Kiểm kho</h3><p class="mut" style="margin:0 0 10px">Nhập số đếm thực tế ở những mặt hàng cần chỉnh. Ô để trống thì giữ nguyên. Chênh lệch ghi vào tab Điều chỉnh kho.</p><div class="search" style="margin-bottom:10px">' + ic('search') + '<input id="kq" placeholder="Tìm sản phẩm"></div><div id="kcl" style="max-height:50vh;overflow:auto;display:grid;gap:8px">' + rows.filter(function (r) { return !r.an || r.ton !== 0; }).map(function (r) {
        return '<div class="kcr" data-k="' + esc((r.ma + ' ' + r.ten).toLowerCase()) + '" style="display:flex;align-items:center;gap:10px;justify-content:space-between"><div class="l" style="min-width:0"><b>' + esc(r.ten) + '</b><div class="mut">' + esc(r.ma) + ' · hệ thống: ' + r.ton + '</div></div><div style="text-align:right;width:110px;flex:none"><input class="kc" type="number" min="0" step="any" inputmode="decimal" placeholder="Thực tế" data-ma="' + esc(r.ma) + '" data-ton="' + r.ton + '" style="text-align:right"><div class="mut kd" style="min-height:16px"></div></div></div>';
      }).join('') + '</div><label style="margin-top:12px">Ghi chú (tùy chọn)</label><input id="kn" placeholder="VD: kiểm kho cuối tháng"><div class="row" style="margin-top:16px"><button class="btn sec" id="kx">Đóng</button><button class="btn" id="ks">Lưu kiểm kho</button></div>');
      $('kx').onclick = closeSheet;
      $('kq').oninput = function () { var q = $('kq').value.toLowerCase(); Array.prototype.forEach.call(document.querySelectorAll('.kcr'), function (e) { e.style.display = e.getAttribute('data-k').indexOf(q) >= 0 ? 'flex' : 'none'; }); };
      Array.prototype.forEach.call(document.querySelectorAll('.kc'), function (i) {
        i.oninput = function () {
          var d = i.parentNode.querySelector('.kd');
          if (i.value === '') { d.textContent = ''; return; }
          var df = Math.round((Number(i.value) - Number(i.getAttribute('data-ton'))) * 1e6) / 1e6;
          d.textContent = df === 0 ? 'Khớp' : (df > 0 ? '+' : '') + df;
          d.style.color = df === 0 ? '' : df > 0 ? '#047857' : '#dc2626';
        };
      });
      $('ks').onclick = function () {
        var items = [], n = 0;
        Array.prototype.forEach.call(document.querySelectorAll('.kc'), function (i) {
          if (i.value === '') return;
          items.push({ma: i.getAttribute('data-ma'), tt: Number(i.value)});
          if (Number(i.value) !== Number(i.getAttribute('data-ton'))) n++;
        });
        if (!items.length) { toast('Chưa nhập số thực tế nào.', true); return; }
        if (!n) { toast('Số thực tế đều khớp với hệ thống.'); return; }
        guard($('ks'), function () { return call('stockCount', {items: items, ghichu: $('kn').value}).then(function (r) { closeSheet(); toast('Đã cập nhật ' + r.so + ' mặt hàng.'); return V.kho(); }); });
      };
    };
  });
};
/* ----- sản phẩm ----- */
V.sp = function () {
  return reload().then(function () {
    var a = isAdm();
    $('main').innerHTML = head('Sản phẩm', S.prods.length + ' mặt hàng', a ? '<button class="btn" id="addp">' + ic('plus') + 'Thêm</button>' : '') + '<div class="search" style="margin-bottom:14px">' + ic('search') + '<input id="q" placeholder="Tìm mã hoặc tên sản phẩm"></div><div id="pl" class="grid"></div>';
    function draw() {
      var q = $('q').value.toLowerCase(), l = S.prods.filter(function (p) { return (p.ma + ' ' + p.ten).toLowerCase().indexOf(q) >= 0; });
      $('pl').innerHTML = l.map(function (p) {
        return '<div class="card ' + (a ? 'click ' : '') + 'li" data-ma="' + esc(p.ma) + '" style="margin:0;' + (p.an ? 'opacity:.55' : '') + '"><div class="l"><b>' + esc(p.ten) + '</b><span class="mut">' + esc(p.ma) + ' · ' + esc(p.dvt) + (p.an ? ' · đã ẩn' : '') + '</span></div><div class="r"><b>' + fmt(p.giaban) + ' đ</b>' + (a ? '<div class="mut">vốn BQ ' + fmt(p.bq) + '</div>' : '') + '<div class="mut">tồn ' + p.ton + '</div></div></div>';
      }).join('') || '<div style="grid-column:1/-1">' + empty('tag', 'Không có sản phẩm phù hợp.') + '</div>';
      if (a) Array.prototype.forEach.call($('pl').querySelectorAll('.card'), function (c) { c.onclick = function () { form(prodOf(c.getAttribute('data-ma'))); }; });
    }
    function form(p) {
      var edit = !!p; p = p || {ma: '', ten: '', dvt: '', gianhap: '', giaban: '', tondau: '', nguong: '', an: false};
      sheet('<h3>' + (edit ? 'Sửa sản phẩm' : 'Thêm sản phẩm') + '</h3><div class="row"><div><label>Mã (không dấu cách)</label><input id="a_ma" value="' + esc(p.ma) + '" ' + (edit ? 'readonly' : '') + '></div><div><label>Tên</label><input id="a_ten" value="' + esc(p.ten) + '"></div><div><label>Đơn vị tính</label><input id="a_dvt" value="' + esc(p.dvt) + '"></div><div><label>Giá bán</label><input id="a_gb" type="number" value="' + esc(p.giaban) + '"></div><div><label>Giá nhập gốc (cho tồn đầu kỳ)</label><input id="a_gn" type="number" value="' + esc(p.gianhap) + '"></div><div><label>Tồn đầu kỳ</label><input id="a_td" type="number" step="any" value="' + esc(p.tondau) + '"></div><div><label>Báo sắp hết khi tồn ≤ (tùy chọn)</label><input id="a_ng" type="number" value="' + esc(p.nguong == null ? '' : p.nguong) + '"></div><div><label>Ẩn khỏi danh sách bán</label><select id="a_an"><option value="0">Hiện</option><option value="1"' + (p.an ? ' selected' : '') + '>Ẩn (hết hàng)</option></select></div></div>' + (edit ? '<p class="mut">Giá vốn thực tính bình quân từ tồn đầu kỳ và các lần nhập, không cần sửa tay.</p>' : '') + '<div class="row" style="margin-top:16px"><button class="btn sec" id="a_x">Đóng</button><button class="btn" id="a_save">Lưu</button></div>');
      $('a_x').onclick = closeSheet;
      $('a_save').onclick = function () {
        guard($('a_save'), function () {
          return call('saveProduct', {moi: !edit, ma: $('a_ma').value, ten: $('a_ten').value, dvt: $('a_dvt').value, giaban: $('a_gb').value, gianhap: $('a_gn').value, tondau: $('a_td').value, nguong: $('a_ng').value, an: $('a_an').value === '1'}).then(reload).then(function () { closeSheet(); toast('Đã lưu sản phẩm.'); draw(); });
        });
      };
    }
    $('q').oninput = draw; if (a) $('addp').onclick = function () { form(null); }; draw();
  });
};
/* ----- nhà cung cấp ----- */
V.ncc = function () {
  return reload().then(function () {
    $('main').innerHTML = head('Nhà cung cấp', S.sup.length + ' nhà cung cấp', '<button class="btn" id="adds">' + ic('plus') + 'Thêm</button>') + '<div id="sl" class="grid"></div>';
    function draw() {
      $('sl').innerHTML = S.sup.map(function (c) {
        return '<div class="card click li" data-m="' + esc(c.ma) + '" style="margin:0"><div class="l"><b>' + esc(c.ten) + '</b><span class="mut">' + esc(c.sdt || c.ma) + '</span></div><div class="r"><b>' + money(c.con) + '</b><div class="mut">' + (c.con < 0 ? 'trả trước' : 'còn nợ') + '</div></div></div>';
      }).join('') || '<div style="grid-column:1/-1">' + empty('truck', 'Chưa có nhà cung cấp.') + '</div>';
      Array.prototype.forEach.call($('sl').querySelectorAll('.card'), function (c) { c.onclick = function () { form(supOf(c.getAttribute('data-m'))); }; });
    }
    function form(c) {
      c = c || {ma: '', ten: '', sdt: '', diachi: '', gc: '', no: ''};
      sheet('<h3>' + (c.ma ? 'Sửa nhà cung cấp' : 'Thêm nhà cung cấp') + '</h3><label>Tên</label><input id="s_ten" value="' + esc(c.ten) + '"><label>Điện thoại</label><input id="s_sdt" value="' + esc(c.sdt) + '"><label>Địa chỉ</label><input id="s_dc" value="' + esc(c.diachi) + '"><label>Ghi chú</label><input id="s_gc" value="' + esc(c.gc) + '">' + (isAdm() ? '<label>Nợ đầu kỳ</label><input id="s_no" type="number" value="' + esc(c.no) + '">' : '') + '<div class="row" style="margin-top:16px"><button class="btn sec" id="s_x">Đóng</button>' + (c.ma ? '<button class="btn soft" id="s_sk">Sao kê</button>' : '') + '<button class="btn" id="s_save">Lưu</button></div>');
      $('s_x').onclick = closeSheet;
      if (c.ma) $('s_sk').onclick = function () { closeSheet(); statement('ncc', c.ma); };
      $('s_save').onclick = function () {
        guard($('s_save'), function () {
          return call('saveSupplier', {ma: c.ma, ten: $('s_ten').value, sdt: $('s_sdt').value, diachi: $('s_dc').value, gc: $('s_gc').value, no: $('s_no') ? $('s_no').value : ''}).then(reload).then(function () { closeSheet(); toast('Đã lưu nhà cung cấp.'); draw(); });
        });
      };
    }
    $('adds').onclick = function () { form(null); }; draw();
  });
};
/* ----- thu - chi ----- */
V.tc = function (arg) {
  arg = arg || {};
  var loai = arg.loai || 'thu';
  return reload().then(function () { return call(loai === 'thu' ? 'listThu' : 'listChi'); }).then(function (ls) {
    var th = loai === 'thu';
    $('main').innerHTML = dl() + head('Thu - chi') + tabsBar([['thu', 'Thu tiền khách'], ['chi', 'Trả nhà cung cấp']], loai, 'tb') +
      '<div class="card"><div class="row"><div><label>Ngày</label><input id="t_ngay" type="date" value="' + today() + '"></div><div><label>' + (th ? 'Khách hàng' : 'Nhà cung cấp') + '</label><input id="t_doi" list="' + (th ? 'dlc' : 'dln') + '" placeholder="Chọn"></div><div><label>Số tiền</label><input id="t_tien" type="number" inputmode="numeric" min="0"></div><div><label>Hình thức</label><select id="t_ht"><option>Tiền mặt</option><option>Chuyển khoản</option></select></div><div><label>Nội dung</label><input id="t_nd" placeholder="' + (th ? 'Thu nợ' : 'Trả tiền hàng') + '"></div></div><button class="btn block" id="t_ok" style="margin-top:14px">' + (th ? 'Ghi phiếu thu' : 'Ghi phiếu chi') + '</button></div>' +
      '<h3 style="margin:6px 0 10px">Gần đây</h3><div class="grid">' + (ls.map(function (x) {
        return '<div class="card li" style="margin:0"><div class="l"><b>' + esc(x.id) + ' · ' + esc(x.ten) + '</b><span class="mut">' + esc(x.ngay) + ' · ' + esc(x.ht) + (x.nd ? ' · ' + esc(x.nd) : '') + '</span></div><div class="r"><b>' + fmt(x.tien) + ' đ</b>' + (isAdm() ? '<div><a href="#" class="dx" data-id="' + esc(x.id) + '" style="color:var(--red);font-size:13px">Xóa</a></div>' : '') + '</div></div>';
      }).join('') || '<div style="grid-column:1/-1">' + empty('cash', 'Chưa có phiếu.') + '</div>') + '</div>';
    if (arg.ma) { var o = th ? custOf(arg.ma) : supOf(arg.ma); if (o) $('t_doi').value = o.ma + ' - ' + o.ten; }
    Array.prototype.forEach.call($('tb').querySelectorAll('button'), function (b) { b.onclick = function () { go('tc', {loai: b.getAttribute('data-t')}); }; });
    $('t_ok').onclick = function () {
      guard($('t_ok'), function () {
        var p = {ngay: $('t_ngay').value, tien: $('t_tien').value, ht: $('t_ht').value, nd: $('t_nd').value};
        if (th) p.khach = maOf($('t_doi').value); else p.ncc = maOf($('t_doi').value);
        return call(th ? 'receipt' : 'payment', p).then(function (r) { toast('Đã ghi ' + r.id); go('tc', {loai: loai}); });
      });
    };
    Array.prototype.forEach.call($('main').querySelectorAll('.dx'), function (a) {
      a.onclick = function (e) { e.preventDefault(); var id = a.getAttribute('data-id'); confirmBox('Xóa phiếu ' + id + '? Công nợ sẽ tính lại.', 'Xóa').then(function (y) { if (y) call('delTx', {loai: loai, id: id}).then(function () { toast('Đã xóa ' + id); go('tc', {loai: loai}); }).catch(function (er) { toast(er.message, true); }); }); };
    });
  });
};
/* ----- chi phí ----- */
V.cp = function () {
  return call('listCP').then(function (ls) {
    $('main').innerHTML = head('Chi phí', 'Điện, nước, vận chuyển, lương... trừ vào lợi nhuận') +
      '<div class="card"><div class="row"><div><label>Ngày chi</label><input id="e_ngay" type="date" value="' + today() + '"></div><div><label>Loại</label><select id="e_loai"><option>Điện</option><option>Nước</option><option>Vận chuyển</option><option>Mặt bằng</option><option>Lương</option><option>Dịch vụ</option><option>Khác</option></select></div><div><label>Số tiền</label><input id="e_tien" type="number" inputmode="numeric" min="0"></div><div><label>Nội dung</label><input id="e_nd"></div></div><button class="btn block" id="e_ok" style="margin-top:14px">Ghi chi phí</button></div>' +
      '<div class="grid">' + (ls.map(function (x) {
        return '<div class="card li" style="margin:0"><div class="l"><b>' + esc(x.loai) + '</b><span class="mut">' + esc(x.ngay) + (x.nd ? ' · ' + esc(x.nd) : '') + '</span></div><div class="r"><b>' + fmt(x.tien) + ' đ</b><div><a href="#" class="dx" data-r="' + x.row + '" style="color:var(--red);font-size:13px">Xóa</a></div></div></div>';
      }).join('') || '<div style="grid-column:1/-1">' + empty('cog2', 'Chưa có chi phí.') + '</div>') + '</div>';
    $('e_ok').onclick = function () { guard($('e_ok'), function () { return call('addCP', {ngay: $('e_ngay').value, loai: $('e_loai').value, tien: $('e_tien').value, nd: $('e_nd').value}).then(function () { toast('Đã ghi chi phí.'); go('cp'); }); }); };
    Array.prototype.forEach.call($('main').querySelectorAll('.dx'), function (a) {
      a.onclick = function (e) { e.preventDefault(); confirmBox('Xóa dòng chi phí này?', 'Xóa').then(function (y) { if (y) call('delCP', {row: a.getAttribute('data-r')}).then(function () { toast('Đã xóa.'); go('cp'); }).catch(function (er) { toast(er.message, true); }); }); };
    });
  });
};
/* ----- báo cáo ----- */
V.bc = function (arg) {
  var yr = (arg && arg.nam) || String(new Date().getFullYear());
  return call('report', {nam: yr}).then(function (r) {
    var t = r.tong;
    $('main').innerHTML = head('Báo cáo năm ' + r.nam, 'Doanh thu chỉ gồm tiền hàng, không gồm cước thu hộ', '<select id="ny" style="width:auto">' + [0, 1, 2, 3].map(function (i) { var y = String(new Date().getFullYear() - i); return '<option' + (y === r.nam ? ' selected' : '') + '>' + y + '</option>'; }).join('') + '</select>') +
      '<div class="kpis"><div class="kpi g"><small>Doanh thu</small><b>' + money(t.dt) + '</b></div><div class="kpi"><small>Lãi gộp</small><b>' + money(t.lai) + '</b></div><div class="kpi a"><small>Chi phí</small><b>' + money(t.cp) + '</b></div><div class="kpi b"><small>Lợi nhuận</small><b>' + money(t.ln) + '</b></div></div>' +
      '<div class="card" style="overflow:auto"><table><tr><th>Tháng</th><th class="n">Doanh thu</th><th class="n">Giá vốn</th><th class="n">Lãi gộp</th><th class="n">Chi phí</th><th class="n">Lợi nhuận</th></tr>' +
      r.thang.map(function (m) { return '<tr><td>' + m.t + '</td><td class="n">' + fmt(Math.round(m.dt)) + '</td><td class="n">' + fmt(Math.round(m.von)) + '</td><td class="n">' + fmt(Math.round(m.lai)) + '</td><td class="n">' + fmt(Math.round(m.cp)) + '</td><td class="n"><b>' + fmt(Math.round(m.ln)) + '</b></td></tr>'; }).join('') +
      '<tr><td><b>Cả năm</b></td><td class="n"><b>' + fmt(Math.round(t.dt)) + '</b></td><td class="n"><b>' + fmt(Math.round(t.von)) + '</b></td><td class="n"><b>' + fmt(Math.round(t.lai)) + '</b></td><td class="n"><b>' + fmt(Math.round(t.cp)) + '</b></td><td class="n"><b>' + fmt(Math.round(t.ln)) + '</b></td></tr></table></div>' +
      '<p class="mut">Giá vốn tính bình quân theo ngày bán. Chi phí tính theo ngày chi (khác cách chia đều tháng của tab Lợi nhuận trong file). Cước vận chuyển thu hộ: ' + money(t.cuoc) + ' cả năm, không tính doanh thu.</p>';
    $('ny').onchange = function () { go('bc', {nam: $('ny').value}); };
  });
};
/* ----- tài khoản & cài đặt ----- */
V.cai = function () {
  var adm = isAdm();
  $('main').innerHTML = head('Tài khoản & cài đặt') + '<div class="card"><div class="li"><div class="l"><h3>' + esc(S.name) + '</h3><span class="mut">' + (adm ? 'Quản trị viên' : 'Nhân viên') + '</span></div><button class="btn sec sm" id="chp">' + ic('cog') + 'Đổi mật khẩu</button></div></div>' +
    '<div class="card"><h3>Giao diện</h3><p class="mut">Chọn cách hiển thị. Lưu riêng trên từng thiết bị, không ảnh hưởng người khác.</p><div class="row"><button class="btn ' + (S.ui === 'don' ? 'sec' : '') + '" id="ui1">Giao diện mới</button><button class="btn ' + (S.ui === 'don' ? '' : 'sec') + '" id="ui2">Giao diện cũ (đơn giản)</button></div></div>' +
    (adm ? '<div class="card"><h3>Thông tin cửa hàng</h3><p class="mut">Hiện trên phiếu bán hàng, ảnh gửi khách và tiêu đề app.</p><label>Tên cửa hàng (in trên phiếu)</label><input id="c_ten" value="' + esc((S.cfg || {}).ten || '') + '"><label>Tên hiển thị trong app</label><input id="c_ngan" value="' + esc((S.cfg || {}).ngan || '') + '"><div class="row"><div><label>Địa chỉ</label><input id="c_dc" value="' + esc((S.cfg || {}).diachi || '') + '"></div><div><label>Điện thoại</label><input id="c_sdt" value="' + esc((S.cfg || {}).sdt || '') + '"></div></div><label>Thanh toán (ngân hàng - STK - chủ TK)</label><input id="c_nh" value="' + esc((S.cfg || {}).nganhang || '') + '"><button class="btn" id="c_save" style="margin-top:14px">Lưu thông tin cửa hàng</button></div>' : '') +
    (adm ? '<div class="card"><h3>Người dùng</h3><div id="u_l" style="margin:10px 0"></div><h3 style="margin-top:16px">Tạo tài khoản mới</h3><div class="row"><div><label>Tên đăng nhập</label><input id="u_u" autocapitalize="none" placeholder="chữ thường, không dấu"></div><div><label>Họ tên</label><input id="u_n"></div><div><label>Vai trò</label><select id="u_r"><option value="staff">Nhân viên (bán hàng, không xóa, không xem giá vốn)</option><option value="admin">Quản trị (toàn quyền)</option></select></div></div><button class="btn" id="u_add" style="margin-top:14px">Tạo tài khoản</button><div id="u_o" style="margin-top:10px"></div></div>' +
    '<div class="grid"><div class="card" style="margin:0"><h3>Sao lưu</h3><p class="mut">Tạo một bản sao toàn bộ file vào Google Drive của chủ file.</p><button class="btn" id="bk">Sao lưu ngay</button><div id="bko" class="mut" style="margin-top:10px"></div></div>' +
    '<div class="card" style="margin:0;border:1px solid #fecaca"><h3>Xóa dữ liệu có kiểm soát</h3><p class="mut">Xóa phiếu bán, nhập hàng, thu chi... theo khoảng ngày. Bắt buộc xem trước, sao lưu Excel rồi mới xóa.</p><button class="btn red" id="pg">Mở công cụ xóa dữ liệu</button></div><div class="card" style="margin:0"><h3>Nhật ký thao tác</h3><p class="mut">Xóa phiếu, kiểm kho, đổi tài khoản... (100 gần nhất)</p><button class="btn soft" id="lg">Xem nhật ký</button></div></div>' : '') +
    '<button class="btn red block" id="out2" style="margin-top:16px">' + ic('out') + 'Đăng xuất</button>';
  $('chp').onclick = function () { $('app').classList.add('hidden'); $('chpw').classList.remove('hidden'); $('pcancel').classList.remove('hidden'); };
  $('out2').onclick = doOut;
  $('ui1').onclick = function () { setUI('moi'); }; $('ui2').onclick = function () { setUI('don'); };
  if (!adm) return;
  $('c_save').onclick = function () {
    guard($('c_save'), function () {
      return call('setCfg', {ten: $('c_ten').value, ngan: $('c_ngan').value, diachi: $('c_dc').value, sdt: $('c_sdt').value, nganhang: $('c_nh').value}).then(function (cf) { S.cfg = cf; applyBrand(); toast('Đã lưu thông tin cửa hàng.'); });
    });
  };
  function passBox(r, what) { $('u_o').innerHTML = '<div class="tot" style="display:block">' + what + ' <b style="font-size:inherit">' + esc(r.user) + '</b>, mật khẩu tạm <b style="font-size:inherit">' + esc(r.pass) + '</b><div class="mut" style="margin-top:4px">Ghi lại ngay và gửi riêng cho người đó, sẽ không hiện lại. Họ phải đổi mật khẩu khi đăng nhập.</div></div>'; }
  function listU() {
    return call('listUsers').then(function (u) {
      $('u_l').innerHTML = u.map(function (x) {
        return '<div class="li" style="padding:10px 0;border-top:1px solid var(--line);flex-wrap:wrap"><div class="l"><b>' + esc(x.name) + ' <span class="mut">(' + esc(x.user) + ')</span></b><span class="tag ' + (x.active ? 'ok' : 'out') + '">' + (x.active ? (x.role === 'admin' ? 'Quản trị' : 'Nhân viên') : 'Đã khóa') + '</span>' + (x.must ? ' <span class="tag low">chưa đổi mật khẩu</span>' : '') + '</div>' +
          (x.me ? '<span class="mut">Bạn</span>' : '<div style="display:flex;gap:6px;flex-wrap:wrap"><button class="btn sec sm" data-a="reset" data-u="' + esc(x.user) + '">Đặt lại mật khẩu</button><button class="btn sec sm" data-a="role" data-u="' + esc(x.user) + '" data-r="' + (x.role === 'admin' ? 'staff' : 'admin') + '">' + (x.role === 'admin' ? 'Hạ xuống nhân viên' : 'Nâng lên quản trị') + '</button><button class="btn sec sm" data-a="act" data-u="' + esc(x.user) + '" data-on="' + (x.active ? '0' : '1') + '">' + (x.active ? 'Khóa' : 'Mở khóa') + '</button><button class="btn red sm" data-a="del" data-u="' + esc(x.user) + '">Xóa</button></div>') + '</div>';
      }).join('');
      Array.prototype.forEach.call($('u_l').querySelectorAll('button[data-a]'), function (b) {
        b.onclick = function () {
          var u = b.getAttribute('data-u'), a = b.getAttribute('data-a');
          function run2(act, p, ok) { guard(b, function () { return call(act, p).then(function (r) { ok(r); return listU(); }); }); }
          if (a === 'reset') confirmBox('Đặt lại mật khẩu của ' + u + '? Mật khẩu cũ sẽ không dùng được nữa.', 'Đặt lại').then(function (y) { if (y) run2('resetUser', {user: u}, function (r) { passBox(r, 'Mật khẩu mới của'); }); });
          else if (a === 'role') run2('setRole', {user: u, role: b.getAttribute('data-r')}, function () { toast('Đã đổi vai trò.'); });
          else if (a === 'act') run2('setActive', {user: u, active: b.getAttribute('data-on') === '1'}, function () { toast('Đã cập nhật.'); });
          else confirmBox('Xóa tài khoản ' + u + '? Không hoàn tác được.', 'Xóa').then(function (y) { if (y) run2('delUser', {user: u}, function () { toast('Đã xóa tài khoản.'); }); });
        };
      });
    });
  }
  listU();
  $('u_add').onclick = function () { guard($('u_add'), function () { return call('addUser', {user: $('u_u').value, name: $('u_n').value, role: $('u_r').value}).then(function (r) { passBox(r, 'Đã tạo tài khoản'); $('u_u').value = $('u_n').value = ''; return listU(); }); }); };
  $('bk').onclick = function () { guard($('bk'), function () { return call('backup').then(function (r) { $('bko').innerHTML = 'Đã tạo: <a href="' + esc(r.url) + '" target="_blank">' + esc(r.ten) + '</a>'; toast('Đã sao lưu.'); }); }); };
  $('pg').onclick = purgeTool;
  $('lg').onclick = function () {
    guard($('lg'), function () {
      return call('logs').then(function (l) {
        sheet('<h3>Nhật ký thao tác</h3><div style="max-height:60vh;overflow:auto">' + (l.map(function (x) { return '<div style="padding:8px 0;border-top:1px solid var(--line)"><b>' + esc(x.a) + '</b> ' + esc(x.ref) + '<div class="mut">' + esc(x.t) + ' · ' + esc(x.u) + (x.note ? ' · ' + esc(x.note) : '') + '</div></div>'; }).join('') || empty('doc', 'Chưa có thao tác.')) + '</div><button class="btn sec block" id="l_x" style="margin-top:12px">Đóng</button>');
        $('l_x').onclick = closeSheet;
      });
    });
  };
};
/* ----- ảnh phiếu bán để gửi khách ----- */
function paintInvoice(x, d, W) {
  var P = 36, IW = W - 2 * P, F = '"Times New Roman",Times,serif', y = P, c = d.cfg, phai = d.tong + d.cuoc;
  function font(sz, b) { x.font = (b ? 'bold ' : '') + sz + 'px ' + F; }
  function wrap(t, mw) {
    var out = [], ps = String(t == null ? '' : t).split('\n');
    ps.forEach(function (p) {
      var ws = p.split(' '), cur = '';
      ws.forEach(function (w) {
        var tr = cur ? cur + ' ' + w : w;
        if (x.measureText(tr).width > mw && cur) { out.push(cur); cur = w; } else cur = tr;
      });
      out.push(cur);
    });
    return out;
  }
  function text(t, px, py, al, col) { x.textAlign = al || 'left'; x.fillStyle = col || '#000'; x.fillText(t, px, py); }
  function para(t, sz, b, lh, al) {
    font(sz, b);
    wrap(t, IW).forEach(function (l) { y += lh; text(l, al === 'center' ? W / 2 : P, y, al || 'left'); });
  }
  x.fillStyle = '#fff'; x.fillRect(0, 0, W, 4000);
  if (c.ten) para(c.ten, 22, true, 28); if (c.diachi) para('Địa chỉ: ' + c.diachi, 17, false, 24); if (c.sdt) para('ĐT: ' + c.sdt, 17, false, 24);
  y += 10; x.fillStyle = '#000'; x.fillRect(P, y, IW, 2);
  y += 12; para('PHIẾU BÁN HÀNG', 30, true, 40, 'center');
  para('Ngày ' + d.ngay + '    Số phiếu: ' + d.id, 17, false, 28, 'center');
  y += 8; para('Khách hàng: ' + d.kh.ten, 18, true, 28);
  if (d.kh.sdt) para('Điện thoại: ' + d.kh.sdt, 17, false, 24);
  if (d.kh.diachi) para('Địa chỉ: ' + d.kh.diachi, 17, false, 24);
  y += 14;
  var cols = [42, 270, 64, 62, 140, IW - 42 - 270 - 64 - 62 - 140], xs = [P];
  cols.forEach(function (w, i) { xs.push(xs[i] + w); });
  function rowBox(h, fill, nodiv) { if (fill) { x.fillStyle = fill; x.fillRect(P, y, IW, h); } x.strokeStyle = '#000'; x.lineWidth = 1; x.strokeRect(P + .5, y + .5, IW - 1, h - 1); if (!nodiv) xs.slice(1, -1).forEach(function (cx) { x.beginPath(); x.moveTo(cx + .5, y); x.lineTo(cx + .5, y + h); x.stroke(); }); }
  function cell(i, t, al, b) { font(16, b); var px = al === 'r' ? xs[i + 1] - 8 : al === 'c' ? (xs[i] + xs[i + 1]) / 2 : xs[i] + 8; text(t, px, y + 25, al === 'r' ? 'right' : al === 'c' ? 'center' : 'left'); }
  rowBox(36, '#f1f1f1'); ['STT', 'Tên hàng hóa', 'ĐVT', 'SL', 'Đơn giá', 'Thành tiền'].forEach(function (h, i) { cell(i, h, i === 1 ? 'l' : (i < 3 ? 'c' : 'r'), true); }); y += 36;
  d.items.forEach(function (it, k) {
    font(16, false); var nm = wrap(it.ten, cols[1] - 16), h = Math.max(36, nm.length * 22 + 14);
    rowBox(h); cell(0, String(k + 1), 'c'); cell(2, it.dvt, 'c'); cell(3, String(it.sl), 'r'); cell(4, fmt(it.gia), 'r'); cell(5, fmt(it.tt), 'r');
    font(16, false); nm.forEach(function (l, j) { text(l, xs[1] + 8, y + 25 + j * 22, 'left'); }); y += h;
  });
  function tot(lbl, val, b) { rowBox(36, null, true); x.beginPath(); x.moveTo(xs[5] + .5, y); x.lineTo(xs[5] + .5, y + 36); x.stroke(); font(16, b); text(lbl, xs[0] + 8, y + 25, 'left'); text(fmt(val), xs[6] - 8, y + 25, 'right'); y += 36; }
  tot('Cộng tiền hàng', d.tong, true);
  if (d.cuoc) tot('Cước vận chuyển (thu hộ)', d.cuoc, false);
  tot('Tổng thanh toán', phai, true);
  if (d.thu) { tot('Đã thanh toán khi mua', d.thu, false); tot('Còn lại phiếu này', phai - d.thu, true); }
  font(16, true); var bc = wrap('Bằng chữ: ' + docSo(phai - (d.thu || 0)), IW - 16), bh = bc.length * 22 + 14;
  rowBox(bh, null, true); bc.forEach(function (l, j) { text(l, P + 8, y + 25 + j * 22, 'left'); }); y += bh;
  y += 6; para('Công nợ hiện tại của khách (tất cả phiếu): ' + fmt(d.conno) + ' đ', 17, true, 30);
  if (c.nganhang) para('Thanh toán chuyển khoản: ' + c.nganhang, 17, false, 26);
  y += 10; para('Cảm ơn quý khách!', 18, true, 30, 'center');
  return y + P;
}
function invoiceCanvas(d) {
  var W = 800, sc = document.createElement('canvas').getContext('2d'), h = paintInvoice(sc, d, W);
  var c = document.createElement('canvas'), S = 2; c.width = W * S; c.height = h * S;
  var x = c.getContext('2d'); x.scale(S, S); paintInvoice(x, d, W);
  return c;
}
function shareInvoice(d, mk) {
  var c = (mk || invoiceCanvas)(d), url = c.toDataURL('image/png'), fn = d.id + ' - ' + d.kh.ten.replace(/[^\w\u00C0-\u1EF9 ]/g, '').trim() + '.png';
  sheet('<h3>Ảnh phiếu ' + esc(d.id) + '</h3><p class="mut" style="margin:0 0 10px">Gửi cho khách qua Zalo, Messenger... Trên điện thoại bấm "Chia sẻ"; trên máy tính bấm "Tải ảnh" hoặc "Sao chép ảnh" rồi dán vào khung chat.</p><div style="max-height:46vh;overflow:auto;border:1px solid var(--line);border-radius:10px"><img id="si" src="' + url + '" style="width:100%;display:block"></div><div class="row" style="margin-top:14px"><button class="btn" id="s_sh">Chia sẻ</button><button class="btn soft" id="s_dl">Tải ảnh</button><button class="btn soft" id="s_cp">Sao chép ảnh</button><button class="btn sec" id="s_x">Đóng</button></div>');
  $('s_x').onclick = closeSheet;
  function blob() { return new Promise(function (ok) { c.toBlob(ok, 'image/png'); }); }
  $('s_dl').onclick = function () { var a = document.createElement('a'); a.href = url; a.download = fn; document.body.appendChild(a); a.click(); a.remove(); toast('Đã tải ảnh về máy.'); };
  $('s_sh').onclick = function () {
    blob().then(function (b) {
      var f = new File([b], fn, {type: 'image/png'});
      if (navigator.canShare && navigator.canShare({files: [f]})) return navigator.share({files: [f], title: d.id}).catch(function (e) { if (e && e.name !== 'AbortError') toast('Không chia sẻ được, hãy bấm "Tải ảnh" rồi gửi thủ công.', true); });
      toast('Thiết bị này không hỗ trợ chia sẻ trực tiếp. Hãy bấm "Tải ảnh" hoặc "Sao chép ảnh".', true);
    });
  };
  $('s_cp').onclick = function () {
    blob().then(function (b) { return navigator.clipboard.write([new ClipboardItem({'image/png': b})]); }).then(function () { toast('Đã sao chép ảnh, dán vào khung chat.'); }).catch(function () { toast('Không sao chép được, hãy dùng "Tải ảnh".', true); });
  };
}

/* ----- xóa dữ liệu có kiểm soát ----- */
function purgeTool() {
  var LOAI = [['ban', 'Phiếu bán hàng'], ['nhap', 'Nhập hàng'], ['thu', 'Phiếu thu'], ['chi', 'Phiếu chi'], ['cp', 'Chi phí'], ['dc', 'Điều chỉnh kho (kiểm kho)']];
  var MAS = [['kh', 'Danh mục khách hàng'], ['ncc', 'Danh mục nhà cung cấp'], ['sp', 'Danh mục sản phẩm']];
  var state = {};
  function chk(l) { return '<label style="display:flex;gap:10px;align-items:center;margin:6px 0;font-size:14.5px;font-weight:500;color:var(--ink)"><input type="checkbox" class="pk" value="' + l[0] + '" style="width:20px;min-height:0;height:20px;flex:none">' + l[1] + '</label>'; }
  function step1() {
    sheet('<h3>Xóa dữ liệu có kiểm soát</h3><p class="mut" style="margin:4px 0 8px">Bước 1 trong 3: chọn dữ liệu cần xóa. Sau đó xem trước, sao lưu Excel, rồi xác nhận.</p><label>Dữ liệu giao dịch</label>' + LOAI.map(chk).join('') +
      '<label>Khoảng ngày</label><div class="row"><div><input type="date" id="p_tu"></div><div><input type="date" id="p_den"></div></div><label style="display:flex;gap:10px;align-items:center;font-weight:500;color:var(--ink)"><input type="checkbox" id="p_all" style="width:20px;min-height:0;height:20px;flex:none">Tất cả thời gian</label>' +
      '<label>Danh mục (xóa toàn bộ, không theo ngày)</label>' + MAS.map(chk).join('') + '<p class="mut" style="margin:6px 0 0">Xóa danh mục làm các phiếu còn lại mất tên khách, nhà cung cấp hoặc sản phẩm. Chỉ nên dùng khi làm lại từ đầu.</p><div class="row" style="margin-top:16px"><button class="btn sec" id="p_x">Đóng</button><button class="btn" id="p_next">Xem trước</button></div>');
    $('p_x').onclick = closeSheet;
    $('p_next').onclick = function () {
      state.loai = Array.prototype.map.call(document.querySelectorAll('.pk:checked'), function (e) { return e.value; });
      state.tatca = $('p_all').checked; state.tu = $('p_tu').value; state.den = $('p_den').value;
      guard($('p_next'), function () { return call('purgePreview', {loai: state.loai, tatca: state.tatca, tu: state.tu, den: state.den}).then(step2); });
    };
  }
  function step2(pv) {
    state.pv = pv; state.expect = {}; var tong = 0;
    pv.forEach(function (r) { state.expect[r.k] = r.so; tong += r.so; });
    var rng = state.tatca ? 'tất cả thời gian' : (state.tu || '...') + ' đến ' + (state.den || '...');
    sheet('<h3>Xem trước và sao lưu</h3><p class="mut" style="margin:4px 0 8px">Khoảng: <b>' + esc(rng) + '</b></p><table><tr><th>Dữ liệu</th><th class="n">Số dòng sẽ xóa</th></tr>' + pv.map(function (r) { return '<tr><td>' + esc(r.ten) + (r.master ? ' <span class="tag out">toàn bộ</span>' : '') + '</td><td class="n"><b>' + r.so + '</b>' + (r.extra ? '<div class="mut">' + esc(r.extra) + '</div>' : '') + '</td></tr>'; }).join('') + '</table>' +
      (tong ? '<p style="margin:12px 0 4px"><b>Bước 2:</b> sao lưu toàn bộ file ra Excel (.xlsx). File được lưu vào Google Drive và tải về máy.</p><button class="btn soft block" id="p_bk">Sao lưu Excel</button><div id="p_bo" class="mut" style="margin:8px 0"></div>' +
        '<p style="margin:12px 0 4px"><b>Bước 3:</b> gõ <b>XOA</b> để xác nhận. Không thể hoàn tác, chỉ khôi phục từ file sao lưu.</p><input id="p_cf" placeholder="Gõ XOA" autocapitalize="characters" autocomplete="off"><div class="row" style="margin-top:14px"><button class="btn sec" id="p_back">Quay lại</button><button class="btn red" id="p_go" disabled>Xóa dữ liệu</button></div>'
        : '<p class="mut" style="margin-top:12px">Không có dòng nào trong khoảng này, không cần xóa.</p><button class="btn sec block" id="p_back">Quay lại</button>'));
    $('p_back').onclick = step1;
    if (!tong) return;
    state.backed = false;
    function upd() { $('p_go').disabled = !(state.backed && $('p_cf').value.trim().toUpperCase() === 'XOA'); }
    $('p_cf').oninput = upd;
    $('p_bk').onclick = function () {
      guard($('p_bk'), function () {
        return call('purgeBackup').then(function (r) {
          state.backed = true; $('p_bo').innerHTML = 'Đã sao lưu: <a href="' + esc(r.url) + '" target="_blank">' + esc(r.ten) + '</a> (' + r.kb + ' KB)';
          try {
            var bin = atob(r.b64), arr = new Uint8Array(bin.length); for (var i = 0; i < bin.length; i++) arr[i] = bin.charCodeAt(i);
            var url = URL.createObjectURL(new Blob([arr], {type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'})), a = document.createElement('a');
            a.href = url; a.download = r.ten; document.body.appendChild(a); a.click(); a.remove();
          } catch (e) {}
          toast('Đã sao lưu Excel lên Drive.'); upd();
        });
      });
    };
    $('p_go').onclick = function () {
      guard($('p_go'), function () {
        return call('purgeRun', {loai: state.loai, tatca: state.tatca, tu: state.tu, den: state.den, expect: state.expect, xacnhan: $('p_cf').value}).then(function (r) {
          sheet('<h3>Đã xóa dữ liệu</h3><div style="margin:10px 0">' + r.kq.map(function (x) { return '<div style="padding:6px 0;border-top:1px solid var(--line)">' + esc(x) + ' dòng</div>'; }).join('') + '</div><p class="mut">Việc xóa đã ghi vào Nhật ký. File sao lưu vẫn nằm trong Google Drive.</p><button class="btn block" id="p_ok">Đóng</button>');
          $('p_ok').onclick = function () { closeSheet(); reload(); };
        });
      });
    };
  }
  step1();
}

/* ----- giao diện cũ (đơn giản, giống file Google Sheets) ----- */
S.ui = (function () { try { return localStorage.getItem('lt_ui') === 'don' ? 'don' : 'moi'; } catch (e) { return 'moi'; } })();
function applyUI() { document.body.classList.toggle('simple', S.ui === 'don'); }
function setUI(u) {
  S.ui = u; try { localStorage.setItem('lt_ui', u); } catch (e) {}
  applyUI(); toast(u === 'don' ? 'Đã chuyển sang giao diện cũ (đơn giản).' : 'Đã chuyển sang giao diện mới.'); go(u === 'don' ? 'home' : 'cai');
}
function homeSimple() {
  return call('dash').then(function (d) {
    var a = isAdm();
    function tile(v, cls, ic2, t, sub) { return '<div class="tile ' + cls + '" data-v="' + v + '">' + ic(ic2) + '<b>' + t + '</b><span>' + sub + '</span></div>'; }
    function lk(v, ic2, t) { return '<div class="lk" data-v="' + v + '">' + ic(ic2) + t + '</div>'; }
    function row(t, val) { return '<div class="sr"><span>' + t + '</span><b>' + val + '</b></div>'; }
    $('main').innerHTML = '<div class="shead"><div>' + esc(((S.cfg && S.cfg.ngan) || 'Quản lý bán hàng').toUpperCase()) + ' · QUẢN LÝ CỬA HÀNG</div><small>Hôm nay ' + esc(today().split('-').reverse().join('/')) + ' · ' + esc(S.name) + '</small></div>' +
      '<div class="tiles">' + tile('sp', 't-g', 'tag', 'SẢN PHẨM', S.prods.length + ' mặt hàng') + tile('nhap', 't-b', 'in', 'NHẬP KHO', 'Nhập hàng từ NCC') + tile('ban', 't-o', 'cart', 'XUẤT KHO', 'Lập phiếu bán') + tile('kh', 't-p', 'users', 'KHÁCH HÀNG', S.cust.length + ' khách') + tile('ncc', 't-t', 'truck', 'NHÀ CUNG CẤP', S.sup.length + ' nhà cung cấp') + '</div>' +
      '<div class="stitle">LỐI TẮT KHÁC</div><div class="lks">' + lk('phieu', 'doc', 'Phiếu bán hàng') + lk('tc', 'cash', 'Thu tiền / Phiếu chi') + lk('kho', 'box', 'Tồn kho') + lk('no', 'wallet', 'Công nợ khách') + (a ? lk('cp', 'cog2', 'Chi phí') + lk('bc', 'chart', 'Lợi nhuận / Báo cáo') : '') + lk('cai', 'cog', 'Cài đặt') + '</div>' +
      '<div class="stitle">TÌNH HÌNH KINH DOANH</div><div class="stab">' + row('Doanh thu hôm nay', money(d.homnay.dt)) + row('Doanh thu tháng này', money(d.thang.dt)) + (a ? row('Lãi gộp tháng này', money(d.thang.lai)) + row('Doanh thu cả năm', money(d.nam.dt)) : '') + row('Khách đang nợ', money(d.no.kh)) + row('Nợ nhà cung cấp', money(d.no.ncc)) + (a ? row('Giá trị tồn kho', money(d.ton.giatri)) : '') + '</div>' +
      (d.canh.length ? '<div class="stitle">SẮP HẾT HÀNG</div><div class="stab">' + d.canh.map(function (r) { return row(esc(r.ten), r.ton); }).join('') + '</div>' : '');
    Array.prototype.forEach.call($('main').querySelectorAll('[data-v]'), function (e) { e.onclick = function () { go(e.getAttribute('data-v')); }; });
  });
}
if ($('thome')) $('thome').onclick = function () { go('home'); };

/* ----- màn hình bán hàng đơn giản (giống tab "Xuất hàng" của file cũ) ----- */
function banSimple() {
  return reload().then(function () {
    var N = 8;
    $('main').innerHTML = dl() + '<div class="shead">PHIẾU XUẤT HÀNG<small>Gõ tên hàng và số lượng. Giá lấy theo danh mục, muốn đổi giá thì nhập vào cột "Giá sửa".</small></div>' +
      '<div class="card" style="margin-bottom:10px"><div class="row"><div><label>Ngày</label><input id="f_ngay" type="date" value="' + today() + '"></div><div><label>Khách hàng</label><div style="display:flex;gap:8px"><input id="f_khach" list="dlc" placeholder="Chọn hoặc gõ tên khách"><button class="btn soft" id="nc" type="button" style="padding:0 12px">' + ic('plus') + '</button></div><div id="kinfo" class="mut" style="margin-top:4px"></div></div></div></div>' +
      '<div class="stab" style="overflow:auto"><table class="sbt"><thead><tr><th>STT</th><th>Tên hàng</th><th>SL</th><th>Giá sửa</th><th>Đơn giá</th><th>Thành tiền</th><th>Tồn</th></tr></thead><tbody id="sb"></tbody></table></div>' +
      '<div style="margin:8px 0"><button class="btn soft sm" id="addl" type="button">' + ic('plus') + 'Thêm dòng</button></div>' +
      '<div class="card"><div class="row"><div><label>Cước vận chuyển (thu hộ)</label><input id="f_cuoc" type="number" inputmode="numeric" min="0" placeholder="0"></div><div><label>Khách trả ngay</label><input id="f_thu" type="number" inputmode="numeric" min="0" placeholder="0"></div><div><label>Hình thức</label><select id="f_ht"><option>Tiền mặt</option><option>Chuyển khoản</option></select></div></div>' +
      '<div class="sr"><span>Tổng tiền hàng</span><b id="s_h">0 đ</b></div><div class="sr"><span>Cước vận chuyển</span><b id="s_c">0 đ</b></div><div class="sr"><span><b>Tổng đơn hàng</b></span><b id="s_t">0 đ</b></div>' +
      '<button id="save" class="btn block" style="margin-top:12px;background:#14532d">LƯU PHIẾU XUẤT HÀNG</button></div>';
    var box = $('sb');
    function row() {
      var tr = document.createElement('tr'); tr.className = 'srow';
      tr.innerHTML = '<td class="stt"></td><td><input class="lm" list="dlp" placeholder="Tên hàng"></td><td><input class="ls" type="number" inputmode="decimal" min="0" step="any"></td><td><input class="lg" type="number" inputmode="numeric" min="0"></td><td class="n dg"></td><td class="n tt"></td><td class="n tk"></td>';
      Array.prototype.forEach.call(tr.querySelectorAll('input'), function (i) { i.oninput = calc; i.onchange = calc; });
      box.appendChild(tr);
    }
    function calc() {
      var h = 0, k = 0;
      Array.prototype.forEach.call(box.querySelectorAll('tr'), function (tr) {
        k++; tr.querySelector('.stt').textContent = k;
        var p = prodOf(maOf(tr.querySelector('.lm').value)), sl = +tr.querySelector('.ls').value || 0, g = tr.querySelector('.lg').value;
        if (!p) { tr.querySelector('.dg').textContent = ''; tr.querySelector('.tt').textContent = ''; tr.querySelector('.tk').textContent = ''; return; }
        var gia = g !== '' ? +g : p.giaban, tt = gia * sl; h += tt;
        tr.querySelector('.dg').textContent = fmt(gia); tr.querySelector('.tt').textContent = sl ? fmt(tt) : '';
        var tk = tr.querySelector('.tk'); tk.textContent = p.ton; tk.style.color = sl > p.ton ? '#dc2626' : ''; tk.style.fontWeight = sl > p.ton ? '800' : '';
      });
      var c = +$('f_cuoc').value || 0;
      $('s_h').textContent = fmt(h) + ' đ'; $('s_c').textContent = fmt(c) + ' đ'; $('s_t').textContent = fmt(h + c) + ' đ';
    }
    function items() {
      return Array.prototype.map.call(box.querySelectorAll('tr'), function (tr) { return {ma: maOf(tr.querySelector('.lm').value), sl: tr.querySelector('.ls').value, gia: tr.querySelector('.lg').value}; }).filter(function (i) { return i.ma || i.sl || i.gia; });
    }
    function kinfo() { var c = custOf(maOf($('f_khach').value)); $('kinfo').textContent = c ? [c.sdt, c.diachi].filter(Boolean).join(' · ') : ''; }
    for (var i = 0; i < N; i++) row();
    calc();
    $('f_khach').oninput = kinfo; $('f_khach').onchange = kinfo; $('f_cuoc').oninput = calc;
    $('addl').onclick = function () { row(); calc(); };
    $('nc').onclick = function () { newCustForm(function (ma) { var c = custOf(ma); $('f_khach').value = c.ma + ' - ' + c.ten; $('dlc').innerHTML += '<option value="' + esc(c.ma + ' - ' + c.ten) + '">'; kinfo(); }); };
    $('save').onclick = function () {
      guard($('save'), function () {
        return call('sale', {ngay: $('f_ngay').value, khach: pickCust('f_khach'), cuoc: $('f_cuoc').value, thu: $('f_thu').value, ht: $('f_ht').value, items: items()}).then(function (r) { toast('Đã lưu phiếu ' + r.id); return reload().then(function () { go('phieu', {id: r.id}); }); });
      });
    };
  });
}
/* ----- điều chỉnh công nợ khách (chỉ admin) ----- */
function adjDebt(ma, dd) {
  reload().then(function () { return dd ? dd : call('debts'); }).then(function (d) {
    var cur = {};
    d.kh.forEach(function (x) { cur[x.ma] = x.con; });
    var sel = ma ? custOf(ma) : null;
    sheet('<h3>Điều chỉnh công nợ khách</h3><p class="mut" style="margin:4px 0 8px">Dùng khi giảm nợ cho khách, xóa nợ khó đòi hoặc ghi thêm nợ. Không tính vào doanh thu và tiền đã thu. Có ghi nhật ký.</p>' +
      '<datalist id="dlc2">' + S.cust.map(function (c) { return '<option value="' + esc(c.ma + ' - ' + c.ten) + '">'; }).join('') + '</datalist>' +
      '<label>Khách hàng</label><input id="a_kh" list="dlc2" placeholder="Chọn khách hàng" value="' + (sel ? esc(sel.ma + ' - ' + sel.ten) : '') + '"><div id="a_now" class="mut" style="margin:4px 0"></div>' +
      '<div class="row"><div><label>Hình thức</label><select id="a_loai"><option value="giam">Giảm nợ (xóa bớt nợ)</option><option value="tang">Tăng nợ (ghi thêm nợ)</option></select></div><div><label>Số tiền</label><input id="a_tien" type="number" inputmode="numeric" min="0" placeholder="0"></div></div>' +
      '<div class="row"><div><label>Ngày</label><input id="a_ngay" type="date" value="' + today() + '"></div><div><label>Lý do (bắt buộc)</label><input id="a_ly" placeholder="VD: giảm giá, làm tròn, nợ xấu"></div></div>' +
      '<div id="a_kq" style="margin:10px 0;font-weight:600"></div><div class="row"><button class="btn sec" id="a_x">Hủy</button><button class="btn" id="a_ok">Lưu điều chỉnh</button></div>');
    function calc() {
      var k = maOf($('a_kh').value), c = custOf(k), now = cur[k] || 0, t = Number($('a_tien').value) || 0, g = $('a_loai').value === 'giam';
      $('a_now').textContent = c ? 'Công nợ hiện tại: ' + fmt(now) + ' đ' : '';
      $('a_kq').textContent = c && t > 0 ? 'Công nợ sau điều chỉnh: ' + fmt(now + (g ? -t : t)) + ' đ' : '';
    }
    ['a_kh', 'a_loai', 'a_tien'].forEach(function (i) { $(i).oninput = calc; $(i).onchange = calc; });
    calc();
    $('a_x').onclick = closeSheet;
    $('a_ok').onclick = function () {
      var k = maOf($('a_kh').value);
      if (!custOf(k)) { toast('Hãy chọn khách hàng trong danh sách.', true); return; }
      guard($('a_ok'), function () {
        return call('adjDebt', {khach: k, loai: $('a_loai').value, tien: $('a_tien').value, ngay: $('a_ngay').value, ly: $('a_ly').value}).then(function (r) {
          closeSheet(); toast('Đã điều chỉnh. Công nợ ' + r.ten + ': ' + fmt(r.truoc) + ' → ' + fmt(r.sau) + ' đ');
          if (S.view === 'no') go('no', {tab: 'kh'});
        });
      });
    };
  }).catch(function (e) { toast(e.message, true); });
}

/* ----- khởi động ----- */
(function () {
  var t = load('tk');
  if (t) { S.token = t; call('me').then(function () { startApp(); }).catch(function () { toLogin(''); }); }
  else toLogin('');
})();
/* ----- thiết lập lần đầu: chưa có tài khoản thì tự tạo quản trị ----- */
run('setupStatus', []).then(function (need) {
  if (!need) return;
  var box = document.querySelector('#login .box'), lb = box.querySelectorAll('label');
  box.querySelector('h2').textContent = 'Thiết lập lần đầu';
  box.querySelector('.sub').textContent = 'Chưa có tài khoản nào. Tạo tài khoản quản trị để bắt đầu.';
  lb[0].textContent = 'Tên đăng nhập quản trị (viết thường, không dấu)';
  lb[1].textContent = 'Mật khẩu (tối thiểu 8 ký tự)';
  $('lu').value = 'admin'; $('lp').autocomplete = 'new-password'; $('lp').onkeydown = null;
  var d = document.createElement('div');
  d.innerHTML = '<label>Nhập lại mật khẩu</label><input id="lp2" type="password" autocomplete="new-password">';
  $('lmsg').parentNode.insertBefore(d, $('lmsg'));
  var b = $('lbtn'); b.textContent = 'Tạo tài khoản và bắt đầu';
  b.onclick = function () {
    var m = $('lmsg'); m.textContent = '';
    if ($('lp').value.length < 8) { m.textContent = 'Mật khẩu tối thiểu 8 ký tự.'; return; }
    if ($('lp').value !== $('lp2').value) { m.textContent = 'Hai lần nhập chưa giống nhau.'; return; }
    b.disabled = true;
    run('firstSetup', [$('lu').value, $('lp').value]).then(function (r) {
      b.disabled = false;
      if (!r.ok) { m.textContent = r.msg; return; }
      S.token = r.token; S.name = r.name; S.role = r.role; save('tk', r.token);
      $('login').classList.add('hidden'); startApp();
    }).catch(function (e) { b.disabled = false; m.textContent = e.message; });
  };
}).catch(function () {});
</script>
</body>
</html>
`;

/* ---------- tiện ích ---------- */
function ss_() { return SpreadsheetApp.getActiveSpreadsheet(); }
function sheet_(name) {
  var s = ss_().getSheetByName(name);
  if (!s) throw new Error('Thiếu tab: ' + name);
  return s;
}
function sha_(s) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, s, Utilities.Charset.UTF_8)
    .map(function (b) { return ('0' + (b & 255).toString(16)).slice(-2); }).join('');
}
function tempPass_() { return Utilities.getUuid().replace(/-/g, '').slice(0, 10); }
function num_(v) { var n = Number(v); return isFinite(n) ? n : 0; }
function key_(d) { return d instanceof Date ? Utilities.formatDate(d, TZ, 'yyyy-MM-dd') : ''; }
function dmy_(d) { return d instanceof Date ? Utilities.formatDate(d, TZ, 'dd/MM/yyyy') : String(d || ''); }
function parseDate_(s) {
  var m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(s || ''));
  if (!m) throw new Error('Ngày không hợp lệ.');
  return new Date(+m[1], +m[2] - 1, +m[3]);
}
function lastRow_(sh, col) {
  var n = sh.getMaxRows() - 1;
  if (n < 1) return 1;
  var v = sh.getRange(2, col, n, 1).getValues(), last = 1;
  for (var i = 0; i < v.length; i++) if (String(v[i][0]) !== '') last = i + 2;
  return last;
}
function nextNo_(sh, col, prefix, sep) {
  var v = sh.getRange(2, col, Math.max(1, sh.getMaxRows() - 1), 1).getValues(), mx = 0;
  var re = new RegExp('^' + prefix + (sep || '') + '(\\d+)$');
  for (var i = 0; i < v.length; i++) { var m = re.exec(String(v[i][0])); if (m) mx = Math.max(mx, +m[1]); }
  return prefix + (sep || '') + ('000' + (mx + 1)).slice(-3);
}
function ensureRows_(sh, upto) {
  var need = upto - sh.getMaxRows();
  if (need > 0) sh.insertRowsAfter(sh.getMaxRows(), need);
}
function rd_(name, n) {
  var s = sheet_(name), r = s.getMaxRows() - 1;
  return r < 1 ? [] : s.getRange(2, 1, r, n).getValues();
}
function slug_(t) {
  var s = String(t || '').replace(/đ/g, 'd').replace(/Đ/g, 'D').normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/[^A-Za-z0-9]/g, '');
  return s.slice(0, 12) || 'KH';
}
function uniqCode_(base, used) {
  var c = base, i = 2;
  while (used[c.toLowerCase()]) { c = base + i; i++; }
  return c;
}
function delRow_(sh, row, ncols) {
  if (row <= 2) sh.getRange(row, 1, 1, ncols).clearContent(); else sh.deleteRow(row);
}
function delRowBan_(sh, row) {
  if (row <= 2) { sh.getRange(row, 1, 1, 12).clearContent(); sh.getRange(row, 14).clearContent(); } else sh.deleteRow(row);
}
function log_(se, act, ref, note) {
  var s = ss_().getSheetByName('Nhật ký');
  if (!s) {
    s = ss_().insertSheet('Nhật ký');
    s.getRange(1, 1, 1, 5).setValues([['Thời gian', 'Người dùng', 'Thao tác', 'Đối tượng', 'Chi tiết']]);
    s.setFrozenRows(1);
  }
  s.appendRow([new Date(), se.u, act, ref, note || '']);
}

/* ---------- tài khoản ---------- */
function users_(create) {
  var s = ss_().getSheetByName('Tài khoản');
  if (!s && create) {
    s = ss_().insertSheet('Tài khoản');
    s.getRange(1, 1, 1, 7).setValues([['Tên đăng nhập', 'Muối', 'Mã băm', 'Phải đổi mật khẩu', 'Họ tên', 'Vai trò', 'Hoạt động']]);
    s.hideSheet();
  }
  return s;
}
function userRows_() {
  var s = users_(false); if (!s || s.getLastRow() < 2) return [];
  return s.getRange(2, 1, s.getLastRow() - 1, 7).getValues().map(function (r, i) {
    return { row: i + 2, u: String(r[0]).toLowerCase(), salt: r[1], hash: r[2], must: r[3] === true || String(r[3]).toUpperCase() === 'TRUE', name: r[4], role: r[5] || 'staff', active: !(r[6] === false || String(r[6]).toUpperCase() === 'FALSE') };
  });
}
function findUser_(u) {
  u = String(u || '').toLowerCase();
  var l = userRows_();
  for (var i = 0; i < l.length; i++) if (l[i].u === u) return l[i];
  return null;
}
function setPass_(user, pass, must) {
  var s = users_(true), salt = Utilities.getUuid(), f = findUser_(user);
  s.getRange(f.row, 2, 1, 3).setValues([[salt, sha_(salt + pass), must]]);
}
function createUser_(user, pass, must, name, role) {
  var s = users_(true), salt = Utilities.getUuid();
  s.appendRow([user, salt, sha_(salt + pass), must, name || user, role || 'staff', true]);
}
function datLaiMatKhau() {
  var ui = SpreadsheetApp.getUi();
  var r = ui.prompt('Đặt lại mật khẩu', 'Nhập tên đăng nhập cần đặt lại:', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  var f = findUser_(r.getResponseText().trim());
  if (!f) { ui.alert('Không có tài khoản này.'); return; }
  var p = tempPass_();
  setPass_(f.u, p, true);
  users_(true).getRange(f.row, 7).setValue(true);
  ui.alert('Mật khẩu tạm của ' + f.u + ': ' + p + '\nĐăng nhập xong sẽ phải đổi mật khẩu.');
}
function login(user, pass) {
  user = String(user || '').trim().toLowerCase();
  pass = String(pass || '');
  var cache = CacheService.getScriptCache(), lk = 'fail_' + user, f = +cache.get(lk) || 0;
  if (f >= 5) return { ok: false, msg: 'Sai quá nhiều lần. Thử lại sau 10 phút.' };
  var u = findUser_(user);
  if (u && u.active && sha_(u.salt + pass) === u.hash) {
    cache.remove(lk);
    var token = Utilities.getUuid();
    cache.put('s_' + token, JSON.stringify({ u: u.u }), 21600);
    return { ok: true, token: token, name: u.name, role: u.role, must: u.must };
  }
  cache.put(lk, String(f + 1), 600);
  return { ok: false, msg: (u && !u.active) ? 'Tài khoản đã bị khóa. Liên hệ quản trị viên.' : 'Sai tên đăng nhập hoặc mật khẩu.' };
}
function session_(token) {
  var raw = CacheService.getScriptCache().get('s_' + token);
  if (!raw) throw new Error('HET_PHIEN');
  var se = JSON.parse(raw), u = findUser_(se.u);
  if (!u || !u.active) throw new Error('HET_PHIEN');
  return { u: u.u, name: u.name, role: u.role, must: u.must, token: token };
}
function logout(token) { CacheService.getScriptCache().remove('s_' + token); return true; }
function changePassword(token, oldp, newp) {
  var se = session_(token);
  newp = String(newp || '');
  if (newp.length < 8) throw new Error('Mật khẩu mới tối thiểu 8 ký tự.');
  if (newp === oldp) throw new Error('Mật khẩu mới phải khác mật khẩu cũ.');
  var u = findUser_(se.u);
  if (sha_(u.salt + oldp) !== u.hash) throw new Error('Mật khẩu cũ không đúng.');
  setPass_(se.u, newp, false);
  return true;
}
function setupStatus() { return userRows_().length === 0; }
function firstSetup(user, pass) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    if (!setupStatus()) return { ok: false, msg: 'Đã có tài khoản. Vui lòng đăng nhập.' };
    user = String(user || '').trim().toLowerCase();
    pass = String(pass || '');
    if (!/^[a-z0-9._-]{3,30}$/.test(user)) return { ok: false, msg: 'Tên đăng nhập 3-30 ký tự: chữ thường, số, . _ -' };
    if (pass.length < 8) return { ok: false, msg: 'Mật khẩu tối thiểu 8 ký tự.' };
    createUser_(user, pass, false, 'Quản trị', 'admin');
    var token = Utilities.getUuid();
    CacheService.getScriptCache().put('s_' + token, JSON.stringify({ u: user }), 21600);
    return { ok: true, token: token, name: 'Quản trị', role: 'admin', must: false };
  } finally { lock.releaseLock(); }
}

/* ---------- cổng API ---------- */
function api(token, action, p) {
  var se = session_(token);
  if (se.must) throw new Error('Cần đổi mật khẩu trước.');
  var A = ACTIONS_[action];
  if (!A) throw new Error('Chức năng không hợp lệ.');
  if (A.admin && se.role !== 'admin') throw new Error('Chỉ quản trị viên được dùng chức năng này.');
  if (A.write) {
    var lock = LockService.getScriptLock();
    lock.waitLock(20000);
    try { var r = A.fn(p || {}, se); SpreadsheetApp.flush(); return r; }
    finally { lock.releaseLock(); }
  }
  return A.fn(p || {}, se);
}

/* ---------- đọc dữ liệu ---------- */
function data_() {
  var D = {};
  D.prods = []; D.pm = {};
  rd_('Sản phẩm', 9).forEach(function (r) {
    if (r[0] === '') return;
    var p = { ma: String(r[0]), ten: String(r[1]), dvt: String(r[2]), gianhap: num_(r[3]), giaban: num_(r[4]), tondau: num_(r[5]), an: r[6] === true, nguong: r[8] === '' ? null : num_(r[8]) };
    D.prods.push(p); D.pm[p.ma] = p;
  });
  D.nhap = rd_('Nhập hàng', 8).filter(function (r) { return r[1] !== ''; }).map(function (r) {
    var sl = num_(r[3]), gia = num_(r[4]);
    return { key: key_(r[0]), ma: String(r[1]), sl: sl, gia: gia, tt: sl * gia, ncc: String(r[6]) };
  });
  D.ban = [];
  rd_('Bán hàng', 14).forEach(function (r, i) {
    if (r[1] === '' || r[4] === '') return;
    D.ban.push({ row: i + 2, key: key_(r[0]), ngay: r[0], id: String(r[1]), kh: String(r[2]), ma: String(r[4]), sl: num_(r[5]), gia: r[6] === '' ? '' : num_(r[6]), cuoc: num_(r[11]), tay: r[13] === '' ? '' : num_(r[13]) });
  });
  D.thu = rd_('Phiếu thu', 6).filter(function (r) { return r[1] !== ''; }).map(function (r, i) { return { id: String(r[1]), date: r[0], key: key_(r[0]), kh: String(r[2]), tien: num_(r[3]), ht: r[4], nd: String(r[5]) }; });
  D.chi = rd_('Phiếu chi', 6).filter(function (r) { return r[1] !== ''; }).map(function (r) { return { id: String(r[1]), date: r[0], key: key_(r[0]), ncc: String(r[2]), tien: num_(r[3]), ht: r[4], nd: String(r[5]) }; });
  D.dc = rd_('Điều chỉnh kho', 6).filter(function (r) { return r[1] !== ''; }).map(function (r) { return { key: key_(r[0]), ma: String(r[1]), sl: num_(r[3]) }; });
  D.kh = []; D.khm = {};
  rd_('Khách hàng', 5).forEach(function (r) {
    if (r[0] === '') return;
    var c = { ma: String(r[0]), ten: String(r[1]), sdt: String(r[2]), diachi: String(r[3]), no: num_(r[4]) };
    D.kh.push(c); D.khm[c.ma] = c;
  });
  D.ncc = []; D.nccm = {};
  rd_('Nhà cung cấp', 6).forEach(function (r) {
    if (r[0] === '') return;
    var c = { ma: String(r[0]), ten: String(r[1]), sdt: String(r[2]), diachi: String(r[3]), gc: String(r[4]), no: num_(r[5]) };
    D.ncc.push(c); D.nccm[c.ma] = c;
  });
  return D;
}
/* giá vốn bình quân tại ngày bán: (tồn đầu × giá nhập + tổng tiền nhập đến ngày đó) / (tồn đầu + SL nhập đến ngày đó) */
function avgCost_(D, p, key) {
  var tt = p.tondau * p.gianhap, sl = p.tondau;
  D.nhap.forEach(function (n) { if (n.ma === p.ma && n.key <= key) { tt += n.tt; sl += n.sl; } });
  return sl > 0 ? tt / sl : p.gianhap;
}
function avgNow_(D, p) {
  var tt = p.tondau * p.gianhap, sl = p.tondau;
  D.nhap.forEach(function (n) { if (n.ma === p.ma) { tt += n.tt; sl += n.sl; } });
  return sl > 0 ? tt / sl : p.gianhap;
}
function lineCalc_(D, l) {
  var p = D.pm[l.ma] || { giaban: 0, gianhap: 0, ten: l.ma, dvt: '', tondau: 0, ma: l.ma };
  var gia = l.gia === '' ? p.giaban : l.gia;
  var dv = l.tay !== '' ? l.tay : avgCost_(D, p, l.key);
  return { gia: gia, tt: l.sl * gia, von: l.sl * dv, p: p };
}
function stockMap_(D) {
  var m = {};
  D.prods.forEach(function (p) { m[p.ma] = { nhap: 0, ban: 0, dc: 0, ton: p.tondau }; });
  D.nhap.forEach(function (n) { if (m[n.ma]) { m[n.ma].nhap += n.sl; m[n.ma].ton += n.sl; } });
  D.ban.forEach(function (b) { if (m[b.ma]) { m[b.ma].ban += b.sl; m[b.ma].ton -= b.sl; } });
  D.dc.forEach(function (d) { if (m[d.ma]) { m[d.ma].dc += d.sl; m[d.ma].ton += d.sl; } });
  return m;
}
function phieu_(D) {
  var map = {}, list = [];
  D.ban.forEach(function (b) {
    var h = map[b.id];
    if (!h) { h = map[b.id] = { id: b.id, ngay: dmy_(b.ngay), key: b.key, kh: b.kh, hang: 0, von: 0, cuoc: 0, dong: 0 }; list.push(h); }
    var c = lineCalc_(D, b);
    h.hang += c.tt; h.von += c.von; h.cuoc += b.cuoc; h.dong++;
  });
  return { map: map, list: list };
}
function debtKh_(D, P) {
  var m = {};
  D.kh.forEach(function (c) { m[c.ma] = { dau: c.no, mua: 0, cuoc: 0, thu: 0 }; });
  P.list.forEach(function (h) { var x = m[h.kh]; if (x) { x.mua += h.hang; x.cuoc += h.cuoc; } });
  D.thu.forEach(function (t) { var x = m[t.kh]; if (x) x.thu += t.tien; });
  Object.keys(m).forEach(function (k) { var x = m[k]; x.con = x.dau + x.mua + x.cuoc - x.thu; });
  return m;
}
function debtNcc_(D) {
  var m = {};
  D.ncc.forEach(function (c) { m[c.ma] = { dau: c.no, nhap: 0, chi: 0 }; });
  D.nhap.forEach(function (n) { var x = m[n.ncc]; if (x) x.nhap += n.tt; });
  D.chi.forEach(function (t) { var x = m[t.ncc]; if (x) x.chi += t.tien; });
  Object.keys(m).forEach(function (k) { var x = m[k]; x.con = x.dau + x.nhap - x.chi; });
  return m;
}
function admin_(se) { return se.role === 'admin'; }

/* ---------- danh mục ---------- */
/* thông tin cửa hàng: lưu ở tab "Cài đặt" (cột A tên mục, cột B giá trị), sửa được trong app */
var CFGROWS_ = [['ten', 'Tên cửa hàng (in trên phiếu)'], ['ngan', 'Tên hiển thị trong app'], ['diachi', 'Địa chỉ (in trên phiếu)'], ['sdt', 'Điện thoại (in trên phiếu)'], ['nganhang', 'Thanh toán (ngân hàng - STK - chủ TK)']];
function cfg_() {
  var o = { ten: CFG.ten, ngan: 'Quản lý bán hàng', diachi: CFG.diachi, sdt: CFG.sdt, nganhang: CFG.nganhang, nguong: CFG.nguong, mien: CFG.mien };
  var sh = ss_().getSheetByName('Cài đặt');
  if (!sh) return o;
  var v = sh.getRange(2, 1, CFGROWS_.length, 2).getValues();
  CFGROWS_.forEach(function (k, i) { if (String(v[i][0]) === k[1]) o[k[0]] = String(v[i][1]); });
  return o;
}
function setCfg_(p, se) {
  var sh = ss_().getSheetByName('Cài đặt');
  if (!sh) { sh = ss_().insertSheet('Cài đặt'); sh.getRange(1, 1, 1, 2).setValues([['Mục', 'Giá trị']]); sh.setFrozenRows(1); sh.setColumnWidth(1, 260); sh.setColumnWidth(2, 460); }
  var vals = CFGROWS_.map(function (k) { return [k[1], String(p[k[0]] == null ? '' : p[k[0]]).trim()]; });
  if (!vals[1][1]) vals[1][1] = vals[0][1] || 'Quản lý bán hàng';
  sh.getRange(2, 1, vals.length, 2).setValues(vals);
  log_(se, 'Sửa thông tin cửa hàng', vals[0][1], vals[2][1] + ' · ' + vals[3][1]);
  return cfg_();
}
function me_(p, se) { return { name: se.name, role: se.role, u: se.u, cfg: cfg_() }; }
function products_(p, se) {
  var D = data_(), st = stockMap_(D), a = admin_(se);
  return D.prods.map(function (x) {
    var o = { ma: x.ma, ten: x.ten, dvt: x.dvt, giaban: x.giaban, an: x.an, ton: st[x.ma].ton, nguong: x.nguong };
    if (a) { o.gianhap = x.gianhap; o.tondau = x.tondau; o.bq = Math.round(avgNow_(D, x)); }
    return o;
  });
}
function saveProduct_(p, se) {
  var ma = String(p.ma || '').trim(), ten = String(p.ten || '').trim();
  if (!ma || !ten) throw new Error('Cần mã và tên sản phẩm.');
  if (/\s/.test(ma)) throw new Error('Mã sản phẩm không có khoảng trắng.');
  var sh = sheet_('Sản phẩm'), v = sh.getRange(2, 1, Math.max(1, sh.getMaxRows() - 1), 1).getValues(), row = 0;
  for (var i = 0; i < v.length; i++) if (String(v[i][0]).toLowerCase() === ma.toLowerCase()) { row = i + 2; break; }
  if (p.moi && row) throw new Error('Mã sản phẩm đã tồn tại.');
  if (!row) { row = lastRow_(sh, 1) + 1; ensureRows_(sh, row); }
  sh.getRange(row, 1, 1, 7).setValues([[ma, ten, String(p.dvt || ''), num_(p.gianhap), num_(p.giaban), num_(p.tondau), p.an === true]]);
  sh.getRange(row, 9).setValue(p.nguong === '' || p.nguong == null ? '' : num_(p.nguong));
  return { ma: ma };
}
function custs_(p, se) {
  var D = data_(), P = phieu_(D), m = debtKh_(D, P), a = admin_(se);
  return D.kh.map(function (c) {
    var x = m[c.ma];
    return { ma: c.ma, ten: c.ten, sdt: c.sdt, diachi: c.diachi, no: a ? c.no : undefined, con: x.con, mua: x.mua };
  });
}
function saveCust_(p, se) {
  var ten = String(p.ten || '').trim();
  if (!ten) throw new Error('Cần tên khách hàng.');
  var D = data_(), sh = sheet_('Khách hàng'), row = 0, ma = String(p.ma || '');
  if (ma) {
    var v = sh.getRange(2, 1, Math.max(1, sh.getMaxRows() - 1), 1).getValues();
    for (var i = 0; i < v.length; i++) if (String(v[i][0]) === ma) { row = i + 2; break; }
    if (!row) throw new Error('Không tìm thấy khách.');
    sh.getRange(row, 2, 1, 3).setValues([[ten, String(p.sdt || ''), String(p.diachi || '')]]);
    if (admin_(se) && p.no !== undefined && p.no !== '') sh.getRange(row, 5).setValue(num_(p.no));
    return { ma: ma };
  }
  var used = {}; D.kh.forEach(function (c) { used[c.ma.toLowerCase()] = 1; });
  ma = uniqCode_(slug_(ten), used);
  row = lastRow_(sh, 1) + 1; ensureRows_(sh, row);
  sh.getRange(row, 1, 1, 5).setValues([[ma, ten, String(p.sdt || ''), String(p.diachi || ''), admin_(se) ? num_(p.no) : 0]]);
  return { ma: ma };
}
function suppliers_(p, se) {
  var D = data_(), m = debtNcc_(D);
  return D.ncc.map(function (c) { return { ma: c.ma, ten: c.ten, sdt: c.sdt, diachi: c.diachi, gc: c.gc, no: admin_(se) ? c.no : undefined, con: m[c.ma].con }; });
}
function saveSupplier_(p, se) {
  var ten = String(p.ten || '').trim();
  if (!ten) throw new Error('Cần tên nhà cung cấp.');
  var D = data_(), sh = sheet_('Nhà cung cấp'), row = 0, ma = String(p.ma || '');
  if (ma) {
    var v = sh.getRange(2, 1, Math.max(1, sh.getMaxRows() - 1), 1).getValues();
    for (var i = 0; i < v.length; i++) if (String(v[i][0]) === ma) { row = i + 2; break; }
    if (!row) throw new Error('Không tìm thấy nhà cung cấp.');
    sh.getRange(row, 2, 1, 4).setValues([[ten, String(p.sdt || ''), String(p.diachi || ''), String(p.gc || '')]]);
    if (admin_(se) && p.no !== undefined && p.no !== '') sh.getRange(row, 6).setValue(num_(p.no));
    return { ma: ma };
  }
  var used = {}; D.ncc.forEach(function (c) { used[c.ma.toLowerCase()] = 1; });
  ma = uniqCode_(slug_(ten), used);
  row = lastRow_(sh, 1) + 1; ensureRows_(sh, row);
  sh.getRange(row, 1, 1, 6).setValues([[ma, ten, String(p.sdt || ''), String(p.diachi || ''), String(p.gc || ''), admin_(se) ? num_(p.no) : 0]]);
  return { ma: ma };
}

/* ---------- bán hàng ---------- */
function addReceipt_(ngay, kh, tien, ht, nd) {
  var sh = sheet_('Phiếu thu'), r = lastRow_(sh, 2) + 1, id = nextNo_(sh, 2, 'LT', '-');
  ensureRows_(sh, r);
  var now = new Date(), d = ngay ? new Date(ngay.getFullYear(), ngay.getMonth(), ngay.getDate(), now.getHours(), now.getMinutes(), now.getSeconds()) : now;
  sh.getRange(r, 1, 1, 6).setValues([[d, id, kh, tien, ht || 'Tiền mặt', nd || '']]);
  return id;
}
function addPayment_(ngay, ncc, tien, ht, nd) {
  var sh = sheet_('Phiếu chi'), r = lastRow_(sh, 2) + 1, id = nextNo_(sh, 2, 'PC', '-');
  ensureRows_(sh, r);
  var now = new Date(), d = ngay ? new Date(ngay.getFullYear(), ngay.getMonth(), ngay.getDate(), now.getHours(), now.getMinutes(), now.getSeconds()) : now;
  sh.getRange(r, 1, 1, 6).setValues([[d, id, ncc, tien, ht || 'Tiền mặt', nd || '']]);
  return id;
}
function sale_(p, se) {
  var D = data_(), ngay = parseDate_(p.ngay);
  var kh = String(p.khach || '');
  if (!D.khm[kh]) throw new Error('Hãy chọn khách hàng (hoặc thêm khách mới trước).');
  var items = (p.items || []).filter(function (i) { return i.ma || i.sl; });
  if (!items.length) throw new Error('Chưa có mặt hàng nào.');
  var need = {};
  items.forEach(function (i) {
    var pr = D.pm[i.ma];
    if (!pr) throw new Error('Mã sản phẩm không có: ' + i.ma);
    var sl = num_(i.sl);
    if (!(sl > 0)) throw new Error('Số lượng phải lớn hơn 0: ' + pr.ten);
    if (i.gia !== '' && i.gia != null && !(num_(i.gia) >= 0)) throw new Error('Giá không hợp lệ: ' + pr.ten);
    need[i.ma] = (need[i.ma] || 0) + sl;
  });
  var st = stockMap_(D);
  Object.keys(need).forEach(function (ma) {
    if (st[ma].ton < need[ma] - 1e-9) throw new Error('Không đủ tồn: ' + D.pm[ma].ten + ' (còn ' + st[ma].ton + ', cần ' + need[ma] + ').');
  });
  var cuoc = Math.max(0, num_(p.cuoc)), thu = Math.max(0, num_(p.thu));
  var sh = sheet_('Bán hàng'), id = nextNo_(sh, 2, 'PBH'), r0 = lastRow_(sh, 2) + 1, n = items.length;
  ensureRows_(sh, r0 + n);
  var a = [], b = [], c = [];
  items.forEach(function (i, k) {
    a.push([ngay, id, kh]);
    b.push([i.ma, num_(i.sl), i.gia === '' || i.gia == null ? '' : num_(i.gia)]);
    c.push([k === 0 && cuoc > 0 ? cuoc : '']);
  });
  sh.getRange(r0, 1, n, 3).setValues(a);
  sh.getRange(r0, 5, n, 3).setValues(b);
  sh.getRange(r0, 12, n, 1).setValues(c);
  var tong = 0;
  items.forEach(function (i) { var pr = D.pm[i.ma]; tong += num_(i.sl) * (i.gia === '' || i.gia == null ? pr.giaban : num_(i.gia)); });
  var rid = '';
  if (thu > 0) rid = addReceipt_(ngay, kh, thu, p.ht, 'Thu khi bán ' + id);
  return { id: id, tong: tong, cuoc: cuoc, thu: rid };
}
function docs_(p, se) {
  var D = data_(), P = phieu_(D), a = admin_(se);
  var q = String(p.q || '').toLowerCase();
  return P.list.slice().reverse().map(function (h) {
    var c = D.khm[h.kh];
    return { id: h.id, ngay: h.ngay, kh: h.kh, ten: c ? c.ten : h.kh, tong: h.hang, cuoc: h.cuoc, dong: h.dong, lai: a ? h.hang - h.von : undefined };
  }).filter(function (x) { return !q || (x.id + ' ' + x.ten).toLowerCase().indexOf(q) >= 0; }).slice(0, 300);
}
function getDoc_(p, se) {
  var D = data_(), id = String(p.id), items = [], h = null, tong = 0;
  D.ban.forEach(function (b) {
    if (b.id !== id) return;
    var c = lineCalc_(D, b);
    if (!h) h = { ngay: dmy_(b.ngay), iso: key_(b.ngay), kh: b.kh, cuoc: 0 };
    h.cuoc += b.cuoc;
    items.push({ ma: b.ma, ten: c.p.ten, dvt: c.p.dvt, sl: b.sl, gia: c.gia, tt: c.tt });
    tong += c.tt;
  });
  if (!h) throw new Error('Không tìm thấy phiếu ' + id);
  var kh = D.khm[h.kh] || { ten: h.kh, sdt: '', diachi: '' };
  var P = phieu_(D), m = debtKh_(D, P), thu = 0;
  D.thu.forEach(function (t) { if (t.nd === 'Thu khi bán ' + id) thu += t.tien; });
  return { id: id, ngay: h.ngay, iso: h.iso, kh: { ma: h.kh, ten: kh.ten, sdt: kh.sdt, diachi: kh.diachi }, items: items, tong: tong, cuoc: h.cuoc, thu: thu, conno: m[h.kh] ? m[h.kh].con : 0, cfg: cfg_() };
}
/* sửa phiếu bán (xuất nhầm hàng, sai số lượng, sai giá, sai khách, sai cước).
   Giữ nguyên số phiếu. Công nợ và tồn kho tự tính lại vì chúng được tính từ các dòng bán.
   Kiểm tra đủ điều kiện trước, chỉ ghi khi mọi thứ hợp lệ. Ghi nhật ký giá trị trước và sau. */
function lineTxt_(ma, sl, gia, D) { var p = D.pm[ma]; return (p ? p.ten : ma) + ' x' + sl + (gia === '' || gia == null ? '' : ' @' + gia); }
function editDoc_(p, se) {
  var id = String(p.id || ''), D = data_();
  var old = D.ban.filter(function (b) { return b.id === id; });
  if (!old.length) throw new Error('Không tìm thấy phiếu ' + id);
  var khCu = old[0].kh, kh = String(p.khach || khCu);
  if (!D.khm[kh]) throw new Error('Hãy chọn khách hàng (hoặc thêm khách mới trước).');
  var ngay = p.ngay ? parseDate_(p.ngay) : old[0].ngay;
  var items = (p.items || []).filter(function (i) { return i.ma || i.sl; });
  if (!items.length) throw new Error('Phiếu phải còn ít nhất một mặt hàng. Muốn bỏ cả phiếu hãy dùng "Xóa phiếu".');
  var need = {};
  items.forEach(function (i) {
    var pr = D.pm[i.ma];
    if (!pr) throw new Error('Mã sản phẩm không có: ' + i.ma);
    var sl = num_(i.sl);
    if (!(sl > 0)) throw new Error('Số lượng phải lớn hơn 0: ' + pr.ten);
    if (i.gia !== '' && i.gia != null && !(num_(i.gia) >= 0)) throw new Error('Giá không hợp lệ: ' + pr.ten);
    need[i.ma] = (need[i.ma] || 0) + sl;
  });
  /* tồn khả dụng = tồn khi chưa tính phiếu này */
  var Dx = {}; Object.keys(D).forEach(function (k) { Dx[k] = D[k]; });
  Dx.ban = D.ban.filter(function (b) { return b.id !== id; });
  var st = stockMap_(Dx);
  Object.keys(need).forEach(function (ma) {
    if (st[ma].ton < need[ma] - 1e-9) throw new Error('Không đủ tồn: ' + D.pm[ma].ten + ' (còn ' + st[ma].ton + ', cần ' + need[ma] + ').');
  });
  var cuoc = Math.max(0, num_(p.cuoc));
  var khCuTen = D.khm[khCu] ? D.khm[khCu].ten : khCu, noCu = (debtKh_(D, phieu_(D))[khCu] || { con: 0 }).con;
  var noMoiTruoc = (debtKh_(D, phieu_(D))[kh] || { con: 0 }).con;
  var truocTxt = old.map(function (b) { return lineTxt_(b.ma, b.sl, b.gia, D); }).join('; ') + ' · cước ' + old.reduce(function (t, b) { return t + b.cuoc; }, 0) + ' · ' + khCuTen + ' · ' + dmy_(old[0].ngay);
  var sh = sheet_('Bán hàng'), rows = old.map(function (b) { return b.row; }), n = items.length, m = old.length, k;
  for (k = 0; k < Math.min(n, m); k++) {
    var r = rows[k], it = items[k], gia = it.gia === '' || it.gia == null ? '' : num_(it.gia);
    sh.getRange(r, 1, 1, 3).setValues([[ngay, id, kh]]);
    sh.getRange(r, 5, 1, 3).setValues([[it.ma, num_(it.sl), gia]]);
    sh.getRange(r, 12).setValue(k === 0 && cuoc > 0 ? cuoc : '');
    if (old[k].ma !== it.ma) sh.getRange(r, 14).clearContent();
  }
  if (n < m) rows.slice(n).sort(function (x, y) { return y - x; }).forEach(function (r) { delRowBan_(sh, r); });
  if (n > m) {
    var r0 = lastRow_(sh, 2) + 1, a = [], b = [], c = [];
    ensureRows_(sh, r0 + (n - m));
    items.slice(m).forEach(function (it) { a.push([ngay, id, kh]); b.push([it.ma, num_(it.sl), it.gia === '' || it.gia == null ? '' : num_(it.gia)]); c.push(['']); });
    sh.getRange(r0, 1, n - m, 3).setValues(a); sh.getRange(r0, 5, n - m, 3).setValues(b); sh.getRange(r0, 12, n - m, 1).setValues(c);
  }
  /* đổi khách thì phiếu thu ghi kèm khi bán cũng chuyển theo */
  var chuyen = 0;
  if (kh !== khCu) {
    var ts = sheet_('Phiếu thu'), tv = rd_('Phiếu thu', 6);
    tv.forEach(function (t, i) { if (String(t[2]) === khCu && String(t[5]) === 'Thu khi bán ' + id) { ts.getRange(i + 2, 3).setValue(kh); chuyen++; } });
  }
  var D2 = data_(), d2 = debtKh_(D2, phieu_(D2)), tong = 0;
  items.forEach(function (i) { var pr = D2.pm[i.ma]; tong += num_(i.sl) * (i.gia === '' || i.gia == null ? pr.giaban : num_(i.gia)); });
  var sauTxt = items.map(function (i) { return lineTxt_(i.ma, num_(i.sl), i.gia, D2); }).join('; ') + ' · cước ' + cuoc + ' · ' + D2.khm[kh].ten + ' · ' + dmy_(ngay);
  var noMoi = (d2[kh] || { con: 0 }).con;
  log_(se, 'Sửa phiếu bán', id, 'TRƯỚC: ' + truocTxt + ' || SAU: ' + sauTxt + ' · nợ ' + D2.khm[kh].ten + ' ' + Math.round(kh === khCu ? noCu : noMoiTruoc) + ' → ' + Math.round(noMoi) + (kh !== khCu ? ' · nợ ' + khCuTen + ' ' + Math.round(noCu) + ' → ' + Math.round((d2[khCu] || { con: 0 }).con) : '') + (chuyen ? ' · chuyển ' + chuyen + ' phiếu thu kèm theo' : ''));
  return { id: id, tong: tong, cuoc: cuoc, ten: D2.khm[kh].ten, truoc: kh === khCu ? noCu : noMoiTruoc, sau: noMoi, doiKhach: kh !== khCu, tenCu: khCuTen, truocCu: noCu, sauCu: (d2[khCu] || { con: 0 }).con };
}
function delDoc_(p, se) {
  var id = String(p.id || ''), sh = sheet_('Bán hàng'), D = data_();
  var rows = D.ban.filter(function (b) { return b.id === id; });
  if (!rows.length) throw new Error('Không tìm thấy phiếu ' + id);
  var d = getDoc_({ id: id }, se), khMa = d.kh.ma;
  var truoc = (debtKh_(D, phieu_(D))[khMa] || { con: 0 }).con;
  rows.map(function (b) { return b.row; }).sort(function (x, y) { return y - x; }).forEach(function (r) { delRowBan_(sh, r); });
  /* xóa phiếu thu gắn với phiếu này: "Thu khi bán <số phiếu>" hoặc nội dung có ghi đúng số phiếu (không đụng phiếu Điều chỉnh) */
  var ts = sheet_('Phiếu thu'), nt = 0, tienThu = 0, tv = rd_('Phiếu thu', 6);
  var re = new RegExp('(^|[^A-Za-z0-9])' + id.replace(/[.*+?^${}()|[\]\\]/g, '\\$&') + '($|[^A-Za-z0-9])');
  for (var i = tv.length - 1; i >= 0; i--) {
    if (String(tv[i][2]) !== khMa || String(tv[i][4]) === 'Điều chỉnh') continue;
    var nd = String(tv[i][5]);
    if (nd === 'Thu khi bán ' + id || re.test(nd)) { tienThu += num_(tv[i][3]); delRow_(ts, i + 2, 6); nt++; }
  }
  var D2 = data_(), sau = (debtKh_(D2, phieu_(D2))[khMa] || { con: 0 }).con;
  log_(se, 'Xóa phiếu bán', id, d.kh.ten + ' · hàng ' + d.tong + ' · cước ' + d.cuoc + ' · ' + rows.length + ' dòng' + (nt ? ' · xóa ' + nt + ' phiếu thu kèm theo (' + tienThu + ')' : '') + ' · nợ ' + Math.round(truoc) + ' → ' + Math.round(sau));
  return { id: id, thu: nt, tienThu: tienThu, ten: d.kh.ten, truoc: truoc, sau: sau };
}
/* điều chỉnh công nợ khách: ghi vào Phiếu thu với hình thức "Điều chỉnh" (giảm nợ = số dương, tăng nợ = số âm), không tính vào tiền đã thu */
function adjDebt_(p, se) {
  var D = data_(), kh = String(p.khach || ''), tien = num_(p.tien), ly = String(p.ly || '').trim();
  if (!D.khm[kh]) throw new Error('Hãy chọn khách hàng.');
  if (!(tien > 0)) throw new Error('Số tiền phải lớn hơn 0.');
  if (!ly) throw new Error('Cần ghi lý do điều chỉnh.');
  var tang = p.loai === 'tang', truoc = debtKh_(D, phieu_(D))[kh].con;
  var id = addReceipt_(parseDate_(p.ngay), kh, tang ? -tien : tien, 'Điều chỉnh', (tang ? 'Điều chỉnh tăng nợ: ' : 'Điều chỉnh giảm nợ: ') + ly);
  var sau = truoc + (tang ? tien : -tien);
  log_(se, 'Điều chỉnh công nợ', id, D.khm[kh].ten + ' · ' + (tang ? 'tăng ' : 'giảm ') + tien + ' · nợ ' + Math.round(truoc) + ' → ' + Math.round(sau) + ' · ' + ly);
  return { id: id, truoc: truoc, sau: sau, ten: D.khm[kh].ten };
}

/* ---------- nhập hàng, thu, chi ---------- */
function purchase_(p, se) {
  var D = data_(), ngay = parseDate_(p.ngay), ncc = String(p.ncc || '');
  if (!D.nccm[ncc]) throw new Error('Hãy chọn nhà cung cấp.');
  var items = (p.items || []).filter(function (i) { return i.ma || i.sl || i.tong; });
  if (!items.length) throw new Error('Chưa có mặt hàng nào.');
  var tot = 0;
  items.forEach(function (i) {
    var pr = D.pm[i.ma];
    if (!pr) throw new Error('Mã sản phẩm không có: ' + i.ma);
    if (!(num_(i.sl) > 0)) throw new Error('Số lượng phải lớn hơn 0: ' + pr.ten);
    if (!(num_(i.tong) > 0)) throw new Error('Nhập thành tiền của: ' + pr.ten);
    tot += num_(i.tong);
  });
  var sh = sheet_('Nhập hàng'), r0 = lastRow_(sh, 2) + 1, n = items.length;
  ensureRows_(sh, r0 + n);
  sh.getRange(r0, 1, n, 2).setValues(items.map(function (i) { return [ngay, i.ma]; }));
  sh.getRange(r0, 4, n, 2).setValues(items.map(function (i) { return [num_(i.sl), num_(i.tong) / num_(i.sl)]; }));
  sh.getRange(r0, 7, n, 1).setValues(items.map(function () { return [ncc]; }));
  var tra = Math.max(0, num_(p.tra)), pid = '';
  if (tra > 0) pid = addPayment_(ngay, ncc, tra, p.ht, 'Trả khi nhập hàng');
  return { so: n, tong: tot, chi: pid };
}
function receipt_(p, se) {
  var D = data_(), kh = String(p.khach || ''), tien = num_(p.tien);
  if (!D.khm[kh]) throw new Error('Hãy chọn khách hàng.');
  if (!(tien > 0)) throw new Error('Số tiền phải lớn hơn 0.');
  return { id: addReceipt_(parseDate_(p.ngay), kh, tien, p.ht, String(p.nd || 'Thu nợ')) };
}
function payment_(p, se) {
  var D = data_(), ncc = String(p.ncc || ''), tien = num_(p.tien);
  if (!D.nccm[ncc]) throw new Error('Hãy chọn nhà cung cấp.');
  if (!(tien > 0)) throw new Error('Số tiền phải lớn hơn 0.');
  return { id: addPayment_(parseDate_(p.ngay), ncc, tien, p.ht, String(p.nd || 'Trả tiền hàng')) };
}
function listThu_(p, se) {
  var D = data_();
  return D.thu.slice().reverse().slice(0, 200).map(function (t) { var c = D.khm[t.kh]; return { id: t.id, ngay: dmy_(t.date), ten: c ? c.ten : t.kh, tien: t.tien, ht: t.ht, nd: t.nd }; });
}
function listChi_(p, se) {
  var D = data_();
  return D.chi.slice().reverse().slice(0, 200).map(function (t) { var c = D.nccm[t.ncc]; return { id: t.id, ngay: dmy_(t.date), ten: c ? c.ten : t.ncc, tien: t.tien, ht: t.ht, nd: t.nd }; });
}
function delTx_(p, se) {
  var loai = p.loai === 'chi' ? 'chi' : 'thu', name = loai === 'chi' ? 'Phiếu chi' : 'Phiếu thu', sh = sheet_(name), v = rd_(name, 6);
  for (var i = 0; i < v.length; i++) if (String(v[i][1]) === String(p.id)) {
    log_(se, 'Xóa ' + name.toLowerCase(), p.id, v[i][2] + ' · ' + v[i][3] + ' · ' + v[i][5]);
    delRow_(sh, i + 2, 6); return { id: p.id };
  }
  throw new Error('Không tìm thấy phiếu.');
}

/* ---------- chi phí ---------- */
function listCP_(p, se) {
  return rd_('Chi phí', 4).map(function (r, i) { return { row: i + 2, ngay: dmy_(r[0]), loai: r[1], nd: r[2], tien: num_(r[3]), has: r[1] !== '' || r[3] !== '' }; })
    .filter(function (x) { return x.has; }).reverse().slice(0, 200);
}
function addCP_(p, se) {
  var tien = num_(p.tien);
  if (!(tien > 0)) throw new Error('Số tiền phải lớn hơn 0.');
  var loai = String(p.loai || '').trim();
  if (!loai) throw new Error('Chọn loại chi phí.');
  var sh = sheet_('Chi phí'), r = lastRow_(sh, 2); var v = sh.getRange(2, 4, Math.max(1, sh.getMaxRows() - 1), 1).getValues();
  var last = 1;
  for (var i = 0; i < v.length; i++) if (String(v[i][0]) !== '') last = i + 2;
  r = Math.max(r, last) + 1; ensureRows_(sh, r);
  sh.getRange(r, 1, 1, 4).setValues([[parseDate_(p.ngay), loai, String(p.nd || ''), tien]]);
  return { row: r };
}
function delCP_(p, se) {
  var sh = sheet_('Chi phí'), r = +p.row, v = sh.getRange(r, 1, 1, 4).getValues()[0];
  if (r < 2 || (v[1] === '' && v[3] === '')) throw new Error('Không tìm thấy dòng chi phí.');
  log_(se, 'Xóa chi phí', dmy_(v[0]), v[1] + ' · ' + v[2] + ' · ' + v[3]);
  delRow_(sh, r, 4);
  return { row: r };
}

/* ---------- kho ---------- */
function stock_(p, se) {
  var D = data_(), st = stockMap_(D), a = admin_(se);
  return D.prods.map(function (x) {
    var s = st[x.ma], bq = avgNow_(D, x), ng = x.nguong == null ? CFG.nguong : x.nguong;
    return { ma: x.ma, ten: x.ten, dvt: x.dvt, ton: s.ton, nhap: s.nhap, ban: s.ban, dc: s.dc, an: x.an, nguong: ng, giatri: a ? Math.round(s.ton * bq) : undefined };
  });
}
function stockCount_(p, se) {
  var D = data_(), st = stockMap_(D), rows = [], now = new Date();
  (p.items || []).forEach(function (i) {
    var s = st[i.ma]; if (!s) return;
    var tt = Number(i.tt);
    if (i.tt === '' || i.tt == null || !isFinite(tt) || tt < 0) return;
    var df = Math.round((tt - s.ton) * 1e6) / 1e6;
    if (df !== 0) rows.push([now, i.ma, '', df, 'Kiểm kho', String(p.ghichu || '')]);
  });
  if (!rows.length) return { so: 0 };
  var sh = sheet_('Điều chỉnh kho'), r0 = lastRow_(sh, 2) + 1;
  ensureRows_(sh, r0 + rows.length);
  sh.getRange(r0, 1, rows.length, 2).setValues(rows.map(function (r) { return [r[0], r[1]]; }));
  sh.getRange(r0, 4, rows.length, 3).setValues(rows.map(function (r) { return [r[3], r[4], r[5]]; }));
  log_(se, 'Kiểm kho', rows.length + ' mặt hàng', rows.map(function (r) { return r[1] + ':' + (r[3] > 0 ? '+' : '') + r[3]; }).join(', '));
  return { so: rows.length };
}

/* ---------- công nợ ---------- */
function debts_(p, se) {
  var D = data_(), P = phieu_(D), mk = debtKh_(D, P), mn = debtNcc_(D);
  return {
    kh: D.kh.map(function (c) { var x = mk[c.ma]; return { ma: c.ma, ten: c.ten, sdt: c.sdt, con: x.con, cuoc: x.cuoc }; }).filter(function (x) { return Math.abs(x.con) > 0.5; }).sort(function (a, b) { return b.con - a.con; }),
    ncc: D.ncc.map(function (c) { var x = mn[c.ma]; return { ma: c.ma, ten: c.ten, sdt: c.sdt, con: x.con }; }).filter(function (x) { return Math.abs(x.con) > 0.5; }).sort(function (a, b) { return b.con - a.con; })
  };
}
function statement_(p, se) {
  var D = data_(), P = phieu_(D), lines = [], loai = p.loai === 'ncc' ? 'ncc' : 'kh', ma = String(p.ma);
  var c = loai === 'kh' ? D.khm[ma] : D.nccm[ma];
  if (!c) throw new Error('Không tìm thấy đối tượng.');
  if (loai === 'kh') {
    P.list.forEach(function (h) {
      if (h.kh !== ma) return;
      lines.push({ k: h.key, id: h.id, nd: 'Bán hàng ' + h.id, tang: h.hang, giam: 0 });
      if (h.cuoc) lines.push({ k: h.key, id: h.id, nd: 'Cước vận chuyển thu hộ ' + h.id, tang: h.cuoc, giam: 0 });
    });
    D.thu.forEach(function (t) { if (t.kh === ma) lines.push({ k: t.key, id: t.id, nd: t.id + ' · ' + t.nd, tang: t.tien < 0 ? -t.tien : 0, giam: t.tien > 0 ? t.tien : 0 }); });
  } else {
    var grp = {};
    D.nhap.forEach(function (n) { if (n.ncc === ma) { var g = n.key + '|' + n.ma; var o = grp[g] = grp[g] || { k: n.key, id: '', nd: 'Nhập hàng', tang: 0, giam: 0, ma: n.ma }; o.tang += n.tt; } });
    Object.keys(grp).forEach(function (g) { var o = grp[g]; o.nd = 'Nhập ' + (D.pm[o.ma] ? D.pm[o.ma].ten : o.ma); lines.push(o); });
    D.chi.forEach(function (t) { if (t.ncc === ma) lines.push({ k: t.key, id: t.id, nd: t.id + ' · ' + t.nd, tang: 0, giam: t.tien }); });
  }
  lines.sort(function (a, b) { return a.k < b.k ? -1 : a.k > b.k ? 1 : (a.giam > 0) - (b.giam > 0) || (a.id < b.id ? -1 : 1); });
  var du = c.no;
  lines.forEach(function (l) { du += l.tang - l.giam; l.du = du; var q = l.k.split('-'); l.ngay = q[2] + '/' + q[1] + '/' + q[0]; });
  return { ten: c.ten, dau: c.no, lines: lines, con: du, loai: loai };
}

/* ---------- tổng quan, báo cáo ---------- */
function monthRange_(D, P) { return null; }
function dash_(p, se) {
  var D = data_(), P = phieu_(D), a = admin_(se), now = new Date();
  var today = key_(now), mon = today.slice(0, 7), yr = today.slice(0, 4);
  var o = { homnay: { dt: 0, phieu: 0 }, thang: { dt: 0, phieu: 0, lai: 0 }, nam: { dt: 0 }, tuan: [], canh: [] };
  var ex = {}; D.ban.forEach(function (b) { ex[b.id] = 1; });
  var day = {};
  P.list.forEach(function (h) {
    if (h.key === today) { o.homnay.dt += h.hang; o.homnay.phieu++; }
    if (h.key.slice(0, 7) === mon) { o.thang.dt += h.hang; o.thang.phieu++; o.thang.lai += h.hang - h.von; }
    if (h.key.slice(0, 4) === yr) o.nam.dt += h.hang;
    day[h.key] = (day[h.key] || 0) + h.hang;
  });
  for (var i = 6; i >= 0; i--) {
    var d = new Date(now.getFullYear(), now.getMonth(), now.getDate() - i);
    o.tuan.push({ d: Utilities.formatDate(d, TZ, 'dd/MM'), v: day[key_(d)] || 0 });
  }
  var mk = debtKh_(D, P), mn = debtNcc_(D), tk = 0, tn = 0, tt = 0, top = [];
  D.kh.forEach(function (c) { var x = mk[c.ma]; if (x.con > 0.5) { tk += x.con; top.push({ ten: c.ten, con: x.con }); } });
  D.ncc.forEach(function (c) { var x = mn[c.ma]; if (x.con > 0.5) tn += x.con; });
  top.sort(function (x, y) { return y.con - x.con; });
  o.no = { kh: tk, ncc: tn, top: top.slice(0, 5) };
  var st = stockMap_(D);
  D.prods.forEach(function (x) {
    var s = st[x.ma], ng = x.nguong == null ? CFG.nguong : x.nguong;
    tt += s.ton * avgNow_(D, x);
    if (!x.an && s.ton <= ng) o.canh.push({ ma: x.ma, ten: x.ten, ton: s.ton });
  });
  o.canh = o.canh.slice(0, 8);
  o.thu = 0; D.thu.forEach(function (t) { if (t.key === today && t.ht !== 'Điều chỉnh') o.thu += t.tien; });
  if (a) { o.ton = { giatri: Math.round(tt) }; o.mien = CFG.mien; }
  else { delete o.thang.lai; delete o.nam; }
  return o;
}
function report_(p, se) {
  var D = data_(), P = phieu_(D), yr = String(p.nam || key_(new Date()).slice(0, 4)), out = [];
  for (var m = 1; m <= 12; m++) out.push({ t: m, dt: 0, von: 0, cuoc: 0, cp: 0 });
  P.list.forEach(function (h) { if (h.key.slice(0, 4) === yr) { var o = out[+h.key.slice(5, 7) - 1]; o.dt += h.hang; o.von += h.von; o.cuoc += h.cuoc; } });
  rd_('Chi phí', 4).forEach(function (r) { if (r[3] === '' || !(r[0] instanceof Date)) return; var k = key_(r[0]); if (k.slice(0, 4) === yr) out[+k.slice(5, 7) - 1].cp += num_(r[3]); });
  var tot = { dt: 0, von: 0, cuoc: 0, cp: 0 };
  out.forEach(function (o) { o.lai = o.dt - o.von; o.ln = o.lai - o.cp; Object.keys(tot).forEach(function (k) { tot[k] += o[k]; }); });
  tot.lai = tot.dt - tot.von; tot.ln = tot.lai - tot.cp;
  return { nam: yr, thang: out, tong: tot, mien: CFG.mien };
}


/* ---------- xóa dữ liệu có kiểm soát ---------- */
var PURGE_ = {
  ban: { ten: 'Phiếu bán hàng (tab Bán hàng)', sh: 'Bán hàng', n: 14, id: 2, date: 1 },
  nhap: { ten: 'Nhập hàng', sh: 'Nhập hàng', n: 8, id: 2, date: 1 },
  thu: { ten: 'Phiếu thu', sh: 'Phiếu thu', n: 6, id: 2, date: 1 },
  chi: { ten: 'Phiếu chi', sh: 'Phiếu chi', n: 6, id: 2, date: 1 },
  cp: { ten: 'Chi phí', sh: 'Chi phí', n: 4, id: 2, date: 1 },
  dc: { ten: 'Điều chỉnh kho (kiểm kho)', sh: 'Điều chỉnh kho', n: 6, id: 2, date: 1 },
  kh: { ten: 'Danh mục khách hàng', sh: 'Khách hàng', n: 5, id: 1, master: true },
  ncc: { ten: 'Danh mục nhà cung cấp', sh: 'Nhà cung cấp', n: 6, id: 1, master: true },
  sp: { ten: 'Danh mục sản phẩm', sh: 'Sản phẩm', n: 9, id: 1, master: true }
};
function purgeRows_(k, tu, den) {
  var d = PURGE_[k], sh = sheet_(d.sh), n = sh.getMaxRows() - 1;
  if (n < 1) return [];
  var v = sh.getRange(2, 1, n, d.n).getValues(), rows = [];
  for (var i = 0; i < v.length; i++) {
    if (String(v[i][d.id - 1]) === '') continue;
    if (!d.master && (tu || den)) {
      var dt = v[i][d.date - 1], key = dt instanceof Date ? key_(dt) : '';
      if (!key || (tu && key < tu) || (den && key > den)) continue;
    }
    rows.push(i + 2);
  }
  return rows;
}
function purgeArgs_(p) {
  var ks = (p.loai || []).filter(function (k) { return PURGE_[k]; });
  if (!ks.length) throw new Error('Chưa chọn loại dữ liệu nào để xóa.');
  var tu = '', den = '';
  if (!p.tatca) {
    tu = String(p.tu || ''); den = String(p.den || '');
    if (!tu && !den) throw new Error('Chọn khoảng ngày hoặc chọn "Tất cả thời gian".');
    if (tu) parseDate_(tu); if (den) parseDate_(den);
    if (tu && den && tu > den) throw new Error('Ngày bắt đầu phải trước ngày kết thúc.');
  }
  return { ks: ks, tu: tu, den: den };
}
function purgePreview_(p, se) {
  var a = purgeArgs_(p), out = [];
  a.ks.forEach(function (k) {
    var rows = purgeRows_(k, a.tu, a.den), extra = '';
    if (k === 'ban' && rows.length) {
      var s = sheet_('Bán hàng'), col = s.getRange(2, 2, s.getMaxRows() - 1, 1).getValues(), ids = {};
      rows.forEach(function (r) { ids[String(col[r - 2][0])] = 1; });
      extra = Object.keys(ids).length + ' phiếu';
    }
    out.push({ k: k, ten: PURGE_[k].ten, so: rows.length, extra: extra, master: !!PURGE_[k].master });
  });
  return out;
}
function purgeBackup_(p, se) {
  var name = 'Sao lưu trước khi xóa - ' + ss_().getName() + ' - ' + Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH-mm') + '.xlsx';
  var r = UrlFetchApp.fetch('https://docs.google.com/spreadsheets/d/' + ss_().getId() + '/export?format=xlsx', { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }, muteHttpExceptions: true });
  if (r.getResponseCode() !== 200) throw new Error('Chưa xuất được Excel (mã ' + r.getResponseCode() + '). Hãy chạy lại sau khi cấp quyền cho script, hoặc dùng nút "Sao lưu ngay" rồi tải file về thủ công.');
  var blob = r.getBlob().setName(name), bytes = blob.getBytes();
  if (bytes.length < 1000) throw new Error('File Excel xuất ra bất thường, đã dừng để an toàn.');
  var f = DriveApp.createFile(blob);
  CacheService.getScriptCache().put('pb_' + se.u, JSON.stringify({ t: Date.now(), id: f.getId() }), 3600);
  log_(se, 'Sao lưu Excel trước khi xóa', name, Math.round(bytes.length / 1024) + ' KB');
  return { ten: name, url: f.getUrl(), kb: Math.round(bytes.length / 1024), b64: Utilities.base64Encode(bytes) };
}
function purgeRun_(p, se) {
  var a = purgeArgs_(p);
  if (String(p.xacnhan || '').trim().toUpperCase() !== 'XOA') throw new Error('Gõ đúng chữ XOA để xác nhận.');
  var raw = CacheService.getScriptCache().get('pb_' + se.u);
  if (!raw || Date.now() - JSON.parse(raw).t > 3600000) throw new Error('Cần sao lưu Excel trong vòng 60 phút trước khi xóa. Hãy bấm "Sao lưu Excel" trước.');
  var exp = p.expect || {}, plan = [];
  a.ks.forEach(function (k) {
    var rows = purgeRows_(k, a.tu, a.den);
    if (exp[k] !== undefined && +exp[k] !== rows.length) throw new Error('Dữ liệu đã thay đổi từ lúc xem trước (' + PURGE_[k].ten + ': ' + exp[k] + ' dòng, nay ' + rows.length + '). Hãy xem trước và sao lưu lại.');
    plan.push([k, rows]);
  });
  var res = [];
  plan.forEach(function (x) {
    var k = x[0], rows = x[1], sh = sheet_(PURGE_[k].sh);
    rows.slice().sort(function (m, n) { return n - m; }).forEach(function (r) {
      if (k === 'ban') delRowBan_(sh, r); else sh.deleteRow(r);
    });
    res.push(PURGE_[k].ten + ': ' + rows.length);
  });
  CacheService.getScriptCache().remove('pb_' + se.u);
  log_(se, 'Xóa dữ liệu có kiểm soát', a.tu || a.den ? (a.tu || '...') + ' đến ' + (a.den || '...') : 'tất cả thời gian', res.join('; '));
  return { kq: res };
}

/* ---------- người dùng ---------- */
function listUsers_(p, se) {
  return userRows_().map(function (u) { return { user: u.u, name: u.name, role: u.role, active: u.active, must: u.must, me: u.u === se.u }; });
}
function activeAdmins_() { return userRows_().filter(function (u) { return u.role === 'admin' && u.active; }).length; }
function addUser_(p, se) {
  var user = String(p.user || '').trim().toLowerCase();
  if (!/^[a-z0-9._-]{3,30}$/.test(user)) throw new Error('Tên đăng nhập 3-30 ký tự: chữ thường, số, . _ -');
  if (findUser_(user)) throw new Error('Tên đăng nhập đã tồn tại.');
  var role = p.role === 'admin' ? 'admin' : 'staff', pass = tempPass_();
  createUser_(user, pass, true, String(p.name || user).trim() || user, role);
  log_(se, 'Tạo tài khoản', user, role);
  return { user: user, pass: pass };
}
function resetUser_(p, se) {
  var u = findUser_(p.user);
  if (!u) throw new Error('Không có tài khoản này.');
  var pass = tempPass_();
  setPass_(u.u, pass, true);
  log_(se, 'Đặt lại mật khẩu', u.u, '');
  return { user: u.u, pass: pass };
}
function setActive_(p, se) {
  var u = findUser_(p.user);
  if (!u) throw new Error('Không có tài khoản này.');
  if (u.u === se.u) throw new Error('Không thể tự khóa tài khoản của mình.');
  var on = p.active === true;
  if (!on && u.role === 'admin' && u.active && activeAdmins_() <= 1) throw new Error('Phải còn ít nhất một quản trị viên hoạt động.');
  users_(true).getRange(u.row, 7).setValue(on);
  log_(se, on ? 'Mở khóa tài khoản' : 'Khóa tài khoản', u.u, '');
  return true;
}
function setRole_(p, se) {
  var u = findUser_(p.user);
  if (!u) throw new Error('Không có tài khoản này.');
  var role = p.role === 'admin' ? 'admin' : 'staff';
  if (u.u === se.u && role !== 'admin') throw new Error('Không thể tự hạ quyền của mình.');
  if (u.role === 'admin' && role !== 'admin' && u.active && activeAdmins_() <= 1) throw new Error('Phải còn ít nhất một quản trị viên.');
  users_(true).getRange(u.row, 6).setValue(role);
  log_(se, 'Đổi vai trò', u.u, role);
  return true;
}
function delUser_(p, se) {
  var u = findUser_(p.user);
  if (!u) throw new Error('Không có tài khoản này.');
  if (u.u === se.u) throw new Error('Không thể tự xóa tài khoản của mình.');
  if (u.role === 'admin' && u.active && activeAdmins_() <= 1) throw new Error('Phải còn ít nhất một quản trị viên.');
  users_(true).deleteRow(u.row);
  log_(se, 'Xóa tài khoản', u.u, '');
  return true;
}
function backup_(p, se) {
  var f = DriveApp.getFileById(ss_().getId()).makeCopy(ss_().getName() + ' - sao lưu ' + Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH-mm'));
  return { ten: f.getName(), url: f.getUrl() };
}
function logs_(p, se) {
  var s = ss_().getSheetByName('Nhật ký');
  if (!s || s.getLastRow() < 2) return [];
  var n = Math.min(100, s.getLastRow() - 1);
  return s.getRange(s.getLastRow() - n + 1, 1, n, 5).getValues().reverse().map(function (r) { return { t: Utilities.formatDate(r[0], TZ, 'dd/MM HH:mm'), u: r[1], a: r[2], ref: r[3], note: r[4] }; });
}

var ACTIONS_ = {
  me: { fn: me_ },
  products: { fn: products_ }, saveProduct: { write: true, admin: true, fn: saveProduct_ },
  customers: { fn: custs_ }, saveCust: { write: true, fn: saveCust_ },
  suppliers: { fn: suppliers_ }, saveSupplier: { write: true, fn: saveSupplier_ },
  sale: { write: true, fn: sale_ }, docs: { fn: docs_ }, getDoc: { fn: getDoc_ }, delDoc: { write: true, admin: true, fn: delDoc_ }, editDoc: { write: true, admin: true, fn: editDoc_ }, adjDebt: { write: true, admin: true, fn: adjDebt_ }, setCfg: { write: true, admin: true, fn: setCfg_ },
  purchase: { write: true, fn: purchase_ }, receipt: { write: true, fn: receipt_ }, payment: { write: true, fn: payment_ },
  listThu: { fn: listThu_ }, listChi: { fn: listChi_ }, delTx: { write: true, admin: true, fn: delTx_ },
  listCP: { admin: true, fn: listCP_ }, addCP: { write: true, admin: true, fn: addCP_ }, delCP: { write: true, admin: true, fn: delCP_ },
  stock: { fn: stock_ }, stockCount: { write: true, fn: stockCount_ },
  debts: { fn: debts_ }, statement: { fn: statement_ },
  dash: { fn: dash_ }, report: { admin: true, fn: report_ },
  listUsers: { admin: true, fn: listUsers_ }, addUser: { write: true, admin: true, fn: addUser_ }, resetUser: { write: true, admin: true, fn: resetUser_ },
  setActive: { write: true, admin: true, fn: setActive_ }, setRole: { write: true, admin: true, fn: setRole_ }, delUser: { write: true, admin: true, fn: delUser_ },
  backup: { admin: true, fn: backup_ },
  purgePreview: { admin: true, fn: purgePreview_ }, purgeBackup: { admin: true, fn: purgeBackup_ }, purgeRun: { write: true, admin: true, fn: purgeRun_ }, logs: { admin: true, fn: logs_ }
};
